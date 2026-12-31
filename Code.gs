/**
 * Panam — Google Apps Script Backend v3.0
 * (Two-Phone Config Sync + Axis Email Auto-Import with Gemini & Pending Review)
 *
 * Compatible with all existing Panam PWA actions:
 *   - list, upsert, batch_upsert
 *   - get_config, save_config, rename_category, rename_subcategory
 * Plus v3.0 Email Pending Review actions (Srinivas profile):
 *   - list_pending
 *   - scan_emails
 *   - resolve_pending
 *   - delete_merchant_rule
 *
 * UPGRADE STEPS (keeps your SAME Web App URL):
 *   1. Open Google Sheet -> Extensions -> Apps Script -> replace Code.gs with this file.
 *   2. Project Settings -> Script Properties:
 *        - PANAM_PIN         (existing household PIN)
 *        - GEMINI_API_KEY    (from Google AI Studio — keeps key private, never in Git/PWA)
 *        - EMAIL_START_DATE  (optional, defaults to "2026-12-21")
 *        - EMAIL_SENDERS     (optional, defaults to "alerts@axis.bank.in")
 *        - GEMINI_MODEL      (optional, defaults to "gemini-3.5-flash-lite")
 *   3. Deploy -> Manage deployments -> Edit (pencil) -> Version: "New version" -> Deploy.
 *   4. In Apps Script editor, run `dryRunEmailScan` once (accept Gmail permissions)
 *      to preview parsed emails without writing anything.
 *   5. When happy, run `setupEmailTrigger` once to auto-scan Gmail every 30 minutes.
 */

const CONFIG_SHEET_NAME   = 'Config';
const PENDING_SHEET_NAME  = 'Email_Pending';
const LOG_SHEET_NAME      = 'Email_Log';
const EXPENSES_SHEET_NAME = ''; // Leave blank to auto-detect the tab with "Entry_ID"
const FALLBACK_PIN        = 'CHANGE_ME'; // Used only if Script Property PANAM_PIN is not set

const DEFAULT_EMAIL_START_DATE = '2026-12-21';
const DEFAULT_EMAIL_SENDERS    = 'alerts@axis.bank.in';
const DEFAULT_GEMINI_MODEL     = 'gemini-3.5-flash-lite';
const FALLBACK_GEMINI_MODELS   = ['gemini-3.5-flash-lite', 'gemini-3.8-flash'];
const DEFAULT_OWNER_PROFILE    = 'Srinivas';
const MAX_THREADS_PER_RUN      = 25;
const LABEL_QUEUED             = 'Panam/Queued';
const LABEL_IGNORED            = 'Panam/Ignored';
const TIMEZONE                 = 'Asia/Kolkata';

const HEADERS = [
  'Entry_ID',
  'Timestamp',
  'Date',
  'Month',
  'Profile',
  'Category',
  'Subcategory',
  'Amount',
  'Note',
  'Status'
];

const PENDING_HEADERS = [
  'Pending_ID',
  'Message_ID',
  'Txn_Date',
  'Txn_Time',
  'Amount',
  'Amount_Raw',
  'Profile',
  'Merchant_Raw',
  'Merchant_Key',
  'Txn_Type',
  'UTR',
  'Category',
  'Subcategory',
  'Note',
  'Confidence',
  'Reason',
  'Dup_Hint',
  'Status',
  'Created_At',
  'Resolved_At'
];

const LOG_HEADERS = [
  'Run_At',
  'Mode',
  'Scanned',
  'Added',
  'Skipped',
  'Errors',
  'Detail'
];

const FALLBACK_CATEGORIES = [
  { id: 'Dining Out',      subs: ['Quick Bite / Coffee', 'Casual Meal', 'Meal > Rs 2000'], archived: false },
  { id: 'Food Delivery',   subs: ['Zomato', 'Swiggy', 'Other'], archived: false },
  { id: 'Groceries',       subs: ['Online', 'Offline'], archived: false },
  { id: 'Shopping',        subs: ['Clothes', 'Home Decor', 'Tech', 'Misc'], archived: false },
  { id: 'Local Commute',   subs: ['Auto / Cab', 'Metro / Bus', 'Fuel / Parking'], archived: false },
  { id: 'Travel',          subs: ['Flights / Trains', 'Stay / Hotel', 'Local', 'Misc'], archived: false },
  { id: 'NCBS',            subs: ['Auto/Cab', 'Metro', 'Canteen', 'Misc'], archived: false },
  { id: 'One-Time Spends', subs: ['Home / Setup', 'Tech / Gear', 'Documents / Fees', 'Misc'], archived: false }
];

// ===== SCRIPT PROPERTIES & HELPERS =====
function getProp_(key, fallback) {
  const v = PropertiesService.getScriptProperties().getProperty(key);
  return String(v !== null && v !== undefined && v !== '' ? v : (fallback || '')).trim();
}

function getExpectedPin_() {
  return getProp_('PANAM_PIN', FALLBACK_PIN);
}

function getEmailStartDate_() {
  const s = getProp_('EMAIL_START_DATE', DEFAULT_EMAIL_START_DATE);
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : DEFAULT_EMAIL_START_DATE;
}

function getEmailSenders_() {
  return getProp_('EMAIL_SENDERS', DEFAULT_EMAIL_SENDERS)
    .split(',')
    .map(s => s.trim().toLowerCase())
    .filter(Boolean);
}

function getGeminiApiKey_() {
  return getProp_('GEMINI_API_KEY', '');
}

function getGeminiModel_() {
  return getProp_('GEMINI_MODEL', DEFAULT_GEMINI_MODEL);
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatDateCell_(val) {
  if (val instanceof Date) {
    const tz = Session.getScriptTimeZone() || TIMEZONE;
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  return String(val || '').trim();
}

function roundUpINR_(val) {
  const num = Number(val);
  if (!isFinite(num) || num <= 0) return 0;
  // Eliminate float noise (e.g. 280.00000000001 -> 280, while 280.01 -> 281)
  return Math.ceil(Math.round(num * 100) / 100);
}

function normMerchantKey_(raw) {
  return String(raw || '')
    .toUpperCase()
    .replace(/[^A-Z0-9 ]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 64);
}

function shortHash_(input) {
  const s = String(input || '');
  let h = 5381;
  for (let i = 0; i < s.length; i++) {
    h = ((h << 5) + h) ^ s.charCodeAt(i);
  }
  return (h >>> 0).toString(36).toUpperCase();
}

function cleanText_(htmlOrText) {
  return String(htmlOrText || '')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|tr|td|li|h[1-6])>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&#39;/gi, "'")
    .replace(/&quot;/gi, '"')
    .replace(/\r/g, '')
    .replace(/[ \t]+/g, ' ')
    .replace(/\n\s*\n+/g, '\n')
    .trim();
}

function getHeaderMap_(sheet) {
  const lastCol = Math.max(1, sheet.getLastColumn());
  const row1 = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(v => String(v || '').trim());
  const map = {};
  row1.forEach((name, idx) => {
    if (name) map[name] = idx;
  });
  return { map, width: row1.length };
}

function ensureSheetHeaders_(sheet, expectedHeaders) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    sheet.setFrozenRows(1);
    return sheet;
  }
  const { map, width } = getHeaderMap_(sheet);
  const missing = expectedHeaders.filter(h => map[h] === undefined);
  if (missing.length > 0 && map[expectedHeaders[0]] !== undefined) {
    sheet.getRange(1, width + 1, 1, missing.length).setValues([missing]);
  } else if (map[expectedHeaders[0]] === undefined) {
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// ===== SHEET ACCESSORS =====
function getExpensesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (EXPENSES_SHEET_NAME) {
    const named = ss.getSheetByName(EXPENSES_SHEET_NAME);
    if (named) return ensureSheetHeaders_(named, HEADERS);
  }
  const skip = new Set([CONFIG_SHEET_NAME, PENDING_SHEET_NAME, LOG_SHEET_NAME]);
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    const sh = sheets[i];
    if (skip.has(sh.getName())) continue;
    const lastCol = Math.max(1, sh.getLastColumn());
    const row1 = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(v => String(v || '').trim());
    if (row1.indexOf('Entry_ID') >= 0) return sh;
  }
  const first = sheets.find(s => !skip.has(s.getName())) || ss.insertSheet('Entries');
  return ensureSheetHeaders_(first, HEADERS);
}

function getConfigSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(CONFIG_SHEET_NAME);
    sh.getRange(1, 1, 1, 3).setValues([['Key', 'Value_JSON', 'Updated_At']]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getPendingSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(PENDING_SHEET_NAME);
  if (!sh) sh = ss.insertSheet(PENDING_SHEET_NAME);
  return ensureSheetHeaders_(sh, PENDING_HEADERS);
}

function getLogSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(LOG_SHEET_NAME);
  if (!sh) sh = ss.insertSheet(LOG_SHEET_NAME);
  return ensureSheetHeaders_(sh, LOG_HEADERS);
}

// ===== CONFIG KEY-VALUE HELPERS =====
function getConfigRow_(keyName) {
  const sh = getConfigSheet_();
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return null;
  const rows = sh.getRange(2, 1, lastRow - 1, 3).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === keyName) {
      const raw = String(rows[i][1] || '').trim();
      return raw ? JSON.parse(raw) : null;
    }
  }
  return null;
}

function setConfigRow_(keyName, valueObj) {
  const sh = getConfigSheet_();
  const nowIso = new Date().toISOString();
  const jsonStr = JSON.stringify(valueObj);
  const lastRow = sh.getLastRow();
  if (lastRow > 1) {
    const keys = sh.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || '').trim() === keyName) {
        sh.getRange(i + 2, 1, 1, 3).setValues([[keyName, jsonStr, nowIso]]);
        return valueObj;
      }
    }
  }
  sh.getRange(lastRow + 1, 1, 1, 3).setValues([[keyName, jsonStr, nowIso]]);
  return valueObj;
}

function getConfig_() {
  return getConfigRow_('panam_config');
}

function saveConfig_(cfgObj) {
  if (!cfgObj || typeof cfgObj !== 'object') throw new Error('Invalid config object');
  const toSave = Object.assign({}, cfgObj, {
    updatedAt: cfgObj.updatedAt || new Date().toISOString()
  });
  return setConfigRow_('panam_config', toSave);
}

function getMerchantRules_() {
  const rules = getConfigRow_('merchant_rules');
  return rules && typeof rules === 'object' ? rules : {};
}

function saveMerchantRule_(merchantKey, category, subcategory, note) {
  const key = normMerchantKey_(merchantKey);
  if (!key || !category) return getMerchantRules_();
  const rules = getMerchantRules_();
  const existing = rules[key];
  rules[key] = {
    category: String(category).trim(),
    subcategory: String(subcategory || 'Misc').trim(),
    note: String(note || '').trim().slice(0, 60),
    hits: (existing && Number(existing.hits) ? Number(existing.hits) : 0) + 1,
    updatedAt: new Date().toISOString()
  };
  return setConfigRow_('merchant_rules', rules);
}

function deleteMerchantRule_(merchantKey) {
  const key = normMerchantKey_(merchantKey);
  const rules = getMerchantRules_();
  if (key && rules[key]) {
    delete rules[key];
    setConfigRow_('merchant_rules', rules);
  }
  return rules;
}

function getLastScanState_() {
  return getConfigRow_('email_last_scan') || null;
}

function setLastScanState_(stateObj) {
  return setConfigRow_('email_last_scan', stateObj);
}

function appendEmailLog_(mode, scanned, added, skipped, errors, detail) {
  try {
    const sh = getLogSheet_();
    sh.appendRow([
      new Date().toISOString(),
      String(mode || 'auto'),
      Number(scanned) || 0,
      Number(added) || 0,
      Number(skipped) || 0,
      Number(errors) || 0,
      String(detail || '').slice(0, 500)
    ]);
    // Keep log lean (latest 200 entries)
    const lastRow = sh.getLastRow();
    if (lastRow > 201) {
      sh.deleteRows(2, lastRow - 201);
    }
  } catch (_) {}
}

// ===== ENTRIES CRUD =====
function listEntries_() {
  const sheet = getExpensesSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const { map, width } = getHeaderMap_(sheet);
  const data = sheet.getRange(2, 1, lastRow - 1, width).getValues();
  const entries = [];
  for (let r = 0; r < data.length; r++) {
    const row = data[r];
    const id = String(row[map.Entry_ID] || '').trim();
    if (!id) continue;
    const rawDate = row[map.Date];
    const dateStr = formatDateCell_(rawDate);
    let monthStr = String(row[map.Month] || '').trim();
    if (row[map.Month] instanceof Date) {
      const tz = Session.getScriptTimeZone() || TIMEZONE;
      monthStr = Utilities.formatDate(row[map.Month], tz, 'yyyy-MM');
    } else if (!monthStr && dateStr) {
      monthStr = dateStr.slice(0, 7);
    }
    const tsVal = row[map.Timestamp];
    const tsStr = tsVal instanceof Date ? tsVal.toISOString() : String(tsVal || '');
    entries.push({
      Entry_ID: id,
      Timestamp: tsStr,
      Date: dateStr,
      Month: monthStr,
      Profile: String(row[map.Profile] || '').trim(),
      Category: String(row[map.Category] || '').trim(),
      Subcategory: String(row[map.Subcategory] || '').trim(),
      Amount: Number(row[map.Amount]) || 0,
      Note: String(row[map.Note] || '').trim(),
      Status: String(row[map.Status] || 'Active').trim()
    });
  }
  return entries;
}

function upsertEntries_(items) {
  if (!Array.isArray(items) || items.length === 0) return { upserted: 0 };
  const sheet = getExpensesSheet_();
  const { map, width } = getHeaderMap_(sheet);
  const colOrder = HEADERS.filter(h => map[h] !== undefined);
  const lastRow = sheet.getLastRow();
  const idIndex = {};
  if (lastRow > 1) {
    const ids = sheet.getRange(2, map.Entry_ID + 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      const id = String(ids[i][0] || '').trim();
      if (id) idIndex[id] = i + 2;
    }
  }

  const toAppend = [];
  items.forEach(entry => {
    if (!entry || !entry.Entry_ID) return;
    const id = String(entry.Entry_ID).trim();
    const rowArr = new Array(width).fill('');
    colOrder.forEach(key => {
      if (key === 'Amount') rowArr[map[key]] = Number(entry.Amount) || 0;
      else if (key === 'Status') rowArr[map[key]] = String(entry.Status || 'Active').trim();
      else rowArr[map[key]] = entry[key] !== undefined && entry[key] !== null ? String(entry[key]) : '';
    });
    if (idIndex[id]) {
      sheet.getRange(idIndex[id], 1, 1, width).setValues([rowArr]);
    } else {
      toAppend.push(rowArr);
      idIndex[id] = -1;
    }
  });

  if (toAppend.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, toAppend.length, width).setValues(toAppend);
  }
  return { upserted: items.length };
}

function renameCategoryInSheet_(oldName, newName) {
  const oldN = String(oldName || '').trim();
  const newN = String(newName || '').trim();
  if (!oldN || !newN || oldN === newN) return { updated: 0 };
  const sheet = getExpensesSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { updated: 0 };
  const { map } = getHeaderMap_(sheet);
  if (map.Category === undefined) return { updated: 0 };
  const range = sheet.getRange(2, map.Category + 1, lastRow - 1, 1);
  const vals = range.getValues();
  let updated = 0;
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0] || '').trim() === oldN) {
      vals[i][0] = newN;
      updated++;
    }
  }
  if (updated > 0) range.setValues(vals);
  return { updated };
}

function renameSubcategoryInSheet_(catName, oldSub, newSub) {
  const catN = String(catName || '').trim();
  const oldS = String(oldSub || '').trim();
  const newS = String(newSub || '').trim();
  if (!catN || !oldS || !newS || oldS === newS) return { updated: 0 };
  const sheet = getExpensesSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { updated: 0 };
  const { map } = getHeaderMap_(sheet);
  if (map.Category === undefined || map.Subcategory === undefined) return { updated: 0 };
  const catVals = sheet.getRange(2, map.Category + 1, lastRow - 1, 1).getValues();
  const subRange = sheet.getRange(2, map.Subcategory + 1, lastRow - 1, 1);
  const subVals = subRange.getValues();
  let updated = 0;
  for (let i = 0; i < catVals.length; i++) {
    if (String(catVals[i][0] || '').trim() === catN && String(subVals[i][0] || '').trim() === oldS) {
      subVals[i][0] = newS;
      updated++;
    }
  }
  if (updated > 0) subRange.setValues(subVals);
  return { updated };
}

// ===== EMAIL_PENDING CRUD =====
function listPendingAll_() {
  const sh = getPendingSheet_();
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return [];
  const { map, width } = getHeaderMap_(sh);
  const rows = sh.getRange(2, 1, lastRow - 1, width).getValues();
  const out = [];
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    const pid = String(row[map.Pending_ID] || '').trim();
    if (!pid) continue;
    out.push({
      _row: r + 2,
      Pending_ID:   pid,
      Message_ID:   String(row[map.Message_ID] || '').trim(),
      Txn_Date:     formatDateCell_(row[map.Txn_Date]),
      Txn_Time:     String(row[map.Txn_Time] || '').trim(),
      Amount:       Number(row[map.Amount]) || 0,
      Amount_Raw:   Number(row[map.Amount_Raw]) || 0,
      Profile:      String(row[map.Profile] || DEFAULT_OWNER_PROFILE).trim(),
      Merchant_Raw: String(row[map.Merchant_Raw] || '').trim(),
      Merchant_Key: String(row[map.Merchant_Key] || '').trim(),
      Txn_Type:     String(row[map.Txn_Type] || '').trim(),
      UTR:          String(row[map.UTR] || '').trim(),
      Category:     String(row[map.Category] || '').trim(),
      Subcategory:  String(row[map.Subcategory] || '').trim(),
      Note:         String(row[map.Note] || '').trim(),
      Confidence:   String(row[map.Confidence] || 'low').trim(),
      Reason:       String(row[map.Reason] || '').trim(),
      Dup_Hint:     String(row[map.Dup_Hint] || '').trim(),
      Status:       String(row[map.Status] || 'Pending').trim(),
      Created_At:   row[map.Created_At] instanceof Date ? row[map.Created_At].toISOString() : String(row[map.Created_At] || ''),
      Resolved_At:  row[map.Resolved_At] instanceof Date ? row[map.Resolved_At].toISOString() : String(row[map.Resolved_At] || '')
    });
  }
  return out;
}

function listPendingPayload_() {
  const all = listPendingAll_();
  const sortDesc = (a, b) => (b.Txn_Date || '').localeCompare(a.Txn_Date || '') || (b.Txn_Time || '').localeCompare(a.Txn_Time || '');
  const stripRow = (x) => { const copy = Object.assign({}, x); delete copy._row; return copy; };
  const pending = all.filter(x => x.Status === 'Pending').sort(sortDesc).map(stripRow);
  const ignored = all.filter(x => x.Status === 'Ignored').sort(sortDesc).slice(0, 100).map(stripRow);
  return {
    pending: pending,
    ignored: ignored,
    rules: getMerchantRules_(),
    lastScan: getLastScanState_(),
    startDate: getEmailStartDate_(),
    emailConfigured: Boolean(getGeminiApiKey_())
  };
}

function appendPendingRow_(rec) {
  const sh = getPendingSheet_();
  const { map, width } = getHeaderMap_(sh);
  const rowArr = new Array(width).fill('');
  PENDING_HEADERS.forEach(k => {
    if (map[k] === undefined) return;
    if (k === 'Amount' || k === 'Amount_Raw') rowArr[map[k]] = Number(rec[k]) || 0;
    else rowArr[map[k]] = rec[k] !== undefined && rec[k] !== null ? String(rec[k]) : '';
  });
  sh.appendRow(rowArr);
}

function resolvePending_(payload) {
  const pid = String(payload.pendingId || '').trim();
  const decision = String(payload.decision || '').trim().toLowerCase();
  if (!pid || (decision !== 'approve' && decision !== 'ignore' && decision !== 'restore')) {
    throw new Error('Invalid pendingId or decision');
  }
  const all = listPendingAll_();
  const target = all.find(x => x.Pending_ID === pid);
  if (!target) throw new Error('Pending item not found');
  if (target.Status === 'Approved') {
    return Object.assign({ alreadyResolved: true, status: target.Status }, listPendingPayload_());
  }
  if (target.Status === 'Pending' && decision === 'restore') {
    return Object.assign({ ok: true }, listPendingPayload_());
  }
  if (target.Status === 'Ignored' && decision === 'ignore') {
    return Object.assign({ alreadyResolved: true, status: target.Status }, listPendingPayload_());
  }

  const sh = getPendingSheet_();
  const { map } = getHeaderMap_(sh);
  const nowIso = new Date().toISOString();
  let createdEntry = null;

  if (decision === 'restore') {
    if (map.Status !== undefined) sh.getRange(target._row, map.Status + 1).setValue('Pending');
    if (map.Resolved_At !== undefined) sh.getRange(target._row, map.Resolved_At + 1).setValue('');
    return Object.assign({ ok: true }, listPendingPayload_());
  }

  if (decision === 'approve') {
    const ed = payload.entry || {};
    const date = /^\d{4}-\d{2}-\d{2}$/.test(String(ed.Date || '')) ? String(ed.Date) : target.Txn_Date;
    const category = String(ed.Category || target.Category || 'One-Time Spends').trim();
    const subcategory = String(ed.Subcategory || target.Subcategory || 'Misc').trim();
    const amount = roundUpINR_(ed.Amount !== undefined ? ed.Amount : target.Amount);
    if (amount <= 0) throw new Error('Amount must be > 0');
    const note = String(ed.Note !== undefined ? ed.Note : target.Note).trim().slice(0, 80);

    createdEntry = {
      Entry_ID: 'EM-' + shortHash_(target.Message_ID || target.Pending_ID),
      Timestamp: nowIso,
      Date: date,
      Month: date.slice(0, 7),
      Profile: target.Profile || DEFAULT_OWNER_PROFILE,
      Category: category,
      Subcategory: subcategory,
      Amount: amount,
      Note: note,
      Status: 'Active'
    };
    upsertEntries_([createdEntry]);

    if (payload.saveRule) {
      const mKey = String(payload.merchantKey || target.Merchant_Key || target.Merchant_Raw).trim();
      if (mKey) saveMerchantRule_(mKey, category, subcategory, note);
    }

    if (map.Category !== undefined) sh.getRange(target._row, map.Category + 1).setValue(category);
    if (map.Subcategory !== undefined) sh.getRange(target._row, map.Subcategory + 1).setValue(subcategory);
    if (map.Amount !== undefined) sh.getRange(target._row, map.Amount + 1).setValue(amount);
    if (map.Note !== undefined) sh.getRange(target._row, map.Note + 1).setValue(note);
  }

  const nextStatus = decision === 'approve' ? 'Approved' : 'Ignored';
  if (map.Status !== undefined) sh.getRange(target._row, map.Status + 1).setValue(nextStatus);
  if (map.Resolved_At !== undefined) sh.getRange(target._row, map.Resolved_At + 1).setValue(nowIso);

  return Object.assign({ ok: true, entry: createdEntry }, listPendingPayload_());
}

// ===== AXIS BANK EMAIL PARSER =====
function parseAxisDate_(dateRaw, fallbackDate) {
  const s = String(dateRaw || '').trim();
  // Format 1: 29-12-26, 17:24:51 IST  or  29-12-2026 17:24:51
  let m = s.match(/(\d{2})[-\/](\d{2})[-\/](\d{2,4})(?:[,\s]+(\d{2}:\d{2}(?::\d{2})?))?/);
  if (m) {
    const dd = m[1];
    const mm = m[2];
    const yy = m[3].length === 2 ? ('20' + m[3]) : m[3];
    const time = m[4] || '';
    return { date: yy + '-' + mm + '-' + dd, time: time };
  }
  // Format 2: 29 Dec 2026, 17:24 IST
  const months = { jan:'01', feb:'02', mar:'03', apr:'04', may:'05', jun:'06', jul:'07', aug:'08', sep:'09', oct:'10', nov:'11', dec:'12' };
  m = s.match(/(\d{1,2})\s+([A-Za-z]{3})[a-z]*\s+(\d{2,4})(?:[,\s]+(\d{2}:\d{2}(?::\d{2})?))?/);
  if (m && months[m[2].toLowerCase()]) {
    const dd = ('0' + m[1]).slice(-2);
    const mm = months[m[2].toLowerCase()];
    const yy = m[3].length === 2 ? ('20' + m[3]) : m[3];
    return { date: yy + '-' + mm + '-' + dd, time: m[4] || '' };
  }
  // Fallback to message Date header in IST
  if (fallbackDate instanceof Date) {
    return {
      date: Utilities.formatDate(fallbackDate, TIMEZONE, 'yyyy-MM-dd'),
      time: Utilities.formatDate(fallbackDate, TIMEZONE, 'HH:mm:ss')
    };
  }
  return { date: '', time: '' };
}

function parseTxnInfo_(infoRaw) {
  const info = String(infoRaw || '').replace(/\s+/g, ' ').trim();
  // Axis UPI format: UPI/P2M/123456789012/MERCHANT NAME   or   UPI/P2A/987654321098/PERSON NAME
  let m = info.match(/^UPI\/(P2M|P2A|[^\/]+)\/([A-Za-z0-9]+)\/(.+)$/i);
  if (m) {
    return {
      txnType: 'UPI-' + m[1].toUpperCase(),
      utr: m[2].trim(),
      merchantRaw: m[3].replace(/\/.*$/, '').trim()
    };
  }
  m = info.match(/^(IMPS|NEFT|RTGS|POS|ECOM|ATM|ACH|ECS|SI|AUTO)[\/\-:\s]+(?:([A-Za-z0-9]{8,})[\/\-:\s]+)?(.+)$/i);
  if (m) {
    return {
      txnType: m[1].toUpperCase(),
      utr: m[2] ? m[2].trim() : '',
      merchantRaw: m[3].trim()
    };
  }
  return {
    txnType: 'DEBIT',
    utr: '',
    merchantRaw: info.slice(0, 80)
  };
}

function parseAxisEmail_(subject, rawBody, msgDate) {
  const subj = String(subject || '').replace(/\s+/g, ' ').trim();
  const body = cleanText_(rawBody);
  const combined = subj + '\n' + body;

  // Pre-filter obvious non-spend emails (credits, OTPs, declines, CC bill payments, promos)
  if (/\b(otp|one[-\s]?time password|verification code)\b/i.test(subj)) {
    return { skip: true, reason: 'OTP' };
  }
  if (/\b(was credited|has been credited|credited to|amount credited|money received|refund processed|cashback credited|salary credited|has been reversed|amount reversed)\b/i.test(combined) || /\breversal\b/i.test(subj)) {
    return { skip: true, reason: 'Credit / Refund' };
  }
  if (/\b(declined|failed|unsuccessful|could not be processed|rejected)\b/i.test(subj)) {
    return { skip: true, reason: 'Failed transaction' };
  }
  if (/\b(e-?statement|monthly statement|statement for|thank you for your payment|credit card payment received|minimum amount due|total amount due|reward points|pre-?approved|loan offer)\b/i.test(subj)) {
    return { skip: true, reason: 'Statement / Bill / Promo' };
  }

  // Must carry a debit indicator
  if (!/\b(debited|amount debited|spent|withdrawn|auto[-\s]?debit)\b/i.test(combined)) {
    return { skip: true, reason: 'Not a debit alert' };
  }

  // Extract amount (prefer structured body field "Amount Debited: INR 280.00")
  let amtStr = '';
  const bodyAmt = body.match(/Amount\s+Debited\s*:\s*(?:INR|Rs\.?|₹)?\s*([\d,]+(?:\.\d{1,2})?)/i);
  if (bodyAmt) {
    amtStr = bodyAmt[1];
  } else {
    const subjAmt = subj.match(/(?:INR|Rs\.?|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);
    if (subjAmt) amtStr = subjAmt[1];
  }
  const amountRaw = Number(String(amtStr).replace(/,/g, ''));
  const amount = roundUpINR_(amountRaw);
  if (!amount || amount <= 0) {
    return { skip: true, reason: 'No valid debit amount found' };
  }

  // Extract Date & Time (prefer structured body field "Date & Time: 29-12-26, 17:24:51 IST")
  const dtMatch = body.match(/Date\s*(?:&|and)\s*Time\s*:\s*([^\n]+)/i);
  const dt = parseAxisDate_(dtMatch ? dtMatch[1] : '', msgDate);
  if (!dt.date) {
    return { skip: true, reason: 'No valid date found' };
  }

  // Extract Transaction Info (prefer structured body field)
  const infoMatch = body.match(/Transaction\s+Info\s*:\s*([^\n]+)/i);
  const infoRaw = infoMatch
    ? infoMatch[1].trim()
    : (subj.match(/(?:at|to|info[:\s]+)\s+([A-Za-z0-9 &._\/\-]{3,60})/i) || ['', ''])[1].trim();
  const parsedInfo = parseTxnInfo_(infoRaw);

  // Strip any accidental account/card/phone PII before storing or calling AI
  const cleanMerchant = String(parsedInfo.merchantRaw || '')
    .replace(/\b(?:X{2,}\d{2,}|\d{10,})\b/gi, '')
    .replace(/\s+/g, ' ')
    .trim();

  return {
    skip: false,
    date: dt.date,
    time: dt.time,
    amountRaw: Math.round(amountRaw * 100) / 100,
    amount: amount,
    txnType: parsedInfo.txnType,
    utr: parsedInfo.utr,
    merchantRaw: cleanMerchant || parsedInfo.txnType || 'Unknown Merchant',
    merchantKey: normMerchantKey_(cleanMerchant || parsedInfo.txnType || 'UNKNOWN')
  };
}

// ===== AI CATEGORIZATION (RULE-FIRST -> GEMINI) =====
function getActiveCategorySchema_() {
  const cfg = getConfig_();
  const list = (cfg && Array.isArray(cfg.categories) && cfg.categories.length)
    ? cfg.categories
    : FALLBACK_CATEGORIES;
  const active = list.filter(c => !c.archived && c.id);
  return active.length ? active : FALLBACK_CATEGORIES;
}

function validateCategoryPair_(categories, catName, subName) {
  const cHit = categories.find(c => c.id.toLowerCase() === String(catName || '').trim().toLowerCase());
  const chosenCat = cHit || categories[categories.length - 1] || FALLBACK_CATEGORIES[0];
  const subs = Array.isArray(chosenCat.subs) && chosenCat.subs.length ? chosenCat.subs : ['Misc'];
  const sHit = subs.find(s => s.toLowerCase() === String(subName || '').trim().toLowerCase());
  const chosenSub = sHit || (subs.indexOf('Misc') >= 0 ? 'Misc' : subs[0]);
  return { category: chosenCat.id, subcategory: chosenSub, valid: Boolean(cHit) };
}

function toTitleCase_(str) {
  return String(str || '').toLowerCase().replace(/\b[a-z]/g, ch => ch.toUpperCase()).trim();
}

function callGeminiClassifier_(parsed, categories) {
  const apiKey = getGeminiApiKey_();
  if (!apiKey) {
    return {
      ok: true,
      retryable: false,
      isExpense: true,
      category: categories[categories.length - 1].id,
      subcategory: (categories[categories.length - 1].subs || ['Misc'])[0],
      note: toTitleCase_(parsed.merchantRaw).slice(0, 60),
      confidence: 'low',
      reason: 'Set GEMINI_API_KEY in Script Properties for AI auto-categorization'
    };
  }

  const catSpec = categories.map(c => ({
    category: c.id,
    subcategories: c.subs || ['Misc']
  }));

  // Send ONLY sanitized structured transaction fields (never account numbers, balances, or raw HTML)
  const prompt = [
    'You categorize personal Indian expense alerts for Panam (Bengaluru household).',
    'Allowed categories and subcategories (pick EXACTLY from this list):',
    JSON.stringify(catSpec),
    '',
    'Guidelines:',
    '- Swiggy / Zomato food delivery -> Food Delivery (Zomato or Swiggy).',
    '- Zepto, Blinkit, Swiggy Instamart, BigBasket, supermarkets -> Groceries (Online or Offline).',
    '- Uber, Ola, Rapido, Namma Metro, BMTC, fuel, parking -> Local Commute.',
    '- IRCTC, flights, Indigo, hotels, MakeMyTrip, RedBus -> Travel.',
    '- NCBS canteen/campus/commute -> NCBS.',
    '- Restaurants, cafes, bakeries, Darshinis, tea/coffee -> Dining Out.',
    '- Amazon/Flipkart/Myntra/apparel/home/electronics -> Shopping.',
    '- If Txn_Type is UPI-P2A and the payee looks like a random individual person name with no obvious clue, pick your best guess and set confidence to "low".',
    '- Set is_expense to false ONLY if this is clearly a credit card bill payment, self-transfer, investment/SIP, or non-expense.',
    '- Keep note short, human-readable (2-5 words), e.g. "Zepto groceries", "CTR dosa", or title-cased payee name.',
    '',
    'Transaction:',
    JSON.stringify({
      date: parsed.date,
      time: parsed.time,
      amount_inr: parsed.amount,
      txn_type: parsed.txnType,
      merchant: parsed.merchantRaw
    }),
    '',
    'Respond strictly with JSON matching: {"is_expense":boolean,"category":string,"subcategory":string,"note":string,"confidence":"high"|"medium"|"low","reason":string}'
  ].join('\n');

  const configuredModel = getGeminiModel_();
  const candidates = [configuredModel].concat(FALLBACK_GEMINI_MODELS.filter(m => m !== configuredModel));
  const reqBody = JSON.stringify({
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: {
      responseMimeType: 'application/json'
    }
  });

  let code = 0;
  let rawText = '';
  for (let i = 0; i < candidates.length; i++) {
    const model = candidates[i];
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' +
      encodeURIComponent(model) + ':generateContent?key=' + encodeURIComponent(apiKey);
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      payload: reqBody
    });
    code = res.getResponseCode();
    rawText = res.getContentText();
    // Retry next active model only if the current model ID returned 404 (deprecated/unavailable)
    if (code !== 404) break;
  }
  if (code === 429 || code >= 500) {
    return { ok: false, retryable: true, error: 'Gemini HTTP ' + code };
  }
  if (code < 200 || code >= 300) {
    return { ok: false, retryable: false, error: 'Gemini HTTP ' + code + ': ' + rawText.slice(0, 120) };
  }

  let data;
  try {
    data = JSON.parse(rawText);
  } catch (e) {
    return { ok: false, retryable: false, error: 'Invalid Gemini envelope JSON' };
  }
  const candText = data && data.candidates && data.candidates[0] &&
    data.candidates[0].content && data.candidates[0].content.parts &&
    data.candidates[0].content.parts[0] && data.candidates[0].content.parts[0].text;
  if (!candText) {
    return { ok: false, retryable: false, error: 'Empty Gemini response' };
  }

  let out;
  try {
    out = JSON.parse(String(candText).replace(/^```json\s*|\s*```$/gi, '').trim());
  } catch (e) {
    return { ok: false, retryable: false, error: 'Non-JSON Gemini classification' };
  }

  const pair = validateCategoryPair_(categories, out.category, out.subcategory);
  const conf = ['high', 'medium', 'low'].indexOf(String(out.confidence || '').toLowerCase()) >= 0
    ? String(out.confidence).toLowerCase()
    : 'low';

  return {
    ok: true,
    retryable: false,
    isExpense: out.is_expense !== false,
    category: pair.category,
    subcategory: pair.subcategory,
    note: String(out.note || toTitleCase_(parsed.merchantRaw)).trim().slice(0, 60),
    confidence: pair.valid ? conf : 'low',
    reason: String(out.reason || '').trim().slice(0, 140)
  };
}

function classifySpend_(parsed, categories, merchantRules) {
  const rule = merchantRules[parsed.merchantKey];
  if (rule && rule.category) {
    const pair = validateCategoryPair_(categories, rule.category, rule.subcategory);
    return {
      ok: true,
      retryable: false,
      isExpense: true,
      category: pair.category,
      subcategory: pair.subcategory,
      note: String(rule.note || toTitleCase_(parsed.merchantRaw)).trim().slice(0, 60),
      confidence: 'high',
      reason: 'Learned rule'
    };
  }
  return callGeminiClassifier_(parsed, categories);
}

// ===== GMAIL LABEL & SCANNER =====
function getOrCreateLabel_(name) {
  return GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name);
}

function formatGmailAfterDate_(isoDate) {
  // Shift 1 day earlier for Gmail's after: operator so IST midnight isn't missed;
  // exact parsed date cutoff (>= startDate) is enforced strictly in JS.
  const parts = isoDate.split('-').map(Number);
  const d = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2] - 1));
  return d.getUTCFullYear() + '/' +
    ('0' + (d.getUTCMonth() + 1)).slice(-2) + '/' +
    ('0' + d.getUTCDate()).slice(-2);
}

function buildDupHint_(parsed, activeEntries) {
  const match = activeEntries.find(e =>
    String(e.Profile || '').trim().toLowerCase() === DEFAULT_OWNER_PROFILE.toLowerCase() &&
    e.Date === parsed.date &&
    Math.abs((Number(e.Amount) || 0) - parsed.amount) <= 1
  );
  if (!match) return '';
  return 'Possible dup: ₹' + match.Amount + ' (' + match.Category + (match.Note ? ' · ' + match.Note : '') + ')';
}

function scanAxisEmails_(mode, dryRun) {
  const startDate = getEmailStartDate_();
  const senders = getEmailSenders_();
  const afterQuery = formatGmailAfterDate_(startDate);
  const senderQuery = senders.length === 1
    ? 'from:' + senders[0]
    : '(' + senders.map(s => 'from:' + s).join(' OR ') + ')';
  const query = senderQuery + ' after:' + afterQuery +
    ' -label:"' + LABEL_QUEUED + '" -label:"' + LABEL_IGNORED + '"';

  const threads = GmailApp.search(query, 0, MAX_THREADS_PER_RUN);
  const categories = getActiveCategorySchema_();
  const merchantRules = getMerchantRules_();
  const existingPending = listPendingAll_();
  const seenMsgIds = new Set(existingPending.map(x => x.Message_ID).filter(Boolean));
  const seenUtrs = new Set(existingPending.map(x => x.UTR).filter(Boolean));
  const activeEntries = listEntries_().filter(e => String(e.Status || '').trim() !== 'Deleted');

  const lblQueued = dryRun ? null : getOrCreateLabel_(LABEL_QUEUED);
  const lblIgnored = dryRun ? null : getOrCreateLabel_(LABEL_IGNORED);

  let scanned = 0;
  let added = 0;
  let skipped = 0;
  let errors = 0;
  const errNotes = [];
  const dryResults = [];
  let hitRateLimit = false;

  for (let t = 0; t < threads.length && !hitRateLimit; t++) {
    const thread = threads[t];
    const msgs = thread.getMessages();
    let threadHadQueued = false;
    let threadHadRetryable = false;

    for (let m = 0; m < msgs.length; m++) {
      const msg = msgs[m];
      const msgId = msg.getId();
      const fromStr = String(msg.getFrom() || '').toLowerCase();
      if (!senders.some(s => fromStr.indexOf(s) >= 0)) continue;

      if (seenMsgIds.has(msgId)) {
        skipped++;
        threadHadQueued = true;
        continue;
      }

      scanned++;
      const parsed = parseAxisEmail_(msg.getSubject(), msg.getPlainBody() || msg.getBody(), msg.getDate());
      if (parsed.skip) {
        skipped++;
        if (dryRun) dryResults.push({ msgId: msgId, action: 'skip', reason: parsed.reason, subject: msg.getSubject() });
        continue;
      }

      // Enforce exact START_DATE cutoff
      if (parsed.date < startDate) {
        skipped++;
        if (dryRun) dryResults.push({ msgId: msgId, action: 'skip', reason: 'Before startDate ' + startDate, date: parsed.date });
        continue;
      }

      // Hard dedupe on UTR/RRN
      if (parsed.utr && seenUtrs.has(parsed.utr)) {
        skipped++;
        threadHadQueued = true;
        continue;
      }

      const cls = classifySpend_(parsed, categories, merchantRules);
      if (!cls.ok) {
        errors++;
        errNotes.push(cls.error || 'Classification error');
        if (cls.retryable) {
          hitRateLimit = true;
          threadHadRetryable = true;
          break;
        }
        // Non-retryable AI failure -> queue with low confidence so user never misses a spend
        cls.isExpense = true;
        cls.category = categories[categories.length - 1].id;
        cls.subcategory = (categories[categories.length - 1].subs || ['Misc'])[0];
        cls.note = toTitleCase_(parsed.merchantRaw).slice(0, 60);
        cls.confidence = 'low';
        cls.reason = 'AI fallback: ' + (cls.error || 'error');
      }

      if (!cls.isExpense) {
        skipped++;
        if (dryRun) dryResults.push({ msgId: msgId, action: 'skip', reason: 'AI marked non-expense: ' + cls.reason, parsed: parsed });
        continue;
      }

      const dupHint = buildDupHint_(parsed, activeEntries);
      const pendingRec = {
        Pending_ID:   'EP-' + shortHash_(msgId),
        Message_ID:   msgId,
        Txn_Date:     parsed.date,
        Txn_Time:     parsed.time,
        Amount:       parsed.amount,
        Amount_Raw:   parsed.amountRaw,
        Profile:      DEFAULT_OWNER_PROFILE,
        Merchant_Raw: parsed.merchantRaw,
        Merchant_Key: parsed.merchantKey,
        Txn_Type:     parsed.txnType,
        UTR:          parsed.utr,
        Category:     cls.category,
        Subcategory:  cls.subcategory,
        Note:         cls.note,
        Confidence:   cls.confidence,
        Reason:       cls.reason,
        Dup_Hint:     dupHint,
        Status:       'Pending',
        Created_At:   new Date().toISOString(),
        Resolved_At:  ''
      };

      if (dryRun) {
        dryResults.push({ action: 'would_queue', record: pendingRec });
      } else {
        appendPendingRow_(pendingRec);
      }
      seenMsgIds.add(msgId);
      if (parsed.utr) seenUtrs.add(parsed.utr);
      added++;
      threadHadQueued = true;
    }

    if (!dryRun && !threadHadRetryable) {
      try {
        if (threadHadQueued) lblQueued.addToThread(thread);
        else lblIgnored.addToThread(thread);
      } catch (_) {}
    }
  }

  const summary = {
    runAt: new Date().toISOString(),
    mode: dryRun ? 'dry-run' : (mode || 'auto'),
    scanned: scanned,
    added: added,
    skipped: skipped,
    errors: errors,
    detail: errNotes.join('; ').slice(0, 300)
  };

  if (!dryRun) {
    setLastScanState_(summary);
    appendEmailLog_(summary.mode, scanned, added, skipped, errors, summary.detail);
  }
  return dryRun ? Object.assign({}, summary, { results: dryResults }) : summary;
}

// ===== APPS SCRIPT EDITOR HELPERS (MANUAL RUN / TRIGGER) =====
function reclassifyFailedPending() {
  const sh = getPendingSheet_();
  const { map } = getHeaderMap_(sh);
  const categories = getActiveCategorySchema_();
  const merchantRules = getMerchantRules_();
  const all = listPendingAll_();
  let updated = 0;
  let errors = 0;
  for (let i = 0; i < all.length; i++) {
    const item = all[i];
    if (item.Status !== 'Pending') continue;
    if (String(item.Reason || '').indexOf('AI fallback:') !== 0) continue;
    const parsed = {
      date: item.Txn_Date,
      time: item.Txn_Time,
      amount: item.Amount,
      txnType: item.Txn_Type,
      merchantRaw: item.Merchant_Raw,
      merchantKey: item.Merchant_Key
    };
    const cls = classifySpend_(parsed, categories, merchantRules);
    if (!cls.ok) {
      errors++;
      Logger.log('Failed ' + item.Pending_ID + ': ' + cls.error);
      if (cls.retryable) break;
      continue;
    }
    if (map.Category !== undefined) sh.getRange(item._row, map.Category + 1).setValue(cls.category);
    if (map.Subcategory !== undefined) sh.getRange(item._row, map.Subcategory + 1).setValue(cls.subcategory);
    if (map.Note !== undefined) sh.getRange(item._row, map.Note + 1).setValue(cls.note);
    if (map.Confidence !== undefined) sh.getRange(item._row, map.Confidence + 1).setValue(cls.confidence);
    if (map.Reason !== undefined) sh.getRange(item._row, map.Reason + 1).setValue(cls.reason);
    updated++;
  }
  Logger.log('reclassifyFailedPending complete: updated=' + updated + ', errors=' + errors);
  return { updated: updated, errors: errors };
}

function dryRunEmailScan() {
  const res = scanAxisEmails_('dry-run', true);
  Logger.log(JSON.stringify(res, null, 2));
  return res;
}

function scheduledEmailScan() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    return scanAxisEmails_('auto', false);
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function setupEmailTrigger() {
  removeEmailTrigger();
  ScriptApp.newTrigger('scheduledEmailScan')
    .timeBased()
    .everyMinutes(30)
    .create();
  Logger.log('Created 30-minute trigger for scheduledEmailScan');
}

function removeEmailTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'scheduledEmailScan') ScriptApp.deleteTrigger(t);
  });
}

// ===== HTTP ENDPOINTS =====
function doGet() {
  return jsonOut_({ ok: true, service: 'panam-api', version: '3.22' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonOut_({ ok: false, error: 'Empty request body' });
    }
    const payload = JSON.parse(e.postData.contents);
    const expectedPin = getExpectedPin_();
    if (!expectedPin || String(payload.pin || '').trim() !== expectedPin) {
      return jsonOut_({ ok: false, error: 'Invalid PIN' });
    }

    const action = String(payload.action || '').trim();
    if (action === 'list') {
      return jsonOut_({ ok: true, entries: listEntries_() });
    }
    if (action === 'get_config') {
      return jsonOut_({ ok: true, config: getConfig_() });
    }
    if (action === 'list_pending') {
      return jsonOut_(Object.assign({ ok: true }, listPendingPayload_()));
    }

    // Serialize all write actions
    lock.waitLock(15000);
    if (action === 'upsert') {
      return jsonOut_(Object.assign({ ok: true }, upsertEntries_([payload.entry])));
    }
    if (action === 'batch_upsert') {
      return jsonOut_(Object.assign({ ok: true }, upsertEntries_(payload.entries || [])));
    }
    if (action === 'save_config') {
      return jsonOut_({ ok: true, config: saveConfig_(payload.config) });
    }
    if (action === 'rename_category') {
      return jsonOut_(Object.assign({ ok: true }, renameCategoryInSheet_(payload.oldName, payload.newName)));
    }
    if (action === 'rename_subcategory') {
      return jsonOut_(Object.assign({ ok: true }, renameSubcategoryInSheet_(payload.category, payload.oldSub, payload.newSub)));
    }
    if (action === 'scan_emails') {
      const scanSummary = scanAxisEmails_('manual', false);
      return jsonOut_(Object.assign({ ok: true, scan: scanSummary }, listPendingPayload_()));
    }
    if (action === 'resolve_pending') {
      return jsonOut_(resolvePending_(payload));
    }
    if (action === 'delete_merchant_rule') {
      const rules = deleteMerchantRule_(payload.merchantKey);
      return jsonOut_({ ok: true, rules: rules });
    }

    return jsonOut_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
