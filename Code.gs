/**
 * Panam — Google Apps Script Backend (with Two-Phone Config Sync)
 *
 * Compatible with all existing Panam PWA actions:
 *   - list
 *   - upsert
 *   - batch_upsert
 * Plus new config & rename actions:
 *   - get_config
 *   - save_config
 *   - rename_category
 *   - rename_subcategory
 *
 * SETUP / UPGRADE (keeps your SAME Web App URL):
 *   1. Open your Google Sheet -> Extensions -> Apps Script.
 *   2. Replace Code.gs with this file (keep your existing PIN in Project Settings
 *      -> Script Properties as `PANAM_PIN`, OR set FALLBACK_PIN below).
 *   3. Click Deploy -> Manage deployments -> Edit (pencil) -> Version: "New version" -> Deploy.
 *      (Do NOT create a new deployment, or the Web App URL changes.)
 */

const CONFIG_SHEET_NAME = 'Config';
const EXPENSES_SHEET_NAME = ''; // Leave blank to auto-detect the tab with an "Entry_ID" header (or first sheet)
const FALLBACK_PIN = 'CHANGE_ME'; // Used only if Script Property PANAM_PIN is not set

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

function getExpectedPin_() {
  const prop = PropertiesService.getScriptProperties().getProperty('PANAM_PIN');
  return String(prop || FALLBACK_PIN || '').trim();
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getExpensesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (EXPENSES_SHEET_NAME) {
    const named = ss.getSheetByName(EXPENSES_SHEET_NAME);
    if (named) return ensureHeaders_(named);
  }
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    const sh = sheets[i];
    if (sh.getName() === CONFIG_SHEET_NAME) continue;
    const lastCol = Math.max(1, sh.getLastColumn());
    const row1 = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(v => String(v || '').trim());
    if (row1.indexOf('Entry_ID') >= 0) return sh;
  }
  const first = sheets.find(s => s.getName() !== CONFIG_SHEET_NAME) || ss.insertSheet('Entries');
  return ensureHeaders_(first);
}

function ensureHeaders_(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
    return sheet;
  }
  const lastCol = Math.max(1, sheet.getLastColumn());
  const row1 = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(v => String(v || '').trim());
  if (row1.indexOf('Entry_ID') < 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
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

function formatDateCell_(val) {
  if (val instanceof Date) {
    const tz = Session.getScriptTimeZone() || 'Asia/Kolkata';
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  return String(val || '').trim();
}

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
      const tz = Session.getScriptTimeZone() || 'Asia/Kolkata';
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
      if (id) idIndex[id] = i + 2; // 1-based sheet row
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
      idIndex[id] = -1; // Prevent dupes within same batch
    }
  });

  if (toAppend.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, toAppend.length, width).setValues(toAppend);
  }
  return { upserted: items.length };
}

function getConfig_() {
  const sh = getConfigSheet_();
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return null;
  const rows = sh.getRange(2, 1, lastRow - 1, 3).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === 'panam_config') {
      const raw = String(rows[i][1] || '').trim();
      if (!raw) return null;
      return JSON.parse(raw);
    }
  }
  return null;
}

function saveConfig_(cfgObj) {
  if (!cfgObj || typeof cfgObj !== 'object') {
    throw new Error('Invalid config object');
  }
  const sh = getConfigSheet_();
  const nowIso = new Date().toISOString();
  const toSave = Object.assign({}, cfgObj, {
    updatedAt: cfgObj.updatedAt || nowIso
  });
  const jsonStr = JSON.stringify(toSave);
  const lastRow = sh.getLastRow();
  if (lastRow > 1) {
    const keys = sh.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || '').trim() === 'panam_config') {
        sh.getRange(i + 2, 1, 1, 3).setValues([['panam_config', jsonStr, nowIso]]);
        return toSave;
      }
    }
  }
  sh.getRange(lastRow + 1, 1, 1, 3).setValues([['panam_config', jsonStr, nowIso]]);
  return toSave;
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

function doGet() {
  return jsonOut_({ ok: true, service: 'panam-api', version: '2.0' });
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

    // Serialize all write actions
    lock.waitLock(10000);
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

    return jsonOut_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
