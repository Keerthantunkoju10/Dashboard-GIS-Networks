/**
 * Google Apps Script — Two-Way Sync for GIS Networks Dashboard
 * Linked Google Sheet ID: 1CEYubHBBqS25U4JVbhwZG6GzZxW37QDjcNetnr8WZ88
 * Sheet Tab: COLONIES
 * Columns (A-K):
 *   A: SNO
 *   B: SECTION
 *   C: DTR NAME
 *   D: DTR CODE
 *   E: ALLOTED DATE
 *   F: FINISHED DATE
 *   G: WORK (LT NETWORK | HT NETWORK | MIGRATION)
 *   H: STATUS (PROGRESS | COMPLETED | HOLD | REJECTED)
 *   I: POLES COUNT (DASHBOARD)
 *   J: POLES COUNT (FINAL)
 *   K: REASON
 */

var SPREADSHEET_ID = '1CEYubHBBqS25U4JVbhwZG6GzZxW37QDjcNetnr8WZ88';
var SHEET_NAME = 'COLONIES';

function getColoniesSheet() {
  return SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
}

function formatDateCell(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone() || 'Asia/Kolkata', 'yyyy-MM-dd');
  }
  return String(val).trim();
}

function parseDateInput(str) {
  if (!str) return '';
  var s = String(str).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    var p = s.split('-');
    return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
  }
  return s;
}

function parseNumeric(val) {
  if (val === null || val === undefined) return 0;
  var s = String(val).trim();
  if (!s || s === '-' || s === 'None' || s === 'N/A') return 0;
  var cleaned = s.replace(/,/g, '');
  var num = Number(cleaned);
  if (!isNaN(num)) return Math.round(num);
  var m = cleaned.match(/\d+/);
  return m ? parseInt(m[0], 10) : 0;
}

function normalizeCell(v) {
  if (v === null || v === undefined) return '';
  var s = String(v).trim();
  if (s === '') return '';
  return /^\d+$/.test(s) ? Number(s) : s;
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.action === 'ping') {
      return jsonOut({ ok: true, connected: true, sheetName: SHEET_NAME });
    }
    var sheet = getColoniesSheet();
    var lastRow = sheet.getLastRow();
    var values = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, 11).getValues() : [];
    var records = [];
    for (var i = 0; i < values.length; i++) {
      var r = values[i];
      var hasData = false;
      for (var c = 1; c < 11; c++) {
        if (r[c] !== null && r[c] !== undefined && String(r[c]).trim() !== '') { hasData = true; break; }
      }
      if (!hasData) continue;
      records.push({
        row: i + 2,
        sno: r[0] != null ? String(r[0]).trim() : '',
        section: r[1] != null ? String(r[1]).trim() : '',
        dtrName: r[2] != null ? String(r[2]).trim() : '',
        dtrCode: r[3] != null ? String(r[3]).trim() : '',
        allotedDate: formatDateCell(r[4]),
        finishedDate: formatDateCell(r[5]),
        work: (r[6] != null ? String(r[6]).trim().toUpperCase() : '') || 'LT NETWORK',
        status: (r[7] != null ? String(r[7]).trim().toUpperCase() : '') || 'PROGRESS',
        dashboardRaw: r[8] != null ? String(r[8]).trim() : '',
        finalRaw: r[9] != null ? String(r[9]).trim() : '',
        dashboardCount: parseNumeric(r[8]),
        finalCount: parseNumeric(r[9]),
        reason: r[10] != null ? String(r[10]).trim() : ''
      });
    }
    return jsonOut({ ok: true, source: 'apps-script', count: records.length, updatedAt: new Date().toISOString(), records: records });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  }
}

function findNextEmptyRow(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { row: 2, sno: 1 };
  var values = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
  var maxSno = 0;
  for (var i = 0; i < values.length; i++) {
    var r = values[i];
    var hasData = false;
    for (var c = 1; c < 11; c++) {
      if (r[c] !== null && r[c] !== undefined && String(r[c]).trim() !== '') { hasData = true; break; }
    }
    if (hasData) {
      var n = parseInt(String(r[0] || ''), 10);
      if (!isNaN(n) && n > maxSno) maxSno = n;
    } else {
      return { row: i + 2, sno: r[0] ? r[0] : maxSno + 1 };
    }
  }
  return { row: lastRow + 1, sno: maxSno + 1 };
}

function applyUpdate(sheet, d) {
  var rowNum = parseInt(d.row, 10);
  var ex = sheet.getRange(rowNum, 1, 1, 11).getValues()[0];
  var upd = [
    d.sno !== undefined && d.sno !== '' ? normalizeCell(d.sno) : ex[0],
    d.section !== undefined ? String(d.section).trim() : ex[1],
    d.dtrName !== undefined ? String(d.dtrName).trim() : ex[2],
    d.dtrCode !== undefined ? normalizeCell(d.dtrCode) : ex[3],
    d.allotedDate !== undefined && d.allotedDate !== '' ? parseDateInput(d.allotedDate) : ex[4],
    d.finishedDate !== undefined ? parseDateInput(d.finishedDate) : ex[5],
    d.work !== undefined ? String(d.work).trim().toUpperCase() : ex[6],
    d.status !== undefined ? String(d.status).trim().toUpperCase() : ex[7],
    d.dashboardCount !== undefined ? normalizeCell(d.dashboardCount) : ex[8],
    d.finalCount !== undefined ? normalizeCell(d.finalCount) : ex[9],
    d.reason !== undefined ? String(d.reason).trim() : ex[10]
  ];
  sheet.getRange(rowNum, 1, 1, 11).setValues([upd]);
  if (upd[4] instanceof Date) sheet.getRange(rowNum, 5).setNumberFormat('dd-mmm-yyyy');
  if (upd[5] instanceof Date) sheet.getRange(rowNum, 6).setNumberFormat('dd-mmm-yyyy');
  return rowNum;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    var sheet = getColoniesSheet();
    if (body.action === 'ping') return jsonOut({ ok: true, connected: true, sheetName: SHEET_NAME });
    if (body.action === 'updateRow') {
      var r = applyUpdate(sheet, body.data || body);
      SpreadsheetApp.flush();
      return jsonOut({ ok: true, row: r, message: 'Row #' + r + ' updated in Google Sheet.' });
    }
    if (body.action === 'addRow') {
      var d = body.data || body;
      var slot = findNextEmptyRow(sheet);
      var vals = [
        slot.sno,
        String(d.section || '').trim(),
        String(d.dtrName || '').trim(),
        normalizeCell(d.dtrCode),
        parseDateInput(d.allotedDate),
        parseDateInput(d.finishedDate),
        String(d.work || 'LT NETWORK').trim().toUpperCase(),
        String(d.status || 'PROGRESS').trim().toUpperCase(),
        normalizeCell(d.dashboardCount),
        normalizeCell(d.finalCount),
        String(d.reason || '').trim()
      ];
      sheet.getRange(slot.row, 1, 1, 11).setValues([vals]);
      if (vals[4] instanceof Date) sheet.getRange(slot.row, 5).setNumberFormat('dd-mmm-yyyy');
      if (vals[5] instanceof Date) sheet.getRange(slot.row, 6).setNumberFormat('dd-mmm-yyyy');
      SpreadsheetApp.flush();
      return jsonOut({ ok: true, row: slot.row, sno: String(slot.sno), message: 'Added at Row #' + slot.row });
    }
    if (body.action === 'bulkUpdate') {
      var items = body.items || [];
      for (var i = 0; i < items.length; i++) applyUpdate(sheet, items[i]);
      SpreadsheetApp.flush();
      return jsonOut({ ok: true, count: items.length, message: items.length + ' rows synced to Google Sheet.' });
    }
    if (body.action === 'deleteRow') {
      var rNum = parseInt(body.row || (body.data && body.data.row), 10);
      if (!isNaN(rNum) && rNum >= 2 && rNum <= sheet.getLastRow()) {
        sheet.deleteRow(rNum);
        SpreadsheetApp.flush();
        return jsonOut({ ok: true, row: rNum, message: 'Deleted Row #' + rNum });
      }
      return jsonOut({ ok: false, error: 'Invalid row to delete' });
    }
    return jsonOut({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}
