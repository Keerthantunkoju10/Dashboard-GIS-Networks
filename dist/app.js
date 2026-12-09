/**
 * NeoGeo — GIS Networks Project Performance Management Dashboard
 * Live Two-Way Google Sheets Integration (COLONIES + LT & HT Network Data Models)
 *
 * Linked Sheet: https://docs.google.com/spreadsheets/d/1CEYubHBBqS25U4JVbhwZG6GzZxW37QDjcNetnr8WZ88/edit?usp=sharing
 */

(function () {
  'use strict';

  const CONFIG = {
    sheetId: '1CEYubHBBqS25U4JVbhwZG6GzZxW37QDjcNetnr8WZ88',
    sheetName: 'COLONIES',
    sheetGids: {
      colonies: '0',
      ltModel: '531222138',
      htModel: '181799417',
      samagraModel: '1605215587',
      ltNetworkFields: '182006593',
      htNetworkFields: '706751356'
    },
    sheetUrl: 'https://docs.google.com/spreadsheets/d/1CEYubHBBqS25U4JVbhwZG6GzZxW37QDjcNetnr8WZ88/edit?usp=sharing',
    defaultScriptUrl: '',
    apiSheetEndpoint: '/api/sheet-sync',
    apiAuthEndpoint: '/api/auth-login',
    autoSyncMs: 30000,
    storageKeys: {
      scriptUrl: 'GISNET_APPS_SCRIPT_URL_V1',
      adminCreds: 'GISNET_ADMIN_CREDS_V1',
      userCreds: 'GISNET_USER_CREDS_V1',
      adminSession: 'GISNET_ADMIN_SESSION_V1',
      pendingEdits: 'GISNET_PENDING_EDITS_V1',
      workspaceData: 'GISNET_WORKSPACE_RECORDS_V1',
      deletedRows: 'GISNET_DELETED_ROWS_V1',
      theme: 'GISNET_THEME_V1'
    }
  };

  const state = {
    allRecords: [],
    activeSource: 'all', // all | lt | ht | migration
    activeView: 'overview', // overview | dtrs | month | week | date | section | datamodel | admin
    activeAdminSubTab: 'records', // records | sync | auth
    isAuthenticated: false,
    currentUser: null,
    adminUser: 'admin',
    theme: localStorage.getItem(CONFIG.storageKeys.theme) || 'light',
    scriptUrl: localStorage.getItem(CONFIG.storageKeys.scriptUrl) || CONFIG.defaultScriptUrl,
    envWriteConfigured: false,
    syncMode: 'unlinked',
    lastSyncedAt: null,
    autoSyncTimer: null,
    adminSort: { key: 'row', dir: 'desc' },
    adminFilters: { search: '', work: 'ALL', status: 'ALL', section: 'ALL' },
    dtrsDirSort: { key: 'row', dir: 'desc' },
    dtrsDirFilters: { search: '', section: 'ALL', work: 'ALL', status: 'ALL' },
    dateWiseSelected: 'LATEST',
    sectionSearch: '',
    sectionFilter: 'ALL',
    selectedDrilldownSection: null,
    pendingEdits: loadPendingEdits(),
    dataModel: {
      activeTab: 'lt', // lt | ht | samagra | ltFields | htFields
      ltRows: null,
      htRows: null,
      samagraRows: null,
      ltFieldsRows: null,
      htFieldsRows: null,
      loading: false,
      search: '',
      asset: 'ALL',
      geom: 'ALL',
      mo: 'ALL',
      showAll: false
    },
    charts: {
      daily: null,
      section: null,
      month: null,
      week: null
    }
  };

  const APPS_SCRIPT_SNIPPET = `var SPREADSHEET_ID = '${CONFIG.sheetId}';
var SHEET_NAME = '${CONFIG.sheetName}';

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
  if (/^\\d{4}-\\d{2}-\\d{2}$/.test(s)) {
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
  var m = cleaned.match(/\\d+/);
  return m ? parseInt(m[0], 10) : 0;
}

function normalizeCell(v) {
  if (v === null || v === undefined) return '';
  var s = String(v).trim();
  if (s === '') return '';
  return /^\\d+$/.test(s) ? Number(s) : s;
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
}`;

  /* ==========================================================================
     Utility & Storage Helpers
     ========================================================================== */

  function loadPendingEdits() {
    try {
      const raw = localStorage.getItem(CONFIG.storageKeys.pendingEdits);
      return raw ? JSON.parse(raw) : {};
    } catch {
      return {};
    }
  }

  function savePendingEdits() {
    localStorage.setItem(CONFIG.storageKeys.pendingEdits, JSON.stringify(state.pendingEdits));
  }

  function loadWorkspaceData() {
    try {
      const raw = localStorage.getItem(CONFIG.storageKeys.workspaceData);
      return raw ? JSON.parse(raw) : null;
    } catch {
      return null;
    }
  }

  function saveWorkspaceData() {
    try {
      if (Array.isArray(state.allRecords) && state.allRecords.length > 0) {
        localStorage.setItem(CONFIG.storageKeys.workspaceData, JSON.stringify(state.allRecords));
      }
    } catch (e) {
      console.warn('Failed to save workspace data:', e);
    }
  }

  function loadDeletedRows() {
    try {
      const raw = localStorage.getItem(CONFIG.storageKeys.deletedRows);
      return raw ? JSON.parse(raw) : [];
    } catch {
      return [];
    }
  }

  function saveDeletedRows(rows) {
    try {
      localStorage.setItem(CONFIG.storageKeys.deletedRows, JSON.stringify(rows));
    } catch { /* ignore */ }
  }

  function formatIndianNumber(n) {
    return (Number(n) || 0).toLocaleString('en-IN');
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function parseNumeric(val) {
    if (val === null || val === undefined) return 0;
    const s = String(val).trim();
    if (!s || s === '-' || s === 'None' || s === 'N/A') return 0;
    if (s.includes(',')) {
      if (/^\d{1,3}(,\d{2,3})+$/.test(s)) {
        return parseInt(s.replace(/,/g, ''), 10) || 0;
      }
      const parts = s.split(',').map((p) => parseInt(p.trim(), 10)).filter((n) => !Number.isNaN(n));
      if (parts.length > 1) return parts.reduce((a, b) => a + b, 0);
    }
    const cleaned = s.replace(/,/g, '');
    const n = Number(cleaned);
    if (!Number.isNaN(n)) return Math.round(n);
    const m = cleaned.match(/\d+/);
    return m ? parseInt(m[0], 10) : 0;
  }

  function normalizeSectionKey(section) {
    const raw = String(section || '').trim();
    if (!raw || raw === '-') return 'UNASSIGNED';
    return raw.replace(/\s+/g, ' ');
  }

  function formatDisplayDate(isoDate) {
    if (!isoDate || !/^\d{4}-\d{2}-\d{2}$/.test(isoDate)) return isoDate || '—';
    const [y, m, d] = isoDate.split('-').map(Number);
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    return `${String(d).padStart(2, '0')}-${months[m - 1]}-${y}`;
  }

  function formatShortDate(isoDate) {
    if (!isoDate || !/^\d{4}-\d{2}-\d{2}$/.test(isoDate)) return isoDate || '';
    const [, m, d] = isoDate.split('-').map(Number);
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    return `${String(d).padStart(2, '0')} ${months[m - 1]}`;
  }

  function formatMonthLabel(ym) {
    if (!ym || !/^\d{4}-\d{2}$/.test(ym)) return ym || 'Unknown';
    const [y, m] = ym.split('-').map(Number);
    const months = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
    return `${months[m - 1]} ${y}`;
  }

  function getWeekStart(isoDate) {
    if (!isoDate || !/^\d{4}-\d{2}-\d{2}$/.test(isoDate)) return '';
    const [y, m, d] = isoDate.split('-').map(Number);
    const dt = new Date(y, m - 1, d);
    const day = dt.getDay();
    const diff = day === 0 ? -6 : 1 - day;
    dt.setDate(dt.getDate() + diff);
    return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
  }

  function addDays(isoDate, days) {
    const [y, m, d] = isoDate.split('-').map(Number);
    const dt = new Date(y, m - 1, d);
    dt.setDate(dt.getDate() + days);
    return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
  }

  function parseCSV(text) {
    const rows = [];
    let row = [];
    let field = '';
    let inQuotes = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      const next = text[i + 1];
      if (inQuotes) {
        if (ch === '"' && next === '"') {
          field += '"';
          i++;
        } else if (ch === '"') {
          inQuotes = false;
        } else {
          field += ch;
        }
      } else {
        if (ch === '"') inQuotes = true;
        else if (ch === ',') { row.push(field); field = ''; }
        else if (ch === '\r' && next === '\n') { row.push(field); rows.push(row); row = []; field = ''; i++; }
        else if (ch === '\n' || ch === '\r') { row.push(field); rows.push(row); row = []; field = ''; }
        else field += ch;
      }
    }
    if (field.length > 0 || row.length > 0) {
      row.push(field);
      rows.push(row);
    }
    return rows;
  }

  function normalizeCsvDate(raw) {
    if (!raw) return '';
    const s = String(raw).trim();
    if (!s) return '';
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;

    const dmyMon = s.match(/^(\d{1,2})[-\s]([A-Za-z]{3,})[-\s](\d{2,4})$/);
    if (dmyMon) {
      const months = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
      const mon = months[dmyMon[2].slice(0, 3).toLowerCase()];
      if (mon) {
        const y = dmyMon[3].length === 2 ? `20${dmyMon[3]}` : dmyMon[3];
        return `${y}-${String(mon).padStart(2, '0')}-${String(dmyMon[1]).padStart(2, '0')}`;
      }
    }

    // Google Sheets GViz CSV outputs MM/DD/YYYY (e.g. "11/27/2026")
    const slashNum = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
    if (slashNum) {
      const p1 = parseInt(slashNum[1], 10);
      const p2 = parseInt(slashNum[2], 10);
      const y = slashNum[3];
      let m = p1;
      let d = p2;
      if (p1 > 12 && p2 <= 12) {
        d = p1;
        m = p2;
      }
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }

    const dt = new Date(s);
    if (!Number.isNaN(dt.getTime())) {
      return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
    }
    return s;
  }

  function workBadgeHtml(work) {
    const w = (work || 'LT NETWORK').toUpperCase();
    const cls = w.includes('LT') ? 'lt' : w.includes('HT') ? 'ht' : w.includes('MIGRATION') ? 'migration' : 'other';
    return `<span class="work-badge ${cls}">${escapeHtml(w)}</span>`;
  }

  function showToast(msg, type = 'info') {
    const container = document.getElementById('toastContainer');
    const el = document.createElement('div');
    el.className = `toast ${type}`;
    const icon = type === 'success' ? 'fa-circle-check' : type === 'error' ? 'fa-circle-exclamation' : type === 'warn' ? 'fa-triangle-exclamation' : 'fa-circle-info';
    el.innerHTML = `<i class="fa-solid ${icon}"></i><span>${escapeHtml(msg)}</span>`;
    container.appendChild(el);
    setTimeout(() => {
      el.style.opacity = '0';
      el.style.transform = 'translateX(14px)';
      el.style.transition = 'all 0.25s ease';
      setTimeout(() => el.remove(), 260);
    }, 4200);
  }

  /* ==========================================================================
     Primary Work Stream Filtering
     ========================================================================== */

  function filterBySource(records, source) {
    if (source === 'lt') {
      return records.filter((r) => (r.work || '').toUpperCase().includes('LT'));
    }
    if (source === 'ht') {
      return records.filter((r) => (r.work || '').toUpperCase().includes('HT'));
    }
    if (source === 'migration') {
      return records.filter((r) => (r.work || '').toUpperCase().includes('MIGRATION'));
    }
    return records; // 'all'
  }

  function getActiveRecords() {
    return filterBySource(state.allRecords, state.activeSource);
  }

  function mergePendingEdits(records) {
    const map = new Map();
    records.forEach((r) => map.set(String(r.row), { ...r }));

    Object.entries(state.pendingEdits).forEach(([key, edit]) => {
      if (edit._isNew) {
        if (!map.has(key)) map.set(key, { ...edit });
      } else if (map.has(key)) {
        map.set(key, { ...map.get(key), ...edit, _pendingSync: true });
      }
    });

    return Array.from(map.values()).sort((a, b) => (Number(a.row) || 0) - (Number(b.row) || 0));
  }

  function reconcileRecordsWithRemote(localRecords, remoteRecords) {
    if (!remoteRecords || !remoteRecords.length) return localRecords || [];
    const baseLocal = (localRecords && localRecords.length) ? localRecords : [];
    const deleted = new Set(loadDeletedRows().map(String));

    const remoteMap = new Map();
    remoteRecords.forEach((r) => remoteMap.set(String(r.row), r));

    const merged = [];
    const localSeenKeys = new Set();

    baseLocal.forEach((loc) => {
      const key = String(loc.row);
      if (deleted.has(key)) return;
      localSeenKeys.add(key);

      if (state.pendingEdits && state.pendingEdits[key]) {
        merged.push({ ...loc, ...state.pendingEdits[key] });
      } else if (remoteMap.has(key)) {
        const rem = remoteMap.get(key);
        merged.push({
          ...loc,
          ...rem,
          dtrName: (rem.dtrName && rem.dtrName !== '-') ? rem.dtrName : loc.dtrName,
          section: (rem.section && rem.section !== '-') ? rem.section : loc.section,
          dtrCode: (rem.dtrCode && rem.dtrCode !== '-') ? rem.dtrCode : loc.dtrCode,
          allotedDate: rem.allotedDate || loc.allotedDate
        });
      } else {
        merged.push(loc);
      }
    });

    remoteRecords.forEach((rem) => {
      const key = String(rem.row);
      if (!localSeenKeys.has(key) && !deleted.has(key)) {
        merged.push(rem);
      }
    });

    return merged.sort((a, b) => (Number(a.row) || 0) - (Number(b.row) || 0));
  }

  /* ==========================================================================
     Live Google Sheets Sync (Read & Write)
     ========================================================================== */

  function isWriteConnected() {
    return Boolean(state.envWriteConfigured || (state.scriptUrl && state.scriptUrl.startsWith('https://script.google.com/')));
  }

  async function fetchLiveSheetData(silent = false) {
    const refreshIcon = document.getElementById('refreshIcon');
    if (refreshIcon) refreshIcon.classList.add('fa-spin');

    let fetched = null;
    let sourceLabel = 'unlinked';

    // 1. Try Netlify Serverless Function (/api/sheet-sync) first
    try {
      const qs = state.scriptUrl ? `?scriptUrl=${encodeURIComponent(state.scriptUrl)}` : '';
      const res = await fetch(`${CONFIG.apiSheetEndpoint}${qs}`, { cache: 'no-store' });
      const contentType = res.headers.get('content-type') || '';
      if (res.ok && contentType.includes('application/json')) {
        const data = await res.json();
        const list = data && (data.records || data.colonies);
        if (data && data.ok && Array.isArray(list) && list.length > 0) {
          fetched = list;
          sourceLabel = data.source || 'gviz-csv';
          state.envWriteConfigured = Boolean(data.envConfigured);
        }
      }
    } catch {
      // Running outside Netlify — fallback below
    }

    // 2. Direct Apps Script GET if configured locally
    if (!fetched && state.scriptUrl && state.scriptUrl.startsWith('https://script.google.com/')) {
      try {
        const res = await fetch(`${state.scriptUrl}${state.scriptUrl.includes('?') ? '&' : '?'}action=read`, { cache: 'no-store' });
        if (res.ok) {
          const data = await res.json();
          const list = data && (data.records || data.colonies);
          if (data && data.ok && Array.isArray(list)) {
            fetched = list;
            sourceLabel = 'apps-script';
          }
        }
      } catch {
        // Fallback to GViz CSV
      }
    }

    // 3. Direct Google Sheets GViz CSV (public read-only CORS endpoint)
    if (!fetched) {
      try {
        const csvUrl = `https://docs.google.com/spreadsheets/d/${CONFIG.sheetId}/gviz/tq?tqx=out:csv&gid=${CONFIG.sheetGids.colonies}&_=${Date.now()}`;
        const res = await fetch(csvUrl, { cache: 'no-store' });
        if (res.ok) {
          const text = await res.text();
          const parsed = parseCSV(text);
          const rows = [];
          for (let i = 1; i < parsed.length; i++) {
            const cols = parsed[i];
            const hasData = cols.slice(1, 11).some((v) => v !== undefined && String(v).trim() !== '');
            if (!hasData) continue;
            rows.push({
              row: i + 1,
              sno: String(cols[0] || '').trim(),
              section: String(cols[1] || '').trim(),
              dtrName: String(cols[2] || '').trim(),
              dtrCode: String(cols[3] || '').trim(),
              allotedDate: normalizeCsvDate(cols[4]),
              finishedDate: normalizeCsvDate(cols[5]),
              work: (String(cols[6] || 'LT NETWORK').trim().toUpperCase()) || 'LT NETWORK',
              status: (String(cols[7] || 'PROGRESS').trim().toUpperCase()) || 'PROGRESS',
              dashboardRaw: String(cols[8] || '').trim(),
              finalRaw: String(cols[9] || '').trim(),
              dashboardCount: parseNumeric(cols[8]),
              finalCount: parseNumeric(cols[9]),
              reason: String(cols[10] || '').trim()
            });
          }
          if (rows.length > 0) {
            fetched = rows;
            sourceLabel = 'gviz-csv';
          }
        }
      } catch {
        // Network error handled below
      }
    }

    if (fetched && fetched.length > 0) {
      state.allRecords = reconcileRecordsWithRemote(state.allRecords, fetched);
      state.allRecords = mergePendingEdits(state.allRecords);
      saveWorkspaceData();
      state.syncMode = sourceLabel;
      state.lastSyncedAt = new Date();
      if (!silent) {
        showToast(`Synced ${state.allRecords.length} verified records from Google Sheet (${CONFIG.sheetName})`, 'success');
      }
    } else if (state.allRecords.length === 0) {
      state.syncMode = 'unlinked';
      if (!silent) {
        showToast('No records retrieved from linked Excel / Google Sheet.', 'warn');
      }
    }

    if (refreshIcon) refreshIcon.classList.remove('fa-spin');
    updateSyncStatusUI();
    renderAll();
  }

  async function writeToGoogleSheet(action, payload) {
    // 1. Try Netlify serverless proxy first (uses server-side GOOGLE_APPS_SCRIPT_URL)
    try {
      const res = await fetch(CONFIG.apiSheetEndpoint, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          action,
          scriptUrl: state.scriptUrl || undefined,
          data: payload.data,
          items: payload.items,
          row: payload.row
        })
      });
      const contentType = res.headers.get('content-type') || '';
      if (res.ok && contentType.includes('application/json')) {
        return await res.json();
      }
    } catch {
      // Fallback to direct Apps Script POST when running outside Netlify
    }

    // 2. Direct Apps Script POST (if local override URL is configured)
    if (state.scriptUrl && state.scriptUrl.startsWith('https://script.google.com/')) {
      try {
        const res = await fetch(state.scriptUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({ action, data: payload.data, items: payload.items, row: payload.row }),
          redirect: 'follow'
        });
        const text = await res.text();
        return JSON.parse(text);
      } catch (err) {
        return { ok: false, error: err.message };
      }
    }

    return {
      ok: false,
      needsSetup: true,
      message: 'Connect your Google Apps Script Web App URL in Excel 2-Way Sync Setup (or Netlify Env Vars) to push updates directly to Google Sheets.'
    };
  }

  function updateSyncStatusUI() {
    const count = state.allRecords.length;
    const writeReady = isWriteConnected();
    const pendingCount = Object.keys(state.pendingEdits).length;

    const headerDot = document.getElementById('headerSyncDot');
    const headerText = document.getElementById('headerSyncText');
    const syncPillText = document.getElementById('syncPillText');
    const syncPillDot = document.getElementById('syncPillDot');
    const lastSyncTimeText = document.getElementById('lastSyncTimeText');

    if (headerText) {
      headerText.textContent = writeReady
        ? '2-Way Excel Sync Active'
        : (count === 0 ? 'Google Sheet Linked (0 Rows)' : 'Google Sheet Live Read');
    }
    if (headerDot) headerDot.classList.toggle('amber', count === 0);
    if (syncPillText) syncPillText.textContent = `Live Sheet: ${count} Rows`;
    if (syncPillDot) syncPillDot.classList.toggle('amber', count === 0);
    if (lastSyncTimeText && state.lastSyncedAt) {
      lastSyncTimeText.textContent = `Updated ${state.lastSyncedAt.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}`;
    }

    const banner = document.getElementById('adminSyncStatusBanner');
    const msg = document.getElementById('adminSyncStatusMsg');
    const pushBtn = document.getElementById('btnPushPendingAll');
    const pushText = document.getElementById('btnPushPendingText');
    const syncBtnLabel = document.getElementById('adminSyncBtnLabel');

    if (banner && msg) {
      if (writeReady) {
        banner.className = 'sync-banner connected';
        msg.innerHTML = `<i class="fa-solid fa-circle-check"></i> <strong>Two-Way Google Sheets Sync Active!</strong> Saving any row below immediately updates Google Sheet <strong>${CONFIG.sheetName}</strong> and the live dashboard.`;
      } else {
        banner.className = 'sync-banner setup-needed';
        msg.innerHTML = `<i class="fa-solid fa-circle-info"></i> <strong>Live Read Active${pendingCount ? ` (${pendingCount} local change${pendingCount > 1 ? 's' : ''} queued)` : ''}:</strong> To push Admin status edits back into Google Sheets automatically, paste your deployed Apps Script URL in <em>Excel 2-Way Sync Setup</em>.`;
      }
    }

    if (pushBtn && pushText) {
      if (pendingCount > 0) {
        pushBtn.style.display = 'inline-flex';
        pushText.textContent = `Push ${pendingCount} Pending to Excel`;
      } else {
        pushBtn.style.display = 'none';
      }
    }

    if (syncBtnLabel) {
      syncBtnLabel.textContent = writeReady ? '2-Way Sync: ON' : 'Excel 2-Way Sync';
    }
  }

  /* ==========================================================================
     Rendering All Dashboard Sections
     ========================================================================== */

  function renderAll() {
    renderPrimaryTabCounts();
    renderExecutiveKPIs();
    renderOverview();
    renderDtrsDirectory();
    renderMonthWise();
    renderWeekWise();
    renderDateWise();
    renderSectionWise();
    if (state.isAuthenticated) {
      renderAdminTable();
    }
  }

  function renderPrimaryTabCounts() {
    document.getElementById('countAll').textContent = filterBySource(state.allRecords, 'all').length;
    document.getElementById('countLt').textContent = filterBySource(state.allRecords, 'lt').length;
    document.getElementById('countHt').textContent = filterBySource(state.allRecords, 'ht').length;
    document.getElementById('countMigration').textContent = filterBySource(state.allRecords, 'migration').length;
  }

  function renderExecutiveKPIs() {
    const records = getActiveRecords();
    const totalDash = records.reduce((s, r) => s + (Number(r.dashboardCount) || 0), 0);
    const totalFinal = records.reduce((s, r) => s + (Number(r.finalCount) || 0), 0);
    const completedRows = records.filter((r) => (r.status || '').toUpperCase() === 'COMPLETED');
    const completedFinalPoles = completedRows.reduce((s, r) => s + (Number(r.finalCount) || 0), 0);

    const validDates = records
      .flatMap((r) => [r.finishedDate, r.allotedDate])
      .filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d))
      .sort();
    const lastDate = validDates.length ? validDates[validDates.length - 1] : '';

    document.getElementById('kpiTotalPoles').textContent = formatIndianNumber(totalDash);
    document.getElementById('kpiTotalPolesSub').textContent = `Across ${formatIndianNumber(records.length)} DTR records`;
    document.getElementById('kpiFinalPoles').textContent = formatIndianNumber(totalFinal);
    const pct = totalDash > 0 ? ((totalFinal / totalDash) * 100).toFixed(1) : '0.0';
    document.getElementById('kpiFinalPolesSub').textContent = `${pct}% of dashboard target verified`;
    document.getElementById('kpiLastDate').textContent = formatDisplayDate(lastDate);
    document.getElementById('kpiCompletedDtrs').textContent = formatIndianNumber(completedRows.length);
    document.getElementById('kpiCompletedSub').textContent = `${formatIndianNumber(completedFinalPoles)} finalized poles verified`;
  }

  function computeSectionAggregates(records) {
    const map = new Map();
    records.forEach((r) => {
      const key = normalizeSectionKey(r.section);
      if (key === 'UNASSIGNED') return;
      if (!map.has(key)) {
        map.set(key, {
          section: key,
          total: 0,
          completed: 0,
          hold: 0,
          progress: 0,
          target: 0,
          finalized: 0,
          rows: []
        });
      }
      const agg = map.get(key);
      agg.total += 1;
      const st = (r.status || '').toUpperCase();
      if (st === 'COMPLETED') agg.completed += 1;
      else if (st === 'PROGRESS') agg.progress += 1;
      else agg.hold += 1;
      agg.target += Number(r.dashboardCount) || 0;
      agg.finalized += Number(r.finalCount) || 0;
      agg.rows.push(r);
    });

    return Array.from(map.values()).map((s) => {
      const achievement = s.target > 0
        ? (s.finalized / s.target) * 100
        : (s.total > 0 ? (s.completed / s.total) * 100 : 0);
      return { ...s, achievement };
    });
  }

  function renderOverview() {
    const records = getActiveRecords();
    const totalDash = records.reduce((s, r) => s + (Number(r.dashboardCount) || 0), 0);
    const totalFinal = records.reduce((s, r) => s + (Number(r.finalCount) || 0), 0);
    const completedCount = records.filter((r) => (r.status || '').toUpperCase() === 'COMPLETED').length;
    const holdCount = records.filter((r) => (r.status || '').toUpperCase() === 'HOLD').length;
    const progressCount = records.filter((r) => (r.status || '').toUpperCase() === 'PROGRESS').length;
    const rejectedCount = records.filter((r) => (r.status || '').toUpperCase() === 'REJECTED').length;

    const sections = new Set(records.map((r) => normalizeSectionKey(r.section)).filter((c) => c !== 'UNASSIGNED'));
    const dates = records.map((r) => r.allotedDate).filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d)).sort();
    const uniqueDays = new Set(dates).size;
    const minDate = dates[0] || '';
    const maxDate = dates[dates.length - 1] || '';

    const overallAch = totalDash > 0 ? Math.round((totalFinal / totalDash) * 100) : 0;
    const taskComp = records.length > 0 ? ((completedCount / records.length) * 100).toFixed(1) : '0.0';

    const streamLabels = {
      all: 'OVERALL PERFORMANCE — ALL GIS NETWORKS',
      lt: 'LT NETWORK PERFORMANCE STREAM',
      ht: 'HT NETWORK PERFORMANCE STREAM',
      migration: 'MIGRATION WORK PERFORMANCE STREAM'
    };

    document.getElementById('overviewStreamBadge').textContent = streamLabels[state.activeSource];
    document.getElementById('overviewHeading').textContent = minDate
      ? `Output Performance From ${formatDisplayDate(minDate)}`
      : 'GIS Network Poles & DTR Output Performance';
    document.getElementById('overviewSubtext').textContent = minDate
      ? `Overall DTR & pole performance calculated live from Google Sheet COLONIES records (${formatDisplayDate(minDate)} to ${formatDisplayDate(maxDate)})`
      : 'Overall DTR & pole performance calculated live from Google Sheet COLONIES records';

    document.getElementById('overviewStatusChips').innerHTML = `
      <span class="summary-chip green"><i class="fa-solid fa-check"></i> Completed: ${completedCount}</span>
      <span class="summary-chip blue"><i class="fa-solid fa-spinner"></i> Progress: ${progressCount}</span>
      <span class="summary-chip amber"><i class="fa-solid fa-pause"></i> Hold: ${holdCount + rejectedCount}</span>
    `;

    document.getElementById('mkTarget').textContent = formatIndianNumber(totalDash);
    document.getElementById('mkFinalized').textContent = formatIndianNumber(totalFinal);
    document.getElementById('mkSections').textContent = formatIndianNumber(sections.size);
    document.getElementById('mkDays').textContent = formatIndianNumber(uniqueDays);
    document.getElementById('mkCompleted').textContent = formatIndianNumber(completedCount);
    document.getElementById('mkAchievement').textContent = `${overallAch}%`;
    document.getElementById('mkPending').textContent = formatIndianNumber(holdCount + progressCount + rejectedCount);
    document.getElementById('mkTaskCompletion').textContent = `${taskComp}%`;
    document.getElementById('mkTaskProgressBar').style.width = `${Math.min(100, Number(taskComp))}%`;

    const sectionAggs = computeSectionAggregates(records);
    const rankedPool = sectionAggs.filter((c) => c.target > 0);
    const pool = rankedPool.length >= 3 ? rankedPool : sectionAggs;

    const top3 = [...pool].sort((a, b) => b.achievement - a.achievement || b.finalized - a.finalized).slice(0, 3);
    const least3 = [...pool].sort((a, b) => a.achievement - b.achievement || a.finalized - b.finalized).slice(0, 3);

    const renderPerfRows = (list) => {
      if (!list.length) {
        return `<tr><td colspan="4" style="color: var(--text-muted); padding: 14px;">No section records in this view</td></tr>`;
      }
      return list.map((s) => `
        <tr>
          <td><span class="perf-link" data-drill-section="${escapeHtml(s.section)}">${escapeHtml(s.section)}</span></td>
          <td>${formatIndianNumber(s.target)}</td>
          <td>${formatIndianNumber(s.finalized)}</td>
          <td><strong>${s.achievement.toFixed(1)}%</strong></td>
        </tr>
      `).join('');
    };

    document.getElementById('topPerformersBody').innerHTML = renderPerfRows(top3);
    document.getElementById('leastPerformersBody').innerHTML = renderPerfRows(least3);

    document.querySelectorAll('.perf-link[data-drill-section]').forEach((el) => {
      el.addEventListener('click', () => {
        state.selectedDrilldownSection = el.getAttribute('data-drill-section');
        switchView('section');
      });
    });

    renderOverviewCharts(records, sectionAggs);
  }

  function adjustColorBrightness(hex, percent) {
    if (!hex || !hex.startsWith('#')) return hex;
    const num = parseInt(hex.slice(1), 16);
    const amt = Math.round(2.55 * percent);
    const R = Math.min(255, Math.max(0, (num >> 16) + amt));
    const G = Math.min(255, Math.max(0, ((num >> 8) & 0x00FF) + amt));
    const B = Math.min(255, Math.max(0, (num & 0x0000FF) + amt));
    return `#${(0x1000000 + (R << 16) + (G << 8) + B).toString(16).slice(1)}`;
  }

  function renderOverviewCharts(records, sectionAggs) {
    const isDark = state.theme === 'dark';
    const gridColor = isDark ? 'rgba(255, 255, 255, 0.08)' : 'rgba(0, 0, 0, 0.06)';

    // Chart 1: Daily Target vs Finalized Poles
    const byDate = new Map();
    records.forEach((r) => {
      if (!r.allotedDate) return;
      if (!byDate.has(r.allotedDate)) byDate.set(r.allotedDate, { target: 0, finalized: 0 });
      const entry = byDate.get(r.allotedDate);
      entry.target += Number(r.dashboardCount) || 0;
      entry.finalized += Number(r.finalCount) || 0;
    });

    const sortedDates = Array.from(byDate.keys()).sort();
    const displayDates = sortedDates.slice(-36);
    const labelsDaily = displayDates.map(formatShortDate);
    const targetData = displayDates.map((d) => byDate.get(d).target);
    const finalData = displayDates.map((d) => byDate.get(d).finalized);

    const ctxDaily = document.getElementById('dailyTargetChart').getContext('2d');
    if (state.charts.daily) state.charts.daily.destroy();
    state.charts.daily = new Chart(ctxDaily, {
      type: 'bar',
      data: {
        labels: labelsDaily,
        datasets: [
          {
            label: 'Dashboard Poles',
            data: targetData,
            backgroundColor: '#3b6fd4',
            hoverBackgroundColor: '#2352ac',
            borderColor: '#2b58b2',
            borderWidth: 1,
            borderRadius: 4,
            maxBarThickness: 46
          },
          {
            label: 'Finalized Poles',
            data: finalData,
            backgroundColor: '#0e9f6e',
            hoverBackgroundColor: '#057a55',
            borderColor: '#0b825a',
            borderWidth: 1,
            borderRadius: 4,
            maxBarThickness: 46
          }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        plugins: {
          legend: {
            position: 'top',
            labels: { boxWidth: 12, font: { size: 11, weight: '600' }, usePointStyle: true, pointStyle: 'circle' }
          },
          tooltip: {
            backgroundColor: 'rgba(15, 23, 42, 0.94)',
            padding: 12,
            callbacks: {
              title: (items) => items.length ? `Allotted Date: ${formatDisplayDate(displayDates[items[0].dataIndex])}` : '',
              label: (ctx) => `  ${ctx.dataset.label}: ${formatIndianNumber(ctx.parsed.y)} poles`,
              afterBody: (items) => {
                if (items.length >= 2) {
                  const target = items[0].parsed.y || 0;
                  const final = items[1].parsed.y || 0;
                  const ach = target > 0 ? ((final / target) * 100).toFixed(1) : '0.0';
                  return [`  Achievement: ${ach}%`];
                }
                return [];
              }
            }
          }
        },
        scales: {
          x: { grid: { display: false }, ticks: { font: { size: 10 }, maxRotation: 45, minRotation: 0 } },
          y: {
            beginAtZero: true,
            grid: { color: gridColor },
            ticks: { font: { size: 10.5 }, callback: (v) => formatIndianNumber(v) }
          }
        }
      }
    });

    // Chart 2: Section Achievement %
    const sortedSections = [...sectionAggs].sort((a, b) => b.achievement - a.achievement).slice(0, 18);
    const sectionLabels = sortedSections.map((s) => s.section);
    const sectionVals = sortedSections.map((s) => Number(s.achievement.toFixed(1)));
    const sectionColors = sectionVals.map((v) => {
      if (v >= 90) return '#059669';
      if (v >= 65) return '#f59e0b';
      if (v >= 35) return '#f97316';
      return '#ef4444';
    });

    const ctxSec = document.getElementById('sectionAchievementChart').getContext('2d');
    if (state.charts.section) state.charts.section.destroy();
    state.charts.section = new Chart(ctxSec, {
      type: 'bar',
      data: {
        labels: sectionLabels,
        datasets: [
          {
            label: 'Achievement %',
            data: sectionVals,
            backgroundColor: sectionColors,
            hoverBackgroundColor: sectionColors.map((c) => adjustColorBrightness(c, -12)),
            borderColor: sectionColors.map((c) => adjustColorBrightness(c, -22)),
            borderWidth: 1,
            borderRadius: 6,
            maxBarThickness: 46
          }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: { display: false },
          tooltip: {
            backgroundColor: 'rgba(15, 23, 42, 0.94)',
            padding: 12,
            callbacks: {
              title: (items) => items.length ? `Section: ${sortedSections[items[0].dataIndex].section}` : '',
              label: (ctx) => {
                const s = sortedSections[ctx.dataIndex];
                return [
                  `  Achievement: ${s.achievement.toFixed(1)}%`,
                  `  Finalized Poles: ${formatIndianNumber(s.finalized)}`,
                  `  Dashboard Poles: ${formatIndianNumber(s.target)}`,
                  `  DTRs Completed: ${s.completed} of ${s.total}`
                ];
              }
            }
          }
        },
        scales: {
          x: { grid: { display: false }, ticks: { font: { size: 10 }, maxRotation: 35, minRotation: 0 } },
          y: {
            beginAtZero: true,
            suggestedMax: 100,
            grid: { color: gridColor },
            ticks: { callback: (v) => `${v}%`, font: { size: 10.5 } }
          }
        }
      }
    });
  }

  /* ==========================================================================
     Full DTR Details Directory View
     ========================================================================== */

  function renderDtrsDirectory() {
    const all = state.allRecords;
    const tableBody = document.getElementById('dtrsDirectoryBody');
    if (!tableBody) return;

    const uniqueSections = Array.from(new Set(all.map((r) => r.section).filter((c) => c && c !== '-'))).sort();
    const secFilterEl = document.getElementById('dtrsDirSectionFilter');
    if (secFilterEl) {
      const curr = state.dtrsDirFilters.section;
      secFilterEl.innerHTML = `<option value="ALL">All Sections (${uniqueSections.length})</option>` +
        uniqueSections.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('');
      secFilterEl.value = uniqueSections.includes(curr) ? curr : 'ALL';
    }

    const q = (state.dtrsDirFilters.search || '').toLowerCase();
    const secFilter = state.dtrsDirFilters.section;
    const workFilter = state.dtrsDirFilters.work;
    const stFilter = state.dtrsDirFilters.status;

    let filtered = all.filter((r) => {
      if (secFilter !== 'ALL' && r.section !== secFilter) return false;
      if (workFilter !== 'ALL' && (r.work || '').toUpperCase() !== workFilter) return false;
      if (stFilter !== 'ALL' && (r.status || '').toUpperCase() !== stFilter) return false;
      if (!q) return true;
      return `${r.sno} ${r.section} ${r.dtrName} ${r.dtrCode} ${r.work} ${r.status} ${r.reason} ${r.allotedDate} ${r.finishedDate}`.toLowerCase().includes(q);
    });

    const { key, dir } = state.dtrsDirSort;
    const mult = dir === 'asc' ? 1 : -1;
    filtered.sort((a, b) => {
      if (key === 'sno' || key === 'row' || key === 'dashboardCount' || key === 'finalCount') {
        return ((Number(a[key]) || 0) - (Number(b[key]) || 0)) * mult;
      }
      return String(a[key] || '').localeCompare(String(b[key]) || '') * mult;
    });

    const countBadge = document.getElementById('dtrsDirCountBadge');
    if (countBadge) countBadge.textContent = `Showing ${filtered.length} of ${all.length} DTR records`;

    if (filtered.length === 0) {
      tableBody.innerHTML = `<tr><td colspan="12" style="text-align:center; padding:30px; color:var(--text-muted); font-size:13px;">No DTR records match your search / filter criteria.</td></tr>`;
      return;
    }

    tableBody.innerHTML = filtered.map((r) => {
      const st = (r.status || 'PROGRESS').toUpperCase();
      const validSt = ['COMPLETED', 'PROGRESS', 'HOLD', 'REJECTED'].includes(st) ? st : 'PROGRESS';
      const pendingTag = r._pendingSync ? ' <span title="Pending push to Google Sheet" style="color:#d97706;font-size:11px;">●</span>' : '';
      return `
        <tr data-row="${escapeHtml(r.row)}">
          <td><strong>${escapeHtml(r.sno || r.row)}</strong>${pendingTag}</td>
          <td><strong>${escapeHtml(r.section || '-')}</strong></td>
          <td>
            ${isCurrentUserAdmin() ? `
              <a href="javascript:void(0)" class="js-open-edit" data-row="${escapeHtml(r.row)}" style="font-weight:700; color:var(--text-dark); text-decoration:none;" title="Click to edit DTR details">
                ${escapeHtml(r.dtrName || '-')}
                <i class="fa-solid fa-pen" style="font-size:10px; color:#3b82f6; opacity:0.8; margin-left:4px;"></i>
              </a>
            ` : `<strong>${escapeHtml(r.dtrName || '-')}</strong>`}
          </td>
          <td><code>${escapeHtml(r.dtrCode || '-')}</code></td>
          <td>${escapeHtml(formatDisplayDate(r.allotedDate))}</td>
          <td>${escapeHtml(formatDisplayDate(r.finishedDate))}</td>
          <td class="center">${workBadgeHtml(r.work)}</td>
          <td class="center"><span class="status-badge ${validSt.toLowerCase()}">${validSt}</span></td>
          <td class="num">${formatIndianNumber(r.dashboardCount || 0)}</td>
          <td class="num"><strong>${formatIndianNumber(r.finalCount || 0)}</strong></td>
          <td style="max-width:220px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;" title="${escapeHtml(r.reason || '')}">
            ${escapeHtml(r.reason || '—')}
          </td>
          <td class="center">
            ${isCurrentUserAdmin() ? `
              <button type="button" class="action-btn-pill edit-btn js-open-edit" data-row="${escapeHtml(r.row)}" title="Edit DTR Details">
                <i class="fa-solid fa-pen-to-square"></i> Edit
              </button>
            ` : `<span style="color:var(--text-muted); font-size:12px;">—</span>`}
          </td>
        </tr>
      `;
    }).join('');
  }

  /* ==========================================================================
     Month Wise / Week Wise / Date Wise / Section Wise Views
     ========================================================================== */

  function renderMonthWise() {
    const records = getActiveRecords();
    const map = new Map();

    records.forEach((r) => {
      const ym = r.allotedDate && r.allotedDate.length >= 7 ? r.allotedDate.slice(0, 7) : 'Unknown';
      if (!map.has(ym)) map.set(ym, { ym, total: 0, completed: 0, progress: 0, hold: 0, target: 0, finalized: 0 });
      const m = map.get(ym);
      m.total++;
      const st = (r.status || '').toUpperCase();
      if (st === 'COMPLETED') m.completed++;
      else if (st === 'PROGRESS') m.progress++;
      else m.hold++;
      m.target += Number(r.dashboardCount) || 0;
      m.finalized += Number(r.finalCount) || 0;
    });

    const months = Array.from(map.values()).sort((a, b) => a.ym.localeCompare(b.ym));
    document.getElementById('monthCountBadge').textContent = `${months.length} Months`;

    document.getElementById('monthTableBody').innerHTML = months.map((m) => {
      const ach = m.target > 0 ? ((m.finalized / m.target) * 100).toFixed(1) : '0.0';
      return `
        <tr>
          <td><strong>${escapeHtml(formatMonthLabel(m.ym))}</strong></td>
          <td class="center">${m.total}</td>
          <td class="center"><span class="status-badge completed">${m.completed}</span></td>
          <td class="center"><span class="status-badge progress">${m.progress}</span></td>
          <td class="center"><span class="status-badge hold">${m.hold}</span></td>
          <td class="num">${formatIndianNumber(m.target)}</td>
          <td class="num"><strong>${formatIndianNumber(m.finalized)}</strong></td>
          <td class="center"><strong>${ach}%</strong></td>
        </tr>
      `;
    }).join('') || `<tr><td colspan="8" class="center">No monthly records available</td></tr>`;

    const gridColor = state.theme === 'dark' ? 'rgba(255,255,255,0.08)' : '#e9eff6';
    const ctx = document.getElementById('monthWiseChart').getContext('2d');
    if (state.charts.month) state.charts.month.destroy();
    state.charts.month = new Chart(ctx, {
      type: 'bar',
      data: {
        labels: months.map((m) => formatMonthLabel(m.ym)),
        datasets: [
          { label: 'Dashboard Poles', data: months.map((m) => m.target), backgroundColor: '#3b6fd4', borderRadius: 5, maxBarThickness: 56 },
          { label: 'Finalized Poles', data: months.map((m) => m.finalized), backgroundColor: '#0e9f6e', borderRadius: 5, maxBarThickness: 56 }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: { legend: { position: 'top' } },
        scales: {
          x: { grid: { display: false } },
          y: { beginAtZero: true, grid: { color: gridColor } }
        }
      }
    });
  }

  function renderWeekWise() {
    const records = getActiveRecords();
    const map = new Map();

    records.forEach((r) => {
      const ws = getWeekStart(r.allotedDate) || 'Unknown';
      if (!map.has(ws)) map.set(ws, { ws, total: 0, completed: 0, pending: 0, target: 0, finalized: 0 });
      const w = map.get(ws);
      w.total++;
      if ((r.status || '').toUpperCase() === 'COMPLETED') w.completed++;
      else w.pending++;
      w.target += Number(r.dashboardCount) || 0;
      w.finalized += Number(r.finalCount) || 0;
    });

    const weeks = Array.from(map.values()).sort((a, b) => a.ws.localeCompare(b.ws));
    document.getElementById('weekCountBadge').textContent = `${weeks.length} Weeks`;

    document.getElementById('weekTableBody').innerHTML = [...weeks].reverse().map((w) => {
      const end = w.ws !== 'Unknown' ? addDays(w.ws, 6) : '';
      const label = w.ws !== 'Unknown' ? `${formatDisplayDate(w.ws)} to ${formatDisplayDate(end)}` : 'Unknown';
      const ach = w.target > 0 ? ((w.finalized / w.target) * 100).toFixed(1) : '0.0';
      return `
        <tr>
          <td><strong>${escapeHtml(label)}</strong></td>
          <td class="center">${w.total}</td>
          <td class="center"><span class="status-badge completed">${w.completed}</span></td>
          <td class="center"><span class="status-badge hold">${w.pending}</span></td>
          <td class="num">${formatIndianNumber(w.target)}</td>
          <td class="num"><strong>${formatIndianNumber(w.finalized)}</strong></td>
          <td class="center"><strong>${ach}%</strong></td>
        </tr>
      `;
    }).join('') || `<tr><td colspan="7" class="center">No weekly records available</td></tr>`;

    const gridColor = state.theme === 'dark' ? 'rgba(255,255,255,0.08)' : '#e9eff6';
    const ctx = document.getElementById('weekWiseChart').getContext('2d');
    if (state.charts.week) state.charts.week.destroy();
    state.charts.week = new Chart(ctx, {
      type: 'bar',
      data: {
        labels: weeks.map((w) => (w.ws !== 'Unknown' ? formatShortDate(w.ws) : 'Unknown')),
        datasets: [
          { label: 'Target Poles', data: weeks.map((w) => w.target), backgroundColor: '#4f46e5', borderRadius: 4, maxBarThickness: 56 },
          { label: 'Finalized Poles', data: weeks.map((w) => w.finalized), backgroundColor: '#10b981', borderRadius: 4, maxBarThickness: 56 }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: { legend: { position: 'top' } },
        scales: {
          x: { grid: { display: false }, ticks: { maxRotation: 45 } },
          y: { beginAtZero: true, grid: { color: gridColor } }
        }
      }
    });
  }

  function renderDateWise() {
    const records = getActiveRecords();
    const uniqueDates = Array.from(new Set(records.map((r) => r.allotedDate).filter(Boolean))).sort().reverse();
    const sel = document.getElementById('dateWiseSelect');

    if (state.dateWiseSelected === 'LATEST' || (state.dateWiseSelected !== 'ALL' && !uniqueDates.includes(state.dateWiseSelected))) {
      state.dateWiseSelected = uniqueDates[0] || 'ALL';
    }

    sel.innerHTML = `<option value="ALL">All Dates (${uniqueDates.length})</option>` +
      uniqueDates.map((d) => `<option value="${d}">${formatDisplayDate(d)}</option>`).join('');
    sel.value = state.dateWiseSelected;

    const filtered = state.dateWiseSelected === 'ALL'
      ? [...records].sort((a, b) => (b.allotedDate || '').localeCompare(a.allotedDate || ''))
      : records.filter((r) => r.allotedDate === state.dateWiseSelected);

    const totalDash = filtered.reduce((s, r) => s + (Number(r.dashboardCount) || 0), 0);
    const totalFinal = filtered.reduce((s, r) => s + (Number(r.finalCount) || 0), 0);
    const completed = filtered.filter((r) => (r.status || '').toUpperCase() === 'COMPLETED').length;

    document.getElementById('dateWiseStats').innerHTML = `
      <div class="admin-stat-box blue"><div class="as-label">DTR Records</div><div class="as-val">${filtered.length}</div></div>
      <div class="admin-stat-box green"><div class="as-label">Completed</div><div class="as-val">${completed}</div></div>
      <div class="admin-stat-box lavender"><div class="as-label">Dashboard Poles</div><div class="as-val">${formatIndianNumber(totalDash)}</div></div>
      <div class="admin-stat-box mint"><div class="as-label">Finalized Poles</div><div class="as-val">${formatIndianNumber(totalFinal)}</div></div>
    `;

    document.getElementById('dateTableBody').innerHTML = filtered.map((r) => `
      <tr data-row="${escapeHtml(r.row)}">
        <td>${escapeHtml(r.sno)}</td>
        <td>${escapeHtml(formatDisplayDate(r.allotedDate))}</td>
        <td>${escapeHtml(formatDisplayDate(r.finishedDate))}</td>
        <td><strong>${escapeHtml(r.section)}</strong></td>
        <td>${escapeHtml(r.dtrName)}</td>
        <td><code>${escapeHtml(r.dtrCode)}</code></td>
        <td class="center">${workBadgeHtml(r.work)}</td>
        <td class="center"><span class="status-badge ${(r.status || 'progress').toLowerCase()}">${escapeHtml(r.status)}</span></td>
        <td class="num">${formatIndianNumber(r.dashboardCount)}</td>
        <td class="num"><strong>${formatIndianNumber(r.finalCount)}</strong></td>
        <td>${escapeHtml(r.reason || '—')}</td>
        <td class="center">
          ${isCurrentUserAdmin() ? `
            <button type="button" class="action-btn-pill edit-btn js-open-edit" data-row="${escapeHtml(r.row)}" title="Edit DTR Details">
              <i class="fa-solid fa-pen-to-square"></i> Edit
            </button>
          ` : `<span style="color:var(--text-muted); font-size:12px;">—</span>`}
        </td>
      </tr>
    `).join('') || `<tr><td colspan="12" class="center">No DTR records for selected date</td></tr>`;
  }

  function renderSectionWise() {
    const records = getActiveRecords();
    const aggs = computeSectionAggregates(records).sort((a, b) => b.total - a.total);

    const filterSel = document.getElementById('sectionFilterSelect');
    const prevVal = state.sectionFilter;
    filterSel.innerHTML = `<option value="ALL">All Sections (${aggs.length})</option>` +
      aggs.map((s) => `<option value="${escapeHtml(s.section)}">${escapeHtml(s.section)}</option>`).join('');
    filterSel.value = aggs.some((s) => s.section === prevVal) ? prevVal : 'ALL';

    const q = state.sectionSearch.toLowerCase();
    const visible = aggs.filter((s) => {
      if (state.sectionFilter !== 'ALL' && s.section !== state.sectionFilter) return false;
      if (!q) return true;
      return s.section.toLowerCase().includes(q) ||
        s.rows.some((r) => (r.dtrName || '').toLowerCase().includes(q) || (r.dtrCode || '').toLowerCase().includes(q));
    });

    document.getElementById('sectionSummaryBody').innerHTML = visible.map((s) => `
      <tr>
        <td><strong>${escapeHtml(s.section)}</strong></td>
        <td class="center">${s.total}</td>
        <td class="center"><span class="status-badge completed">${s.completed}</span></td>
        <td class="center"><span class="status-badge progress">${s.progress}</span></td>
        <td class="center"><span class="status-badge hold">${s.hold}</span></td>
        <td class="num">${formatIndianNumber(s.target)}</td>
        <td class="num"><strong>${formatIndianNumber(s.finalized)}</strong></td>
        <td class="center"><strong>${s.achievement.toFixed(1)}%</strong></td>
        <td class="center">
          <button class="row-save-btn" data-view-section="${escapeHtml(s.section)}">View DTRs</button>
        </td>
      </tr>
    `).join('') || `<tr><td colspan="9" class="center">No sections match your search</td></tr>`;

    document.querySelectorAll('[data-view-section]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.selectedDrilldownSection = btn.getAttribute('data-view-section');
        renderSectionDrilldown(aggs);
      });
    });

    renderSectionDrilldown(aggs);
  }

  function renderSectionDrilldown(aggs) {
    const panel = document.getElementById('sectionDrilldownPanel');
    if (!state.selectedDrilldownSection) {
      panel.style.display = 'none';
      return;
    }
    const found = aggs.find((s) => s.section === state.selectedDrilldownSection);
    if (!found) {
      panel.style.display = 'none';
      return;
    }
    panel.style.display = 'block';
    document.getElementById('sectionDrilldownTitle').textContent = `${found.section} — ${found.rows.length} DTR Records`;
    document.getElementById('sectionDrilldownBody').innerHTML = found.rows.map((r) => `
      <tr data-row="${escapeHtml(r.row)}">
        <td>${escapeHtml(r.sno)}</td>
        <td><strong>${escapeHtml(r.dtrName)}</strong></td>
        <td><code>${escapeHtml(r.dtrCode)}</code></td>
        <td class="center">${workBadgeHtml(r.work)}</td>
        <td>${escapeHtml(formatDisplayDate(r.allotedDate))}</td>
        <td>${escapeHtml(formatDisplayDate(r.finishedDate))}</td>
        <td class="center"><span class="status-badge ${(r.status || 'progress').toLowerCase()}">${escapeHtml(r.status)}</span></td>
        <td class="num">${formatIndianNumber(r.dashboardCount)}</td>
        <td class="num"><strong>${formatIndianNumber(r.finalCount)}</strong></td>
        <td>${escapeHtml(r.reason || '—')}</td>
        <td class="center">
          ${isCurrentUserAdmin() ? `
            <button type="button" class="action-btn-pill edit-btn js-open-edit" data-row="${escapeHtml(r.row)}" title="Edit DTR Details">
              <i class="fa-solid fa-pen-to-square"></i> Edit
            </button>
          ` : `<span style="color:var(--text-muted); font-size:12px;">—</span>`}
        </td>
      </tr>
    `).join('') || `<tr><td colspan="11" class="center">No DTRs for this section</td></tr>`;
  }

  /* ==========================================================================
     Network Data Model Explorer (LT/HT Models, Samagra Name & Field Lists)
     ========================================================================== */

  const DATA_MODEL_TABS = {
    lt: {
      buttonId: 'btnModelLt',
      label: 'LT Network Model',
      sheetTitle: 'Updated Network Data Model (LT Network)',
      gidKey: 'ltModel',
      cacheKey: 'ltRows',
      bundleKey: 'lt',
      kind: 'schema',
      skipHeader: true,
      colCount: 12,
      searchPlaceholder: 'Search asset, field name, alias, domain...'
    },
    ht: {
      buttonId: 'btnModelHt',
      label: 'HT Network Model',
      sheetTitle: 'Updated Network Data Model (HT Network)',
      gidKey: 'htModel',
      cacheKey: 'htRows',
      bundleKey: 'ht',
      kind: 'schema',
      skipHeader: true,
      colCount: 12,
      searchPlaceholder: 'Search asset, field name, alias, domain...'
    },
    samagra: {
      buttonId: 'btnModelSamagra',
      label: 'Samagra Name',
      sheetTitle: 'Samagra Name',
      gidKey: 'samagraModel',
      cacheKey: 'samagraRows',
      bundleKey: 'samagra',
      kind: 'samagra',
      skipHeader: true,
      colCount: 8,
      searchPlaceholder: 'Search structure code, name, feature class, pole type...'
    },
    ltFields: {
      buttonId: 'btnModelLtFields',
      label: 'LT Network',
      sheetTitle: 'LT Network',
      gidKey: 'ltNetworkFields',
      cacheKey: 'ltFieldsRows',
      bundleKey: 'ltFields',
      kind: 'matrix',
      skipHeader: false,
      colCount: 5,
      searchPlaceholder: 'Search LT asset or field name...'
    },
    htFields: {
      buttonId: 'btnModelHtFields',
      label: 'HT Network',
      sheetTitle: 'HT Network',
      gidKey: 'htNetworkFields',
      cacheKey: 'htFieldsRows',
      bundleKey: 'htFields',
      kind: 'matrix',
      skipHeader: false,
      colCount: 5,
      searchPlaceholder: 'Search HT asset or field name...'
    }
  };

  function getDataModelTabConfig(tabKey) {
    return DATA_MODEL_TABS[tabKey] || DATA_MODEL_TABS.lt;
  }

  function parseDataModelRows(rawRows) {
    const rows = [];
    let lastAsset = '';
    let lastFc = '';
    let lastGeom = '';
    let lastField = '';
    let lastAlias = '';
    let lastMo = '';

    for (let i = 0; i < rawRows.length; i++) {
      const c = rawRows[i];
      if (!c || !c.some((v) => v && String(v).trim() !== '')) continue;
      const asset = String(c[1] || '').trim();
      const fc = String(c[2] || '').trim();
      const geom = String(c[3] || '').trim();
      const field = String(c[4] || '').trim();
      const alias = String(c[5] || '').trim();
      const mo = String(c[8] || '').trim();

      if (asset) lastAsset = asset;
      if (fc) lastFc = fc;
      if (geom) lastGeom = geom;
      if (field) lastField = field;
      if (alias) lastAlias = alias;
      if (mo) lastMo = mo;

      rows.push({
        sno: String(c[0] || '').trim(),
        asset,
        fc,
        geom,
        field,
        alias,
        enumVal: String(c[6] || '').trim(),
        domainName: String(c[7] || '').trim(),
        mo,
        dataType: String(c[9] || '').trim(),
        length: String(c[10] || '').trim(),
        remarks: String(c[11] || '').trim(),
        effAsset: asset || lastAsset,
        effFc: fc || lastFc,
        effGeom: geom || lastGeom,
        effField: field || lastField,
        effAlias: alias || lastAlias,
        effMo: mo || lastMo
      });
    }
    return rows;
  }

  function parseSamagraRows(rawRows) {
    const rows = [];
    for (let i = 0; i < rawRows.length; i++) {
      const c = rawRows[i];
      if (!c || !c.some((v) => v && String(v).trim() !== '')) continue;
      rows.push({
        index: rows.length + 1,
        structureCode: String(c[0] || '').trim(),
        structureName: String(c[1] || '').trim(),
        featureClass: String(c[2] || '').trim(),
        filterOne: String(c[3] || '').trim(),
        poleType: String(c[4] || '').trim(),
        height: String(c[5] || '').trim(),
        stayStrut: String(c[6] || '').trim()
      });
    }
    return rows;
  }

  function parseFieldMatrixRows(rawRows, sheetTitle) {
    if (!Array.isArray(rawRows) || rawRows.length === 0) return [];
    let headerIdx = rawRows.findIndex((r) => Array.isArray(r) && r.filter((v) => String(v || '').trim() !== '').length >= 2);
    if (headerIdx < 0) headerIdx = 0;

    const headerRow = rawRows[headerIdx] || [];
    const rows = [];
    for (let colIdx = 0; colIdx < headerRow.length; colIdx++) {
      const asset = String(headerRow[colIdx] || '').trim();
      if (!asset) continue;
      let fieldOrder = 0;
      for (let rIdx = headerIdx + 1; rIdx < rawRows.length; rIdx++) {
        const row = rawRows[rIdx];
        const fieldName = row && colIdx < row.length ? String(row[colIdx] || '').trim() : '';
        if (!fieldName) continue;
        fieldOrder += 1;
        rows.push({
          index: rows.length + 1,
          asset,
          fieldOrder,
          fieldName,
          sourceSheet: sheetTitle
        });
      }
    }
    return rows;
  }

  function parseDataModelByTab(tabKey, rawRows) {
    const cfg = getDataModelTabConfig(tabKey);
    if (cfg.kind === 'samagra') return parseSamagraRows(rawRows);
    if (cfg.kind === 'matrix') return parseFieldMatrixRows(rawRows, cfg.sheetTitle);
    return parseDataModelRows(rawRows);
  }

  function loadBundledDataModel(tabKey) {
    const bundle = window.GIS_NETWORK_DATA_MODEL;
    if (!bundle) return null;
    const cfg = getDataModelTabConfig(tabKey);
    const raw = bundle[cfg.bundleKey];
    if (!Array.isArray(raw) || raw.length === 0) return null;
    return parseDataModelByTab(tabKey, raw);
  }

  async function fetchDataModelTab(tabKey, force = false) {
    const cfg = getDataModelTabConfig(tabKey);
    const cacheKey = cfg.cacheKey;
    if (!force && Array.isArray(state.dataModel[cacheKey]) && state.dataModel[cacheKey].length > 0) {
      renderDataModel();
      return;
    }

    if (!force) {
      const bundled = loadBundledDataModel(tabKey);
      if (bundled && bundled.length > 0) {
        state.dataModel[cacheKey] = bundled;
        renderDataModel();
        return;
      }
    }

    state.dataModel.loading = true;
    const tbody = document.getElementById('dmTableBody');
    if (tbody) tbody.innerHTML = `<tr><td colspan="${cfg.colCount}" class="center" style="padding:26px;"><i class="fa-solid fa-spinner fa-spin"></i> Loading ${escapeHtml(cfg.label)} from Google Sheets...</td></tr>`;

    try {
      const gid = CONFIG.sheetGids[cfg.gidKey];
      const csvUrl = `https://docs.google.com/spreadsheets/d/${CONFIG.sheetId}/gviz/tq?tqx=out:csv&gid=${gid}&_=${Date.now()}`;
      const res = await fetch(csvUrl, { cache: 'no-store' });
      if (!res.ok) throw new Error('HTTP ' + res.status);
      const text = await res.text();
      const parsed = parseCSV(text);
      const rawRows = cfg.skipHeader ? parsed.slice(1) : parsed;
      const liveRows = parseDataModelByTab(tabKey, rawRows);

      const existing = state.dataModel[cacheKey] || loadBundledDataModel(tabKey) || [];
      if (cfg.kind === 'schema' && existing.length > liveRows.length * 2 && liveRows.length < 100) {
        state.dataModel[cacheKey] = existing;
        showToast(`Google Sheet GViz returned filtered view (${liveRows.length} rows); keeping complete ${existing.length}-row ${cfg.label}.`, 'info');
      } else if (liveRows.length > 0) {
        state.dataModel[cacheKey] = liveRows;
        showToast(`Reloaded ${formatIndianNumber(liveRows.length)} ${cfg.label} rows from Google Sheet.`, 'success');
      }
    } catch (err) {
      const fallback = state.dataModel[cacheKey] || loadBundledDataModel(tabKey);
      if (fallback && fallback.length > 0) {
        state.dataModel[cacheKey] = fallback;
        showToast(`Using bundled complete ${cfg.label} (${formatIndianNumber(fallback.length)} rows).`, 'info');
      } else {
        showToast(`Failed to load ${cfg.label}: ${err.message}`, 'error');
        state.dataModel[cacheKey] = [];
      }
    } finally {
      state.dataModel.loading = false;
      renderDataModel();
    }
  }

  function renderDmPills(countsMap, allLabel) {
    const pillsEl = document.getElementById('dmAssetPills');
    if (!pillsEl) return;
    const items = Array.from(countsMap.keys()).sort();
    pillsEl.innerHTML = `<button type="button" class="asset-pill ${state.dataModel.asset === 'ALL' ? 'active' : ''}" data-dm-asset="ALL">${escapeHtml(allLabel)} <span class="asset-pill-count">${items.length}</span></button>` +
      items.map((key) => {
        const info = countsMap.get(key);
        const badge = typeof info === 'object' ? info.fields : info;
        const title = typeof info === 'object' ? `${info.fields} fields / ${info.rows} rows` : `${info} rows`;
        return `<button type="button" class="asset-pill ${state.dataModel.asset === key ? 'active' : ''}" data-dm-asset="${escapeHtml(key)}" title="${escapeHtml(title)}">${escapeHtml(key)} <span class="asset-pill-count">${badge}</span></button>`;
      }).join('');

    pillsEl.querySelectorAll('[data-dm-asset]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.dataModel.asset = btn.getAttribute('data-dm-asset');
        state.dataModel.showAll = false;
        renderDataModel();
      });
    });
  }

  function setSelectOptions(el, values, allLabel, selectedVal, visible = true) {
    if (!el) return 'ALL';
    el.style.display = visible ? '' : 'none';
    if (!visible) return 'ALL';
    el.innerHTML = `<option value="ALL">${escapeHtml(allLabel)} (${values.length})</option>` +
      values.map((v) => `<option value="${escapeHtml(v)}">${escapeHtml(v)}</option>`).join('');
    const nextVal = values.includes(selectedVal) ? selectedVal : 'ALL';
    el.value = nextVal;
    return nextVal;
  }

  function renderDmStats(cards) {
    const statsEl = document.getElementById('dmStatsGrid');
    if (!statsEl) return;
    statsEl.innerHTML = cards.map((c) => `
      <div class="admin-stat-box ${c.color}"><div class="as-label">${escapeHtml(c.label)}</div><div class="as-val">${c.valueHtml}</div></div>
    `).join('');
  }

  function renderDataModel() {
    const active = state.dataModel.activeTab;
    const cfg = getDataModelTabConfig(active);
    const rows = state.dataModel[cfg.cacheKey] || [];

    Object.entries(DATA_MODEL_TABS).forEach(([key, tabCfg]) => {
      const btn = document.getElementById(tabCfg.buttonId);
      if (btn) btn.className = `tool-btn ${active === key ? 'primary' : ''}`;
    });

    const searchInput = document.getElementById('dmSearchInput');
    if (searchInput) searchInput.placeholder = cfg.searchPlaceholder;

    const assetSel = document.getElementById('dmAssetFilter');
    const geomSel = document.getElementById('dmGeomFilter');
    const moSel = document.getElementById('dmMoFilter');
    const thead = document.getElementById('dmTableHead');
    const tbody = document.getElementById('dmTableBody');
    const q = (state.dataModel.search || '').toLowerCase();

    let filtered = [];
    let headerHtml = '';
    let renderRow = () => '';

    if (cfg.kind === 'samagra') {
      const fcCounts = new Map();
      rows.forEach((r) => {
        if (!r.featureClass) return;
        fcCounts.set(r.featureClass, (fcCounts.get(r.featureClass) || 0) + 1);
      });
      const featureClasses = Array.from(fcCounts.keys()).sort();
      const filters = Array.from(new Set(rows.map((r) => r.filterOne).filter(Boolean))).sort();
      const poleTypes = Array.from(new Set(rows.map((r) => r.poleType).filter(Boolean))).sort();

      renderDmPills(fcCounts, 'All Feature Classes');
      state.dataModel.asset = setSelectOptions(assetSel, featureClasses, 'All Feature Classes', state.dataModel.asset, true);
      state.dataModel.geom = setSelectOptions(geomSel, filters, 'All Voltage / Filters', state.dataModel.geom, true);
      state.dataModel.mo = setSelectOptions(moSel, poleTypes, 'All Pole Types', state.dataModel.mo, true);

      renderDmStats([
        { color: 'blue', label: 'Total Structures', valueHtml: formatIndianNumber(rows.length) },
        { color: 'lavender', label: 'Feature Classes', valueHtml: formatIndianNumber(featureClasses.length) },
        { color: 'green', label: 'Voltage / Filters', valueHtml: formatIndianNumber(filters.length) },
        { color: 'mint', label: 'Pole Types', valueHtml: formatIndianNumber(poleTypes.length) }
      ]);

      filtered = rows.filter((r) => {
        if (state.dataModel.asset !== 'ALL' && r.featureClass !== state.dataModel.asset) return false;
        if (state.dataModel.geom !== 'ALL' && r.filterOne !== state.dataModel.geom) return false;
        if (state.dataModel.mo !== 'ALL' && r.poleType !== state.dataModel.mo) return false;
        if (!q) return true;
        return `${r.structureCode} ${r.structureName} ${r.featureClass} ${r.filterOne} ${r.poleType} ${r.height} ${r.stayStrut}`.toLowerCase().includes(q);
      });

      headerHtml = `<tr>
        <th>#</th>
        <th>Structure Code</th>
        <th>Structure Name</th>
        <th>Feature Class</th>
        <th class="center">Voltage / Filter</th>
        <th>Pole Type</th>
        <th class="center">Height</th>
        <th class="center">Stay / Strut</th>
      </tr>`;

      renderRow = (r) => `<tr>
        <td>${r.index}</td>
        <td><code>${escapeHtml(r.structureCode)}</code></td>
        <td><strong>${escapeHtml(r.structureName)}</strong></td>
        <td>${escapeHtml(r.featureClass)}</td>
        <td class="center">${r.filterOne ? `<span class="geom-badge">${escapeHtml(r.filterOne)}</span>` : ''}</td>
        <td>${escapeHtml(r.poleType)}</td>
        <td class="center">${escapeHtml(r.height)}</td>
        <td class="center">${r.stayStrut ? `<span class="mo-badge ${r.stayStrut.toUpperCase() === 'YES' ? 'm' : 'o'}">${escapeHtml(r.stayStrut)}</span>` : ''}</td>
      </tr>`;
    } else if (cfg.kind === 'matrix') {
      const assetCounts = new Map();
      rows.forEach((r) => {
        if (!r.asset) return;
        assetCounts.set(r.asset, (assetCounts.get(r.asset) || 0) + 1);
      });
      const assets = Array.from(assetCounts.keys());
      const uniqueFields = new Set(rows.map((r) => r.fieldName.toLowerCase()));
      const maxFields = assetCounts.size ? Math.max(...assetCounts.values()) : 0;

      renderDmPills(assetCounts, 'All Assets');
      state.dataModel.asset = setSelectOptions(assetSel, assets, 'All Network Assets', state.dataModel.asset, true);
      state.dataModel.geom = setSelectOptions(geomSel, [], '', 'ALL', false);
      state.dataModel.mo = setSelectOptions(moSel, [], '', 'ALL', false);

      renderDmStats([
        { color: 'blue', label: 'Network Assets', valueHtml: formatIndianNumber(assets.length) },
        { color: 'lavender', label: 'Total Asset Fields', valueHtml: formatIndianNumber(rows.length) },
        { color: 'green', label: 'Unique Field Names', valueHtml: formatIndianNumber(uniqueFields.size) },
        { color: 'mint', label: 'Max Fields / Asset', valueHtml: formatIndianNumber(maxFields) }
      ]);

      filtered = rows.filter((r) => {
        if (state.dataModel.asset !== 'ALL' && r.asset !== state.dataModel.asset) return false;
        if (!q) return true;
        return `${r.asset} ${r.fieldName} ${r.sourceSheet}`.toLowerCase().includes(q);
      });

      headerHtml = `<tr>
        <th>#</th>
        <th>Network Asset</th>
        <th class="center">Field #</th>
        <th>Field Name</th>
        <th>Sheet Tab</th>
      </tr>`;

      renderRow = (r) => `<tr>
        <td>${r.index}</td>
        <td><strong>${escapeHtml(r.asset)}</strong></td>
        <td class="center"><span class="geom-badge">${r.fieldOrder}</span></td>
        <td><code>${escapeHtml(r.fieldName)}</code></td>
        <td>${escapeHtml(r.sourceSheet)}</td>
      </tr>`;
    } else {
      const assetFieldCounts = new Map();
      rows.forEach((r) => {
        if (!r.effAsset) return;
        if (!assetFieldCounts.has(r.effAsset)) assetFieldCounts.set(r.effAsset, { rows: 0, fields: 0 });
        const entry = assetFieldCounts.get(r.effAsset);
        entry.rows += 1;
        if (r.field) entry.fields += 1;
      });

      const assets = Array.from(assetFieldCounts.keys()).sort();
      const geoms = Array.from(new Set(rows.map((r) => r.effGeom).filter(Boolean))).sort();

      renderDmPills(assetFieldCounts, 'All Assets');
      state.dataModel.asset = setSelectOptions(assetSel, assets, 'All Network Assets', state.dataModel.asset, true);
      state.dataModel.geom = setSelectOptions(geomSel, geoms, 'All Geometries', state.dataModel.geom, true);
      if (moSel) {
        moSel.style.display = '';
        moSel.innerHTML = `<option value="ALL">Mandatory &amp; Optional</option><option value="M">Mandatory (M)</option><option value="O">Optional (O)</option>`;
        moSel.value = ['ALL', 'M', 'O'].includes(state.dataModel.mo) ? state.dataModel.mo : 'ALL';
        state.dataModel.mo = moSel.value;
      }

      const fieldRows = rows.filter((r) => r.field);
      const mandatoryCount = fieldRows.filter((r) => r.mo.toUpperCase() === 'M').length;
      const optionalCount = fieldRows.filter((r) => r.mo.toUpperCase() === 'O').length;

      renderDmStats([
        { color: 'blue', label: 'Network Assets', valueHtml: formatIndianNumber(assets.length) },
        { color: 'lavender', label: 'Total Fields', valueHtml: formatIndianNumber(fieldRows.length) },
        { color: 'green', label: 'Mandatory (M)', valueHtml: formatIndianNumber(mandatoryCount) },
        { color: 'mint', label: 'Total Spec Rows', valueHtml: `${formatIndianNumber(rows.length)} <span style="font-size:11px;font-weight:600;">(${optionalCount} Opt)</span>` }
      ]);

      const aFilter = state.dataModel.asset;
      const gFilter = state.dataModel.geom;
      const moFilter = state.dataModel.mo;

      filtered = rows.filter((r) => {
        if (aFilter !== 'ALL' && r.effAsset !== aFilter) return false;
        if (gFilter !== 'ALL' && r.effGeom !== gFilter) return false;
        if (moFilter !== 'ALL' && r.effMo.toUpperCase() !== moFilter) return false;
        if (!q) return true;
        return `${r.effAsset} ${r.effFc} ${r.effGeom} ${r.effField} ${r.effAlias} ${r.enumVal} ${r.domainName} ${r.dataType} ${r.remarks}`.toLowerCase().includes(q);
      });

      headerHtml = `<tr>
        <th>SNO</th>
        <th>Network Asset</th>
        <th>Feature Class</th>
        <th class="center">Geometry</th>
        <th>Field Name (DB)</th>
        <th>Alias Name</th>
        <th>Enum</th>
        <th>Domain Name</th>
        <th class="center">M/O</th>
        <th>Data Type</th>
        <th>Length</th>
        <th>Remarks</th>
      </tr>`;

      renderRow = (r) => `<tr>
        <td>${escapeHtml(r.sno)}</td>
        <td><strong>${escapeHtml(r.asset || '↳ ' + r.effAsset)}</strong></td>
        <td>${escapeHtml(r.fc)}</td>
        <td class="center">${r.geom ? `<span class="geom-badge">${escapeHtml(r.geom)}</span>` : ''}</td>
        <td><code>${escapeHtml(r.field)}</code></td>
        <td>${escapeHtml(r.alias)}</td>
        <td>${escapeHtml(r.enumVal)}</td>
        <td>${escapeHtml(r.domainName)}</td>
        <td class="center">${r.mo ? `<span class="mo-badge ${r.mo.toLowerCase() === 'm' ? 'm' : 'o'}">${escapeHtml(r.mo)}</span>` : ''}</td>
        <td>${escapeHtml(r.dataType)}</td>
        <td>${escapeHtml(r.length)}</td>
        <td style="max-width:220px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;" title="${escapeHtml(r.remarks)}">${escapeHtml(r.remarks)}</td>
      </tr>`;
    }

    if (thead) thead.innerHTML = headerHtml;

    const limit = state.dataModel.showAll ? filtered.length : 400;
    const slice = filtered.slice(0, limit);

    const badge = document.getElementById('dmCountBadge');
    const showAllBtn = document.getElementById('btnDmShowAll');
    if (badge) {
      badge.textContent = filtered.length > limit
        ? `Showing first ${limit} of ${formatIndianNumber(filtered.length)} matching rows`
        : `Showing ${formatIndianNumber(filtered.length)} of ${formatIndianNumber(rows.length)} rows`;
    }
    if (showAllBtn) {
      if (filtered.length > 400) {
        showAllBtn.style.display = 'inline-flex';
        showAllBtn.textContent = state.dataModel.showAll ? 'Show First 400' : `Show All ${formatIndianNumber(filtered.length)} Rows`;
      } else {
        showAllBtn.style.display = 'none';
      }
    }

    if (!tbody) return;
    if (!slice.length) {
      tbody.innerHTML = `<tr><td colspan="${cfg.colCount}" class="center" style="padding:24px; color:var(--text-muted);">No matching rows found.</td></tr>`;
      return;
    }

    tbody.innerHTML = slice.map(renderRow).join('');
  }

  function getDataModelExportSpec(tabKey) {
    const cfg = getDataModelTabConfig(tabKey);
    const rows = state.dataModel[cfg.cacheKey] || [];
    if (cfg.kind === 'samagra') {
      const headers = ['structure_code', 'structure_name', 'Feature Class', 'filter_one', 'Pole Type', 'Height', 'Stay/Strut'];
      const valuesList = rows.map((r) => [r.structureCode, r.structureName, r.featureClass, r.filterOne, r.poleType, r.height, r.stayStrut]);
      return { cfg, headers, valuesList };
    }
    if (cfg.kind === 'matrix') {
      const headers = ['#', 'Network Asset', 'Field #', 'Field Name', 'Sheet Tab'];
      const valuesList = rows.map((r) => [r.index, r.asset, r.fieldOrder, r.fieldName, r.sourceSheet]);
      return { cfg, headers, valuesList };
    }
    const headers = ['SNO', 'Network Asset (ObjectName)', 'Feature Class (Alias Name)', 'Geometry', 'FieldNameinDatabase', 'Alias Name', 'Enumerator List', 'DomainName', 'M/O', 'Data Type', 'Length', 'Remarks'];
    const valuesList = rows.map((r) => [r.sno, r.asset, r.fc, r.geom, r.field, r.alias, r.enumVal, r.domainName, r.mo, r.dataType, r.length, r.remarks]);
    return { cfg, headers, valuesList };
  }

  function exportDataModelCSV() {
    const active = state.dataModel.activeTab;
    const { cfg, headers, valuesList } = getDataModelExportSpec(active);
    const lines = [headers.join(',')];
    valuesList.forEach((vals) => {
      lines.push(vals.map((v) => `"${String(v ?? '').replace(/"/g, '""')}"`).join(','));
    });
    const blob = new Blob([lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Network_Data_Model_${active.toUpperCase()}_${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(url);
    showToast(`Exported ${formatIndianNumber(valuesList.length)} ${cfg.label} rows to CSV`, 'success');
  }

  function exportDataModelExcel() {
    if (typeof XLSX === 'undefined') {
      showToast('Excel library is still loading. Try CSV export or retry.', 'warn');
      return;
    }
    const active = state.dataModel.activeTab;
    const { cfg, headers, valuesList } = getDataModelExportSpec(active);
    const sheetRows = valuesList.map((vals) => {
      const obj = {};
      headers.forEach((h, idx) => { obj[h] = vals[idx]; });
      return obj;
    });
    const ws = XLSX.utils.json_to_sheet(sheetRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, cfg.label.slice(0, 31));
    XLSX.writeFile(wb, `Network_Data_Model_${active.toUpperCase()}_${new Date().toISOString().slice(0, 10)}.xlsx`);
    showToast(`Exported ${formatIndianNumber(sheetRows.length)} ${cfg.label} rows to Excel`, 'success');
  }

  /* ==========================================================================
     Admin Authentication & Party Welcome
     ========================================================================== */

  function isCurrentUserAdmin() {
    return Boolean(state.isAuthenticated && state.currentUser && state.currentUser.role === 'admin');
  }

  function getStoredAdminCreds() {
    try {
      const saved = JSON.parse(localStorage.getItem(CONFIG.storageKeys.adminCreds) || 'null');
      if (saved && saved.username && saved.password) return saved;
    } catch { /* none */ }
    return null;
  }

  function updateCredsDisplay() {
    const creds = getStoredAdminCreds();
    const activeName = (creds && creds.username) || (state.currentUser && state.currentUser.username) || state.adminUser || 'Admin';
    const currentDisp = document.getElementById('currentAdminUsernameDisplay');
    if (currentDisp) currentDisp.textContent = activeName;

    const inlineNewUser = document.getElementById('inlineNewUsername');
    if (inlineNewUser && !inlineNewUser.value) inlineNewUser.value = activeName;
    const newAdminUserInput = document.getElementById('newAdminUsername');
    if (newAdminUserInput && !newAdminUserInput.value) newAdminUserInput.value = activeName;
  }

  function saveAdminCredentials(newUsername, newPassword, currentPasswordFallback = '') {
    const u = (newUsername || '').trim();
    const p = (newPassword || '').trim();
    if (!u || u.length < 3) {
      showToast('Admin username must be at least 3 characters.', 'error');
      return false;
    }
    if (p && p.length < 4) {
      showToast('New password must be at least 4 characters.', 'error');
      return false;
    }
    const current = getStoredAdminCreds();
    const targetPassword = p || (current && current.password) || currentPasswordFallback;
    if (!targetPassword) {
      showToast('Please provide a password to save local admin override.', 'error');
      return false;
    }
    const updatedCreds = {
      username: u,
      password: targetPassword,
      updatedAt: new Date().toISOString()
    };
    localStorage.setItem(CONFIG.storageKeys.adminCreds, JSON.stringify(updatedCreds));
    state.adminUser = u;
    if (state.currentUser && state.currentUser.role === 'admin') {
      state.currentUser.username = u;
      sessionStorage.setItem(CONFIG.storageKeys.adminSession, JSON.stringify(state.currentUser));
    }
    updateCredsDisplay();
    updateHeaderAuthUI();
    updateAdminAuthUI();
    return true;
  }

  async function verifyCurrentAdminPassword(curPassword) {
    const localCreds = getStoredAdminCreds();
    if (localCreds && curPassword === localCreds.password) {
      return true;
    }
    const activeUser = (state.currentUser && state.currentUser.username) || state.adminUser || '';
    const auth = await authenticateCredentials(activeUser, curPassword);
    return Boolean(auth && auth.role === 'admin');
  }

  async function authenticateCredentials(userRaw, passRaw) {
    const u = (userRaw || '').trim();
    const p = passRaw || '';
    if (!u || !p) return null;

    // 1. Check browser-local admin override if explicitly saved by the admin
    const localAdmin = getStoredAdminCreds();
    if (localAdmin && u.toLowerCase() === localAdmin.username.toLowerCase() && p === localAdmin.password) {
      return { username: localAdmin.username, role: 'admin', authMethod: 'local-override' };
    }

    // 2. Authenticate securely via Netlify Serverless Function (/api/auth-login)
    try {
      const res = await fetch(CONFIG.apiAuthEndpoint, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ username: u, password: p })
      });
      const contentType = res.headers.get('content-type') || '';
      if (contentType.includes('application/json')) {
        const json = await res.json();
        if (res.ok && json && json.authenticated && json.user) {
          return json.user;
        }
        if (res.status === 503 && json && json.error) {
          showToast(json.error, 'error');
        }
      }
    } catch {
      // Backend unavailable (static file preview without Netlify)
    }

    return null;
  }

  /* ==========================================================================
     Theme Management System (Light / Dark Mode)
     ========================================================================== */

  function applyTheme(themeName, save = true) {
    const validTheme = themeName === 'dark' ? 'dark' : 'light';
    state.theme = validTheme;
    document.documentElement.setAttribute('data-theme', validTheme);

    const hIcon = document.getElementById('headerThemeToggleIcon');
    const hText = document.getElementById('headerThemeToggleText');
    if (hIcon) hIcon.className = validTheme === 'dark' ? 'fa-solid fa-sun' : 'fa-solid fa-moon';
    if (hText) hText.textContent = validTheme === 'dark' ? 'Light' : 'Dark';

    const pIcon = document.getElementById('portalThemeToggleIcon');
    if (pIcon) pIcon.className = validTheme === 'dark' ? 'fa-solid fa-sun' : 'fa-solid fa-moon';

    const cardLight = document.getElementById('themeChoiceLight');
    const cardDark = document.getElementById('themeChoiceDark');
    if (cardLight) cardLight.classList.toggle('active', validTheme === 'light');
    if (cardDark) cardDark.classList.toggle('active', validTheme === 'dark');

    const themeBadge = document.getElementById('themeActiveBadge');
    if (themeBadge) {
      if (validTheme === 'dark') {
        themeBadge.textContent = 'DARK THEME';
        themeBadge.style.background = '#312e81';
        themeBadge.style.color = '#c7d2fe';
      } else {
        themeBadge.textContent = 'LIGHT THEME';
        themeBadge.style.background = '#e0e7ff';
        themeBadge.style.color = '#4338ca';
      }
    }

    if (typeof Chart !== 'undefined') {
      const isDark = validTheme === 'dark';
      Chart.defaults.color = isDark ? '#cbd5e1' : '#475569';
      Chart.defaults.borderColor = isDark ? 'rgba(255, 255, 255, 0.08)' : 'rgba(0, 0, 0, 0.06)';
      if (state.charts.daily || state.charts.month || state.charts.week) {
        try {
          renderOverview();
          renderMonthWise();
          renderWeekWise();
        } catch { /* ignore */ }
      }
    }

    if (save) localStorage.setItem(CONFIG.storageKeys.theme, validTheme);
  }

  function toggleTheme() {
    const nextTheme = state.theme === 'dark' ? 'light' : 'dark';
    applyTheme(nextTheme, true);
    showToast(`Switched to ${nextTheme === 'dark' ? 'Dark' : 'Light'} theme!`, 'info');
  }

  function updateAuthTabSettingsUI() {
    updateCredsDisplay();
    const creds = getStoredAdminCreds();
    const inlineNewUser = document.getElementById('inlineNewUsername');
    if (inlineNewUser) {
      inlineNewUser.value = (creds && creds.username) || (state.currentUser && state.currentUser.username) || state.adminUser || '';
    }
    const cardLight = document.getElementById('themeChoiceLight');
    const cardDark = document.getElementById('themeChoiceDark');
    if (cardLight) cardLight.classList.toggle('active', state.theme === 'light');
    if (cardDark) cardDark.classList.toggle('active', state.theme === 'dark');
  }

  function triggerWelcomePartyBlast(sessionData) {
    // 1. Multi-Stage Confetti Cannon Bursts
    try {
      if (typeof window.confetti === 'function') {
        // Cannon 1 (Left burst)
        window.confetti({
          particleCount: 80,
          angle: 60,
          spread: 65,
          origin: { x: 0.05, y: 0.75 },
          colors: ['#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#06b6d4'],
          ticks: 280,
          gravity: 1.1,
          scalar: 1.15
        });
        // Cannon 2 (Right burst)
        window.confetti({
          particleCount: 80,
          angle: 120,
          spread: 65,
          origin: { x: 0.95, y: 0.75 },
          colors: ['#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#06b6d4'],
          ticks: 280,
          gravity: 1.1,
          scalar: 1.15
        });
        // Cannon 3 (Center star burst after 250ms)
        setTimeout(() => {
          window.confetti({
            particleCount: 120,
            spread: 110,
            origin: { x: 0.5, y: 0.5 },
            colors: ['#ffd700', '#ff6b6b', '#48dbfb', '#1dd1a1', '#feca57', '#5f27cd'],
            shapes: ['star', 'circle'],
            ticks: 320,
            gravity: 0.95,
            scalar: 1.2
          });
        }, 250);
        // Cannon 4 (Golden shimmer after 600ms)
        setTimeout(() => {
          window.confetti({
            particleCount: 60,
            angle: 90,
            spread: 140,
            origin: { x: 0.5, y: 0.35 },
            colors: ['#ffd700', '#ffa502', '#2ed573', '#1e90ff'],
            ticks: 250,
            gravity: 1.2,
            scalar: 0.9
          });
        }, 600);
      } else {
        runFallbackDOMConfetti();
      }
    } catch (e) {
      console.warn('Confetti error:', e);
      runFallbackDOMConfetti();
    }

    // 2. Celebratory Welcome Card Overlay
    showPartyWelcomeModal(sessionData);
  }

  function runFallbackDOMConfetti() {
    const colors = ['#f43f5e', '#3b82f6', '#10b981', '#f59e0b', '#8b5cf6', '#06b6d4', '#eab308'];
    const count = 50;
    for (let i = 0; i < count; i++) {
      const p = document.createElement('div');
      p.className = 'party-confetti-particle';
      const size = Math.floor(Math.random() * 8 + 6);
      p.style.width = `${size}px`;
      p.style.height = `${Math.floor(size * 1.4)}px`;
      p.style.background = colors[Math.floor(Math.random() * colors.length)];
      p.style.left = `${Math.random() * 100}vw`;
      p.style.top = '-20px';
      p.style.opacity = String(Math.random() * 0.7 + 0.3);
      p.style.animationDuration = `${Math.random() * 2 + 2}s`;
      p.style.animationDelay = `${Math.random() * 0.6}s`;
      document.body.appendChild(p);
      setTimeout(() => p.remove(), 4000);
    }
  }

  function showPartyWelcomeModal(sessionData) {
    const existing = document.getElementById('partyWelcomeModal');
    if (existing) existing.remove();

    const banner = document.createElement('div');
    banner.id = 'partyWelcomeModal';
    banner.className = 'party-welcome-banner';
    const isAdmin = sessionData.role === 'admin';
    banner.innerHTML = `
      <div class="party-welcome-box">
        <div class="party-emoji-blast">🎉</div>
        <div>
          <h3 class="party-title">Welcome to GIS Networks Dashboard, ${escapeHtml(sessionData.username)}!</h3>
          <p class="party-subtitle">
            Signed in as <span class="party-role-tag">${isAdmin ? 'Administrator' : 'Viewer'}</span> &bull; ${isAdmin ? 'Full Management & Write-Back Enabled' : 'Live Analytics & DTR Viewer'}
          </p>
        </div>
        <button type="button" class="party-close-btn" title="Dismiss">&times;</button>
      </div>
    `;

    document.body.appendChild(banner);

    const closeBtn = banner.querySelector('.party-close-btn');
    if (closeBtn) {
      closeBtn.addEventListener('click', () => {
        banner.classList.add('closing');
        setTimeout(() => banner.remove(), 400);
      });
    }

    setTimeout(() => {
      if (document.body.contains(banner)) {
        banner.classList.add('closing');
        setTimeout(() => banner.remove(), 400);
      }
    }, 4500);
  }

  function handleLoginSuccess(sessionData) {
    state.isAuthenticated = true;
    state.currentUser = sessionData;
    state.adminUser = sessionData.username;
    sessionStorage.setItem(CONFIG.storageKeys.adminSession, JSON.stringify(sessionData));

    const gate = document.getElementById('globalAuthGate');
    const app = document.getElementById('dashboardApp');
    if (gate) gate.style.display = 'none';
    if (app) app.style.display = 'block';

    updateHeaderAuthUI();
    updateAdminAuthUI();
    showToast(`Access granted: Welcome ${sessionData.username} (${sessionData.role.toUpperCase()})!`, 'success');
    triggerWelcomePartyBlast(sessionData);
    fetchLiveSheetData(false);
    startAutoSync();
    renderAll();
  }

  function handleGlobalLogout() {
    state.isAuthenticated = false;
    state.currentUser = null;
    sessionStorage.removeItem(CONFIG.storageKeys.adminSession);
    if (state.autoSyncTimer) {
      clearInterval(state.autoSyncTimer);
      state.autoSyncTimer = null;
    }
    state.allRecords = [];

    const gate = document.getElementById('globalAuthGate');
    const app = document.getElementById('dashboardApp');
    if (gate) {
      gate.style.display = 'flex';
      const uInput = document.getElementById('portalUsername');
      const pInput = document.getElementById('portalPassword');
      const errBox = document.getElementById('portalLoginErrorMsg');
      if (uInput) uInput.value = '';
      if (pInput) pInput.value = '';
      if (errBox) errBox.style.display = 'none';
    }
    if (app) app.style.display = 'none';

    updateCredsDisplay();
    updateHeaderAuthUI();
    updateAdminAuthUI();
    renderAll();
    showToast('Logged out of dashboard. Website locked.', 'info');
  }

  function restoreAdminSession() {
    const sess = sessionStorage.getItem(CONFIG.storageKeys.adminSession);
    const gate = document.getElementById('globalAuthGate');
    const app = document.getElementById('dashboardApp');

    if (sess) {
      try {
        const parsed = JSON.parse(sess);
        if (parsed && parsed.username && (parsed.role === 'admin' || parsed.role === 'user')) {
          state.isAuthenticated = true;
          state.currentUser = parsed;
          state.adminUser = parsed.username || 'Admin';
          if (gate) gate.style.display = 'none';
          if (app) app.style.display = 'block';
          updateHeaderAuthUI();
          updateAdminAuthUI();
          return true;
        }
      } catch { /* parse fail */ }
    }

    state.isAuthenticated = false;
    state.currentUser = null;
    if (gate) gate.style.display = 'flex';
    if (app) app.style.display = 'none';
    updateCredsDisplay();
    updateHeaderAuthUI();
    updateAdminAuthUI();
    return false;
  }

  function updateHeaderAuthUI() {
    const badge = document.getElementById('headerUserBadge');
    const icon = document.getElementById('headerUserIcon');
    const label = document.getElementById('headerUserRoleName');
    if (!badge) return;

    if (state.isAuthenticated && state.currentUser) {
      badge.style.display = 'inline-flex';
      const isAdmin = state.currentUser.role === 'admin';
      badge.className = isAdmin ? 'header-user-badge admin-badge' : 'header-user-badge user-badge';
      if (icon) icon.className = isAdmin ? 'fa-solid fa-shield-halved' : 'fa-solid fa-user-check';
      if (label) label.textContent = `${state.currentUser.username} (${isAdmin ? 'Admin' : 'Viewer'})`;
    } else {
      badge.style.display = 'none';
    }
  }

  function updateAdminAuthUI() {
    const loginView = document.getElementById('adminLoginView');
    const loggedInView = document.getElementById('adminLoggedInView');
    if (!loginView || !loggedInView) return;

    const isAdmin = isCurrentUserAdmin();
    if (isAdmin) {
      loginView.style.display = 'none';
      loggedInView.style.display = 'block';
      const nameEl = document.getElementById('adminDisplayName');
      if (nameEl) nameEl.textContent = state.adminUser || state.currentUser.username || 'Admin';
      const scriptInput = document.getElementById('appsScriptUrlInput');
      if (scriptInput) scriptInput.value = state.scriptUrl;
      updateSyncStatusUI();
      updateCredsDisplay();
      updateAuthTabSettingsUI();
      renderAdminTable();
    } else {
      loginView.style.display = 'flex';
      loggedInView.style.display = 'none';
      updateCredsDisplay();
    }
  }

  /* ==========================================================================
     Admin Table & Inline Editing / Modals
     ========================================================================== */

  function renderAdminTable() {
    const all = state.allRecords;
    const uniqueSections = Array.from(new Set(all.map((r) => r.section).filter((c) => c && c !== '-'))).sort();

    const secFilterEl = document.getElementById('adminSectionFilter');
    const currSec = state.adminFilters.section;
    secFilterEl.innerHTML = `<option value="ALL">All Sections (${uniqueSections.length})</option>` +
      uniqueSections.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('');
    secFilterEl.value = uniqueSections.includes(currSec) ? currSec : 'ALL';

    const datalist = document.getElementById('sectionsDatalist');
    if (datalist) {
      datalist.innerHTML = uniqueSections.map((c) => `<option value="${escapeHtml(c)}"></option>`).join('');
    }

    const q = state.adminFilters.search.toLowerCase();
    const wFilter = state.adminFilters.work;
    const stFilter = state.adminFilters.status;
    const secFilter = state.adminFilters.section;

    const filtered = all.filter((r) => {
      if (wFilter !== 'ALL' && (r.work || '').toUpperCase() !== wFilter) return false;
      if (stFilter !== 'ALL' && (r.status || '').toUpperCase() !== stFilter) return false;
      if (secFilter !== 'ALL' && r.section !== secFilter) return false;
      if (!q) return true;
      return `${r.sno} ${r.section} ${r.dtrName} ${r.dtrCode} ${r.work} ${r.status} ${r.reason}`.toLowerCase().includes(q);
    });

    const { key, dir } = state.adminSort;
    const mult = dir === 'asc' ? 1 : -1;
    filtered.sort((a, b) => {
      if (key === 'sno' || key === 'row' || key === 'dashboardCount' || key === 'finalCount') {
        return ((Number(a[key]) || 0) - (Number(b[key]) || 0)) * mult;
      }
      return String(a[key] || '').localeCompare(String(b[key]) || '') * mult;
    });

    const totalFinal = filtered.reduce((s, r) => s + (Number(r.finalCount) || 0), 0);
    const completedCount = filtered.filter((r) => (r.status || '').toUpperCase() === 'COMPLETED').length;
    const progressCount = filtered.filter((r) => (r.status || '').toUpperCase() === 'PROGRESS').length;
    const holdCount = filtered.filter((r) => (r.status || '').toUpperCase() === 'HOLD').length;
    const noFinalCount = filtered.filter((r) => (r.status || '').toUpperCase() === 'REJECTED' || !(Number(r.finalCount) > 0)).length;

    document.getElementById('adminStatTotal').textContent = formatIndianNumber(filtered.length);
    document.getElementById('adminStatFinalized').textContent = formatIndianNumber(totalFinal);
    document.getElementById('adminStatCompleted').textContent = formatIndianNumber(completedCount);
    document.getElementById('adminStatProgress').textContent = formatIndianNumber(progressCount);
    document.getElementById('adminStatHold').textContent = formatIndianNumber(holdCount);
    document.getElementById('adminStatNoFinal').textContent = formatIndianNumber(noFinalCount);
    document.getElementById('adminTableCountInfo').textContent = `Showing ${filtered.length} of ${all.length} Google Sheet records (COLONIES)`;

    const tbody = document.getElementById('adminTableBody');
    tbody.innerHTML = filtered.map((r) => {
      const st = (r.status || 'PROGRESS').toUpperCase();
      const validSt = ['COMPLETED', 'PROGRESS', 'HOLD', 'REJECTED'].includes(st) ? st : 'PROGRESS';
      const wk = (r.work || 'LT NETWORK').toUpperCase();
      const validWk = ['LT NETWORK', 'HT NETWORK', 'MIGRATION'].includes(wk) ? wk : 'LT NETWORK';
      const pendingTag = r._pendingSync ? ' <span title="Pending push to Google Sheet" style="color:#d97706;font-size:10px;">●</span>' : '';
      return `
        <tr data-row="${escapeHtml(r.row)}">
          <td><strong>${escapeHtml(r.sno || r.row)}</strong>${pendingTag}</td>
          <td>${escapeHtml(r.section)}</td>
          <td><strong><a href="javascript:void(0)" class="js-open-edit" data-row="${escapeHtml(r.row)}" style="color:var(--text-dark);text-decoration:underline;text-underline-offset:2px;">${escapeHtml(r.dtrName)} <i class="fa-solid fa-pen" style="font-size:10px;color:#3b82f6;opacity:0.8;margin-left:2px;"></i></a></strong></td>
          <td><code>${escapeHtml(r.dtrCode)}</code></td>
          <td><input type="date" class="inline-date-input js-alloted" value="${escapeHtml(r.allotedDate || '')}" aria-label="Allotted Date" /></td>
          <td><input type="date" class="inline-date-input js-finished" value="${escapeHtml(r.finishedDate || '')}" aria-label="Finished Date" /></td>
          <td class="center">
            <select class="inline-work-select js-work" aria-label="Work">
              <option value="LT NETWORK" ${validWk === 'LT NETWORK' ? 'selected' : ''}>LT NETWORK</option>
              <option value="HT NETWORK" ${validWk === 'HT NETWORK' ? 'selected' : ''}>HT NETWORK</option>
              <option value="MIGRATION" ${validWk === 'MIGRATION' ? 'selected' : ''}>MIGRATION</option>
            </select>
          </td>
          <td class="center">
            <select class="inline-status-select status-${validSt} js-status" aria-label="Status">
              <option value="COMPLETED" ${validSt === 'COMPLETED' ? 'selected' : ''}>COMPLETED</option>
              <option value="PROGRESS" ${validSt === 'PROGRESS' ? 'selected' : ''}>PROGRESS</option>
              <option value="HOLD" ${validSt === 'HOLD' ? 'selected' : ''}>HOLD</option>
              <option value="REJECTED" ${validSt === 'REJECTED' ? 'selected' : ''}>REJECTED</option>
            </select>
          </td>
          <td class="num"><input type="number" class="inline-num-input js-dash" value="${Number(r.dashboardCount) || 0}" min="0" aria-label="Dashboard Poles" /></td>
          <td class="num"><input type="number" class="inline-num-input js-final" value="${Number(r.finalCount) || 0}" min="0" aria-label="Final Poles" /></td>
          <td><input type="text" class="inline-text-input js-reason" value="${escapeHtml(r.reason || '')}" placeholder="Reason / remarks" aria-label="Reason" /></td>
          <td class="center">
            <div class="action-btn-group">
              <button type="button" class="row-save-btn js-save-row" title="Quick Save Row Changes">Save</button>
              <button type="button" class="action-btn-pill edit-btn js-open-edit" data-row="${escapeHtml(r.row)}" title="Edit Full DTR Details">
                <i class="fa-solid fa-pen-to-square"></i> Edit
              </button>
            </div>
          </td>
        </tr>
      `;
    }).join('') || `<tr><td colspan="12" class="center" style="padding:20px;">No matching DTR records found</td></tr>`;
  }

  async function handleAdminRowSave(tr, btn) {
    if (!isCurrentUserAdmin()) {
      showToast('Unauthorized: Only administrators can modify records.', 'error');
      return;
    }

    const rowId = tr.getAttribute('data-row');
    const record = state.allRecords.find((r) => String(r.row) === String(rowId));
    if (!record) return;

    const updatedFields = {
      row: record.row,
      sno: record.sno,
      section: record.section,
      dtrName: record.dtrName,
      dtrCode: record.dtrCode,
      allotedDate: tr.querySelector('.js-alloted').value,
      finishedDate: tr.querySelector('.js-finished').value,
      work: tr.querySelector('.js-work').value.toUpperCase(),
      status: tr.querySelector('.js-status').value.toUpperCase(),
      dashboardCount: parseNumeric(tr.querySelector('.js-dash').value),
      finalCount: parseNumeric(tr.querySelector('.js-final').value),
      reason: tr.querySelector('.js-reason').value.trim()
    };

    btn.disabled = true;
    btn.textContent = 'Saving...';
    Object.assign(record, updatedFields);

    const result = await writeToGoogleSheet('updateRow', { data: updatedFields });
    if (result && result.ok) {
      delete record._pendingSync;
      delete state.pendingEdits[String(record.row)];
      savePendingEdits();
      showToast(`Row #${record.row} (${record.dtrName}) saved to Google Sheet & Dashboard!`, 'success');
    } else if (result && result.needsSetup) {
      record._pendingSync = true;
      state.pendingEdits[String(record.row)] = updatedFields;
      savePendingEdits();
      showToast(`Updated in Dashboard! Connect Apps Script URL in "Excel 2-Way Sync Setup" to push to Google Sheet.`, 'warn');
    } else {
      record._pendingSync = true;
      state.pendingEdits[String(record.row)] = updatedFields;
      savePendingEdits();
      showToast(`Saved locally; Google Sheet write error: ${(result && result.error) || 'Network issue'}`, 'error');
    }

    tr.classList.remove('row-dirty');
    btn.classList.remove('dirty');
    btn.disabled = false;
    btn.textContent = 'Save';

    saveWorkspaceData();
    updateSyncStatusUI();
    renderAll();
  }

  function openEditDtrModal(rowId) {
    if (!state.isAuthenticated) {
      showToast('Please sign in to edit DTR details.', 'warn');
      return;
    }
    if (!isCurrentUserAdmin()) {
      showToast('Editing DTR records is restricted to Administrators.', 'warn');
      return;
    }

    const record = state.allRecords.find((r) => String(r.row) === String(rowId));
    if (!record) {
      showToast('DTR record not found.', 'error');
      return;
    }

    document.getElementById('editRowId').value = record.row;
    document.getElementById('editSno').value = record.sno || '';
    document.getElementById('editSection').value = record.section || '';
    document.getElementById('editDtrName').value = record.dtrName || '';
    document.getElementById('editDtrCode').value = record.dtrCode || '';
    document.getElementById('editAllotedDate').value = record.allotedDate || '';
    document.getElementById('editFinishedDate').value = record.finishedDate || '';
    document.getElementById('editWork').value = ['LT NETWORK', 'HT NETWORK', 'MIGRATION'].includes((record.work || '').toUpperCase()) ? record.work.toUpperCase() : 'LT NETWORK';
    document.getElementById('editStatus').value = ['COMPLETED', 'PROGRESS', 'HOLD', 'REJECTED'].includes((record.status || '').toUpperCase()) ? record.status.toUpperCase() : 'PROGRESS';
    document.getElementById('editDashboardCount').value = record.dashboardCount || 0;
    document.getElementById('editFinalCount').value = record.finalCount || 0;
    document.getElementById('editReason').value = record.reason || '';

    const subTitle = document.getElementById('editDtrSubTitle');
    if (subTitle) subTitle.textContent = `Google Sheet Row #${record.row} • SNO: ${record.sno || '-'} • COLONIES`;

    document.getElementById('editDtrModal').classList.add('open');
  }

  async function handleSaveEditedDtr(e) {
    e.preventDefault();
    if (!isCurrentUserAdmin()) {
      showToast('Unauthorized: Only administrators can modify records.', 'error');
      return;
    }

    const rowId = document.getElementById('editRowId').value;
    const record = state.allRecords.find((r) => String(r.row) === String(rowId));
    if (!record) return;

    const saveBtn = document.getElementById('btnSaveEditedDtr');
    saveBtn.disabled = true;
    saveBtn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Saving...';

    const updatedFields = {
      row: record.row,
      sno: document.getElementById('editSno').value.trim() || record.sno,
      section: document.getElementById('editSection').value.trim(),
      dtrName: document.getElementById('editDtrName').value.trim(),
      dtrCode: document.getElementById('editDtrCode').value.trim(),
      allotedDate: document.getElementById('editAllotedDate').value,
      finishedDate: document.getElementById('editFinishedDate').value,
      work: document.getElementById('editWork').value.toUpperCase(),
      status: document.getElementById('editStatus').value.toUpperCase(),
      dashboardCount: parseNumeric(document.getElementById('editDashboardCount').value),
      finalCount: parseNumeric(document.getElementById('editFinalCount').value),
      reason: document.getElementById('editReason').value.trim()
    };

    Object.assign(record, updatedFields);
    const result = await writeToGoogleSheet('updateRow', { data: updatedFields });

    if (result && result.ok) {
      delete record._pendingSync;
      delete state.pendingEdits[String(record.row)];
      savePendingEdits();
      showToast(`DTR "${record.dtrName}" updated in Google Sheet & Dashboard!`, 'success');
    } else {
      record._pendingSync = true;
      state.pendingEdits[String(record.row)] = updatedFields;
      savePendingEdits();
      showToast(`DTR "${record.dtrName}" updated in Dashboard! Connect Apps Script to push to Google Sheet.`, 'warn');
    }

    saveBtn.disabled = false;
    saveBtn.innerHTML = '<i class="fa-solid fa-cloud-arrow-up"></i> Save DTR Details';
    document.getElementById('editDtrModal').classList.remove('open');

    saveWorkspaceData();
    updateSyncStatusUI();
    renderAll();
  }

  async function handleDeleteDtr(rowId) {
    if (!isCurrentUserAdmin()) return;
    const record = state.allRecords.find((r) => String(r.row) === String(rowId));
    if (!record) return;
    if (!confirm(`Are you sure you want to delete DTR "${record.dtrName}" (Row #${record.row})?`)) return;

    state.allRecords = state.allRecords.filter((r) => String(r.row) !== String(rowId));
    delete state.pendingEdits[String(rowId)];
    savePendingEdits();

    const deleted = loadDeletedRows();
    if (!deleted.includes(String(rowId))) {
      deleted.push(String(rowId));
      saveDeletedRows(deleted);
    }
    saveWorkspaceData();

    await writeToGoogleSheet('deleteRow', { row: record.row });
    document.getElementById('editDtrModal').classList.remove('open');
    showToast(`DTR "${record.dtrName}" removed from Dashboard.`, 'info');
    updateSyncStatusUI();
    renderAll();
  }

  async function handlePushPendingAll() {
    const entries = Object.values(state.pendingEdits);
    if (!entries.length) return;
    if (!isWriteConnected()) {
      switchAdminSubTab('sync');
      showToast('Paste and connect your Google Apps Script URL first to push pending edits.', 'warn');
      return;
    }

    const pushBtn = document.getElementById('btnPushPendingAll');
    pushBtn.disabled = true;

    let okCount = 0;
    const updates = entries.filter((e) => !e._isNew);
    const additions = entries.filter((e) => e._isNew);

    if (updates.length) {
      const res = await writeToGoogleSheet('bulkUpdate', { items: updates });
      if (res && res.ok) okCount += updates.length;
    }
    for (const addItem of additions) {
      const res = await writeToGoogleSheet('addRow', { data: addItem });
      if (res && res.ok) okCount += 1;
    }

    pushBtn.disabled = false;
    if (okCount === entries.length) {
      state.pendingEdits = {};
      savePendingEdits();
      showToast(`Successfully pushed ${okCount} pending changes to Google Sheet!`, 'success');
      await fetchLiveSheetData(true);
    } else {
      showToast(`Pushed ${okCount}/${entries.length} changes. Check your Apps Script deployment.`, 'warn');
    }
  }

  /* ==========================================================================
     Navigation & Exports
     ========================================================================== */

  function switchView(viewName) {
    state.activeView = viewName;
    document.querySelectorAll('.view-tab-btn').forEach((btn) => {
      btn.classList.toggle('active', btn.getAttribute('data-view') === viewName);
    });
    document.querySelectorAll('.view-section').forEach((sec) => {
      sec.classList.toggle('active', sec.id === `view-${viewName}`);
    });
    if (viewName === 'dtrs') renderDtrsDirectory();
    if (viewName === 'section') renderSectionWise();
    if (viewName === 'datamodel') fetchDataModelTab(state.dataModel.activeTab, false);
    if (viewName === 'admin') updateAdminAuthUI();
  }

  function switchAdminSubTab(tabName) {
    state.activeAdminSubTab = tabName;
    document.querySelectorAll('.admin-subtab').forEach((btn) => {
      btn.classList.toggle('active', btn.getAttribute('data-admintab') === tabName);
    });
    const subRecords = document.getElementById('adminSubRecords');
    const subSync = document.getElementById('adminSubSync');
    const subAuth = document.getElementById('adminSubAuth');
    if (subRecords) subRecords.style.display = tabName === 'records' ? 'block' : 'none';
    if (subSync) subSync.style.display = tabName === 'sync' ? 'block' : 'none';
    if (subAuth) subAuth.style.display = tabName === 'auth' ? 'block' : 'none';
    if (tabName === 'auth') updateAuthTabSettingsUI();
  }

  function exportCSV() {
    const rows = getActiveRecords();
    const headers = ['SNO', 'SECTION', 'DTR NAME', 'DTR CODE', 'ALLOTED DATE', 'FINISHED DATE', 'WORK', 'STATUS', 'POLES COUNT (DASHBOARD)', 'POLES COUNT (FINAL)', 'REASON'];
    const lines = [headers.join(',')];
    rows.forEach((r) => {
      const vals = [r.sno, r.section, r.dtrName, r.dtrCode, r.allotedDate, r.finishedDate, r.work, r.status, r.dashboardCount, r.finalCount, r.reason];
      lines.push(vals.map((v) => `"${String(v ?? '').replace(/"/g, '""')}"`).join(','));
    });
    const blob = new Blob([lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `GIS_Networks_${state.activeSource}_${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(url);
    showToast(`Exported ${rows.length} records to CSV`, 'success');
  }

  function exportExcel() {
    if (typeof XLSX === 'undefined') {
      showToast('Excel library is still loading. Try CSV export or retry.', 'warn');
      return;
    }
    const rows = getActiveRecords().map((r) => ({
      SNO: r.sno,
      SECTION: r.section,
      'DTR NAME': r.dtrName,
      'DTR CODE': r.dtrCode,
      'ALLOTED DATE': r.allotedDate,
      'FINISHED DATE': r.finishedDate,
      WORK: r.work,
      STATUS: r.status,
      'POLES COUNT (DASHBOARD)': r.dashboardCount,
      'POLES COUNT (FINAL)': r.finalCount,
      REASON: r.reason
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'COLONIES');
    XLSX.writeFile(wb, `GIS_Networks_${state.activeSource}_${new Date().toISOString().slice(0, 10)}.xlsx`);
    showToast(`Exported ${rows.length} records to Excel (.xlsx)`, 'success');
  }

  /* ==========================================================================
     Event Wiring & Boot
     ========================================================================== */

  function startAutoSync() {
    if (state.autoSyncTimer) clearInterval(state.autoSyncTimer);
    state.autoSyncTimer = setInterval(() => {
      const toggle = document.getElementById('autoSyncToggle');
      if (!toggle || !toggle.checked) return;
      const activeTag = document.activeElement && document.activeElement.tagName;
      if (state.activeView === 'admin' && ['INPUT', 'SELECT', 'TEXTAREA'].includes(activeTag)) return;
      if (document.querySelector('#adminTableBody tr.row-dirty')) return;
      fetchLiveSheetData(true);
    }, CONFIG.autoSyncMs);
  }

  function setupEvents() {
    // Primary Source Tabs
    document.querySelectorAll('.primary-tab').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.activeSource = btn.getAttribute('data-source');
        document.querySelectorAll('.primary-tab').forEach((b) => b.classList.toggle('active', b === btn));
        renderAll();
      });
    });

    // Secondary View Tabs
    document.querySelectorAll('.view-tab-btn').forEach((btn) => {
      btn.addEventListener('click', () => switchView(btn.getAttribute('data-view')));
    });

    document.getElementById('btnQuickGoAdmin').addEventListener('click', () => switchView('admin'));

    // Management Tools
    document.getElementById('btnRefreshData').addEventListener('click', () => fetchLiveSheetData(false));
    document.getElementById('btnResetWorkspace').addEventListener('click', () => {
      if (!confirm('Reset dashboard workspace back to live Google Sheet dataset? All local edits will be reset.')) return;
      localStorage.removeItem(CONFIG.storageKeys.workspaceData);
      localStorage.removeItem(CONFIG.storageKeys.pendingEdits);
      localStorage.removeItem(CONFIG.storageKeys.deletedRows);
      state.pendingEdits = {};
      state.allRecords = [];
      showToast('Resetting workspace and re-fetching live sheet data...', 'info');
      updateSyncStatusUI();
      renderAll();
      fetchLiveSheetData(false);
    });
    document.getElementById('btnExportCsv').addEventListener('click', exportCSV);
    document.getElementById('btnExportXlsx').addEventListener('click', exportExcel);
    document.getElementById('btnPrintPdf').addEventListener('click', () => window.print());

    // Date Wise controls
    document.getElementById('dateWiseSelect').addEventListener('change', (e) => {
      state.dateWiseSelected = e.target.value;
      renderDateWise();
    });
    document.getElementById('btnShowAllDates').addEventListener('click', () => {
      state.dateWiseSelected = 'ALL';
      renderDateWise();
    });

    // Section Wise controls
    document.getElementById('sectionSearchInput').addEventListener('input', (e) => {
      state.sectionSearch = e.target.value.trim();
      renderSectionWise();
    });
    document.getElementById('sectionFilterSelect').addEventListener('change', (e) => {
      state.sectionFilter = e.target.value;
      renderSectionWise();
    });
    document.getElementById('btnCloseDrilldown').addEventListener('click', () => {
      state.selectedDrilldownSection = null;
      document.getElementById('sectionDrilldownPanel').style.display = 'none';
    });

    // Full DTR Directory Controls
    document.getElementById('dtrsDirSearch').addEventListener('input', (e) => {
      state.dtrsDirFilters.search = e.target.value.trim();
      renderDtrsDirectory();
    });
    document.getElementById('dtrsDirSectionFilter').addEventListener('change', (e) => {
      state.dtrsDirFilters.section = e.target.value;
      renderDtrsDirectory();
    });
    document.getElementById('dtrsDirWorkFilter').addEventListener('change', (e) => {
      state.dtrsDirFilters.work = e.target.value;
      renderDtrsDirectory();
    });
    document.getElementById('dtrsDirStatusFilter').addEventListener('change', (e) => {
      state.dtrsDirFilters.status = e.target.value;
      renderDtrsDirectory();
    });
    document.getElementById('btnRefreshDtrsDirectory').addEventListener('click', () => fetchLiveSheetData(false));
    document.getElementById('btnAddNewDtrFromDirectory').addEventListener('click', () => {
      if (!isCurrentUserAdmin()) {
        showToast('Adding records is restricted to Administrators.', 'warn');
        return;
      }
      document.getElementById('newAllotedDate').value = new Date().toISOString().slice(0, 10);
      document.getElementById('addDtrModal').classList.add('open');
    });

    document.querySelectorAll('#dtrsDirectoryTable thead th.sortable').forEach((th) => {
      th.addEventListener('click', () => {
        const key = th.getAttribute('data-sort-dir');
        if (!key) return;
        if (state.dtrsDirSort.key === key) {
          state.dtrsDirSort.dir = state.dtrsDirSort.dir === 'asc' ? 'desc' : 'asc';
        } else {
          state.dtrsDirSort.key = key;
          state.dtrsDirSort.dir = 'asc';
        }
        renderDtrsDirectory();
      });
    });

    // Network Data Model Controls
    Object.entries(DATA_MODEL_TABS).forEach(([tabKey, tabCfg]) => {
      const btn = document.getElementById(tabCfg.buttonId);
      if (!btn) return;
      btn.addEventListener('click', () => {
        state.dataModel.activeTab = tabKey;
        state.dataModel.asset = 'ALL';
        state.dataModel.geom = 'ALL';
        state.dataModel.mo = 'ALL';
        state.dataModel.showAll = false;
        fetchDataModelTab(tabKey, false);
      });
    });
    document.getElementById('btnDmExportCsv').addEventListener('click', exportDataModelCSV);
    document.getElementById('btnDmExportXlsx').addEventListener('click', exportDataModelExcel);
    document.getElementById('btnDmShowAll').addEventListener('click', () => {
      state.dataModel.showAll = !state.dataModel.showAll;
      renderDataModel();
    });
    document.getElementById('btnRefreshDataModel').addEventListener('click', () => {
      fetchDataModelTab(state.dataModel.activeTab, true);
    });
    document.getElementById('dmSearchInput').addEventListener('input', (e) => {
      state.dataModel.search = e.target.value.trim();
      state.dataModel.showAll = false;
      renderDataModel();
    });
    document.getElementById('dmAssetFilter').addEventListener('change', (e) => {
      state.dataModel.asset = e.target.value;
      state.dataModel.showAll = false;
      renderDataModel();
    });
    document.getElementById('dmGeomFilter').addEventListener('change', (e) => {
      state.dataModel.geom = e.target.value;
      state.dataModel.showAll = false;
      renderDataModel();
    });
    document.getElementById('dmMoFilter').addEventListener('change', (e) => {
      state.dataModel.mo = e.target.value;
      state.dataModel.showAll = false;
      renderDataModel();
    });

    // Portal Login Form
    document.getElementById('portalLoginForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const u = document.getElementById('portalUsername').value;
      const p = document.getElementById('portalPassword').value;
      const errBox = document.getElementById('portalLoginErrorMsg');
      const submitBtn = document.getElementById('portalSubmitBtn');

      submitBtn.disabled = true;
      submitBtn.innerHTML = '<span>Verifying &amp; Loading...</span> <i class="fa-solid fa-spinner fa-spin"></i>';

      const auth = await authenticateCredentials(u, p);
      submitBtn.disabled = false;
      submitBtn.innerHTML = '<span>Sign In to Dashboard</span> <i class="fa-solid fa-arrow-right"></i>';

      if (auth) {
        if (errBox) errBox.style.display = 'none';
        handleLoginSuccess(auth);
      } else if (errBox) {
        errBox.textContent = 'Invalid username or password. Please check your credentials and try again.';
        errBox.style.display = 'block';
      }
    });

    document.getElementById('portalTogglePwd').addEventListener('click', () => {
      const pwdInput = document.getElementById('portalPassword');
      const icon = document.getElementById('portalTogglePwdIcon');
      if (pwdInput.type === 'password') {
        pwdInput.type = 'text';
        if (icon) icon.className = 'fa-solid fa-eye-slash';
      } else {
        pwdInput.type = 'password';
        if (icon) icon.className = 'fa-solid fa-eye';
      }
    });

    const tabAdmin = document.getElementById('tabRoleAdmin');
    const tabUser = document.getElementById('tabRoleUser');
    const roleBadge = document.getElementById('portalRoleBadge');
    const roleBadgeText = document.getElementById('portalRoleBadgeText');

    tabAdmin.addEventListener('click', () => {
      tabAdmin.classList.add('active');
      tabUser.classList.remove('active');
      roleBadge.className = 'portal-badge-pill';
      roleBadgeText.textContent = 'ADMINISTRATOR ACCESS • FULL MANAGEMENT & EXCEL SYNC';
      document.getElementById('portalUsername').value = '';
      document.getElementById('portalPassword').value = '';
    });

    tabUser.addEventListener('click', () => {
      tabUser.classList.add('active');
      tabAdmin.classList.remove('active');
      roleBadge.className = 'portal-badge-pill user-mode';
      roleBadgeText.textContent = 'USER ACCESS • ANALYTICS & DTR VIEWER';
      document.getElementById('portalUsername').value = '';
      document.getElementById('portalPassword').value = '';
    });

    document.getElementById('headerLogoutBtn').addEventListener('click', handleGlobalLogout);

    // Admin Login Form
    document.getElementById('adminLoginForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const user = document.getElementById('loginUsername').value.trim();
      const pass = document.getElementById('loginPassword').value;
      const errBox = document.getElementById('loginErrorMsg');
      const auth = await authenticateCredentials(user, pass);

      if (auth && auth.role === 'admin') {
        errBox.style.display = 'none';
        handleLoginSuccess(auth);
        document.getElementById('loginPassword').value = '';
      } else {
        errBox.textContent = 'Invalid Admin credentials. Please check your credentials and try again.';
        errBox.style.display = 'block';
      }
    });

    document.getElementById('btnAdminLogout').addEventListener('click', handleGlobalLogout);
    document.getElementById('btnAdminRefresh').addEventListener('click', () => fetchLiveSheetData(false));
    document.getElementById('btnAdminSyncTab').addEventListener('click', () => switchAdminSubTab('sync'));
    document.getElementById('btnGoSyncSetup').addEventListener('click', () => switchAdminSubTab('sync'));
    document.getElementById('btnPushPendingAll').addEventListener('click', handlePushPendingAll);

    document.querySelectorAll('.admin-subtab').forEach((btn) => {
      btn.addEventListener('click', () => switchAdminSubTab(btn.getAttribute('data-admintab')));
    });

    document.getElementById('adminSearchInput').addEventListener('input', (e) => {
      state.adminFilters.search = e.target.value.trim();
      renderAdminTable();
    });
    document.getElementById('adminWorkFilter').addEventListener('change', (e) => {
      state.adminFilters.work = e.target.value;
      renderAdminTable();
    });
    document.getElementById('adminStatusFilter').addEventListener('change', (e) => {
      state.adminFilters.status = e.target.value;
      renderAdminTable();
    });
    document.getElementById('adminSectionFilter').addEventListener('change', (e) => {
      state.adminFilters.section = e.target.value;
      renderAdminTable();
    });

    document.querySelectorAll('#adminDtrsTable thead th.sortable').forEach((th) => {
      th.addEventListener('click', () => {
        const key = th.getAttribute('data-sort');
        if (state.adminSort.key === key) {
          state.adminSort.dir = state.adminSort.dir === 'asc' ? 'desc' : 'asc';
        } else {
          state.adminSort.key = key;
          state.adminSort.dir = 'asc';
        }
        renderAdminTable();
      });
    });

    const adminTbody = document.getElementById('adminTableBody');
    adminTbody.addEventListener('change', (e) => {
      const tr = e.target.closest('tr');
      if (!tr) return;
      if (e.target.classList.contains('js-status')) {
        e.target.className = `inline-status-select status-${e.target.value} js-status`;
      }
      tr.classList.add('row-dirty');
      const saveBtn = tr.querySelector('.js-save-row');
      if (saveBtn) saveBtn.classList.add('dirty');
    });

    adminTbody.addEventListener('input', (e) => {
      const tr = e.target.closest('tr');
      if (!tr) return;
      tr.classList.add('row-dirty');
      const saveBtn = tr.querySelector('.js-save-row');
      if (saveBtn) saveBtn.classList.add('dirty');
    });

    adminTbody.addEventListener('click', (e) => {
      const btn = e.target.closest('.js-save-row');
      if (!btn) return;
      handleAdminRowSave(btn.closest('tr'), btn);
    });

    // Apps Script Sync Setup
    document.getElementById('btnTestSaveScriptUrl').addEventListener('click', async () => {
      const url = document.getElementById('appsScriptUrlInput').value.trim();
      if (!url || !url.startsWith('https://script.google.com/')) {
        showToast('Please enter a valid Google Apps Script Web App URL (https://script.google.com/macros/s/.../exec)', 'error');
        return;
      }
      state.scriptUrl = url;
      localStorage.setItem(CONFIG.storageKeys.scriptUrl, url);
      showToast('Testing connection to Google Apps Script...', 'info');
      const res = await writeToGoogleSheet('ping', {});
      if (res && res.ok) {
        showToast('Connected! Two-way sync with Google Sheet is now LIVE!', 'success');
        updateSyncStatusUI();
        await fetchLiveSheetData(true);
      } else {
        showToast(`Could not verify Apps Script URL: ${(res && res.error) || 'Ensure deployment access is set to Anyone.'}`, 'error');
        updateSyncStatusUI();
      }
    });

    document.getElementById('btnClearScriptUrl').addEventListener('click', () => {
      state.scriptUrl = '';
      localStorage.removeItem(CONFIG.storageKeys.scriptUrl);
      document.getElementById('appsScriptUrlInput').value = '';
      updateSyncStatusUI();
      showToast('Disconnected local Apps Script URL', 'info');
    });

    document.getElementById('btnCopyAppsScript').addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(APPS_SCRIPT_SNIPPET);
        showToast('Copied Code.gs script to clipboard!', 'success');
      } catch {
        showToast('Select and copy the script from the code box below.', 'info');
      }
    });

    // Modals
    document.querySelectorAll('[data-close-modal]').forEach((btn) => {
      btn.addEventListener('click', () => {
        document.getElementById(btn.getAttribute('data-close-modal')).classList.remove('open');
      });
    });

    document.getElementById('btnOpenAddDtr').addEventListener('click', () => {
      if (!isCurrentUserAdmin()) {
        showToast('Unauthorized: Only administrators can add records.', 'error');
        return;
      }
      document.getElementById('newAllotedDate').value = new Date().toISOString().slice(0, 10);
      document.getElementById('addDtrModal').classList.add('open');
    });

    document.getElementById('addDtrForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const submitBtn = document.getElementById('btnSubmitNewDtr');
      submitBtn.disabled = true;
      submitBtn.textContent = 'Saving...';

      const maxRow = state.allRecords.reduce((m, r) => Math.max(m, Number(r.row) || 0), 1);
      const maxSno = state.allRecords.reduce((m, r) => Math.max(m, parseInt(r.sno, 10) || 0), 0);

      const newRec = {
        row: maxRow + 1,
        sno: String(maxSno + 1),
        section: document.getElementById('newSection').value.trim(),
        dtrCode: document.getElementById('newDtrCode').value.trim(),
        dtrName: document.getElementById('newDtrName').value.trim(),
        allotedDate: document.getElementById('newAllotedDate').value,
        finishedDate: document.getElementById('newFinishedDate').value,
        work: document.getElementById('newWork').value.toUpperCase(),
        status: document.getElementById('newStatus').value.toUpperCase(),
        dashboardCount: parseNumeric(document.getElementById('newDashboardCount').value),
        finalCount: parseNumeric(document.getElementById('newFinalCount').value),
        reason: document.getElementById('newReason').value.trim()
      };

      const res = await writeToGoogleSheet('addRow', { data: newRec });
      if (res && res.ok) {
        if (res.row) newRec.row = res.row;
        if (res.sno) newRec.sno = String(res.sno);
        state.allRecords.push(newRec);
        showToast(`DTR "${newRec.dtrName}" added to Google Sheet (Row #${newRec.row}) & Dashboard!`, 'success');
      } else {
        newRec._pendingSync = true;
        newRec._isNew = true;
        state.allRecords.push(newRec);
        state.pendingEdits[String(newRec.row)] = newRec;
        savePendingEdits();
        showToast(`Added "${newRec.dtrName}" to Dashboard! Connect Apps Script URL to push to Google Sheet.`, 'warn');
      }

      submitBtn.disabled = false;
      submitBtn.textContent = 'Save to Excel & Dashboard';
      document.getElementById('addDtrForm').reset();
      document.getElementById('addDtrModal').classList.remove('open');
      saveWorkspaceData();
      updateSyncStatusUI();
      renderAll();
    });

    // Credentials Modal & Inline Form
    document.getElementById('btnOpenChangePwd').addEventListener('click', () => {
      if (!isCurrentUserAdmin()) return;
      const creds = getStoredAdminCreds();
      document.getElementById('newAdminUsername').value = (creds && creds.username) || (state.currentUser && state.currentUser.username) || '';
      document.getElementById('curPwd').value = '';
      document.getElementById('newPwd').value = '';
      document.getElementById('confirmPwd').value = '';
      updateCredsDisplay();
      document.getElementById('changePwdModal').classList.add('open');
    });

    document.getElementById('changePwdForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const cur = document.getElementById('curPwd').value;
      const nu = document.getElementById('newAdminUsername').value.trim();
      const np = document.getElementById('newPwd').value;
      const cp = document.getElementById('confirmPwd').value;
      const verified = await verifyCurrentAdminPassword(cur);
      if (!verified) { showToast('Current password is incorrect.', 'error'); return; }
      if (np && np !== cp) { showToast('New passwords do not match.', 'error'); return; }
      if (saveAdminCredentials(nu, np, cur)) {
        document.getElementById('changePwdForm').reset();
        document.getElementById('changePwdModal').classList.remove('open');
        showToast(`Admin account updated for this browser: Username is now '${nu}'!`, 'success');
      }
    });

    document.getElementById('inlineAdminCredsForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const cur = document.getElementById('inlineCurPwd').value;
      const nu = document.getElementById('inlineNewUsername').value.trim();
      const np = document.getElementById('inlineNewPwd').value;
      const cp = document.getElementById('inlineConfirmPwd').value;
      const verified = await verifyCurrentAdminPassword(cur);
      if (!verified) { showToast('Current password verification failed.', 'error'); return; }
      if (np && np !== cp) { showToast('New passwords do not match.', 'error'); return; }
      if (saveAdminCredentials(nu, np, cur)) {
        document.getElementById('inlineCurPwd').value = '';
        document.getElementById('inlineNewPwd').value = '';
        document.getElementById('inlineConfirmPwd').value = '';
        showToast(`Admin account updated for this browser (Username: '${nu}')!`, 'success');
      }
    });

    document.getElementById('btnResetDefaultCreds').addEventListener('click', () => {
      if (confirm('Clear local browser credential override and revert to Netlify environment credentials?')) {
        localStorage.removeItem(CONFIG.storageKeys.adminCreds);
        updateCredsDisplay();
        showToast('Reverted to server environment credentials.', 'info');
      }
    });

    // Theme listeners
    document.getElementById('headerThemeToggleBtn').addEventListener('click', toggleTheme);
    document.getElementById('portalThemeToggleBtn').addEventListener('click', toggleTheme);
    document.getElementById('btnApplyThemeToggle').addEventListener('click', toggleTheme);
    document.getElementById('themeChoiceLight').addEventListener('click', () => {
      applyTheme('light', true);
      showToast('Switched to Light Theme (Corporate Day)', 'info');
    });
    document.getElementById('themeChoiceDark').addEventListener('click', () => {
      applyTheme('dark', true);
      showToast('Switched to Dark Theme (Executive GIS Night)', 'info');
    });

    // Global Edit Modal delegation
    document.addEventListener('click', (e) => {
      const editBtn = e.target.closest('.js-open-edit');
      if (editBtn) {
        e.preventDefault();
        if (!isCurrentUserAdmin()) {
          showToast('Unauthorized: Only administrators can modify records.', 'error');
          return;
        }
        const rowId = editBtn.getAttribute('data-row');
        if (rowId) openEditDtrModal(rowId);
      }
    });

    document.getElementById('editDtrForm').addEventListener('submit', handleSaveEditedDtr);
    document.getElementById('btnDeleteDtr').addEventListener('click', () => {
      const rowId = document.getElementById('editRowId').value;
      if (rowId) handleDeleteDtr(rowId);
    });
  }

  function init() {
    document.getElementById('appsScriptPreview').textContent = APPS_SCRIPT_SNIPPET;
    const hasSession = restoreAdminSession();
    setupEvents();
    updateCredsDisplay();
    applyTheme(state.theme, false);

    if (hasSession && state.isAuthenticated) {
      const saved = loadWorkspaceData();
      if (saved && Array.isArray(saved) && saved.length > 0) {
        state.allRecords = mergePendingEdits(saved);
        state.lastSyncedAt = new Date();
      }
      updateSyncStatusUI();
      renderAll();
      fetchLiveSheetData(true);
      startAutoSync();
    } else {
      state.allRecords = [];
      updateSyncStatusUI();
      renderAll();
    }
  }

  document.addEventListener('DOMContentLoaded', init);
})();
