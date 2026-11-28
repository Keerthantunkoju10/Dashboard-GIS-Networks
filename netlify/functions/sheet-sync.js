const DEFAULT_SHEET_ID = '1CEYubHBBqS25U4JVbhwZG6GzZxW37QDjcNetnr8WZ88';
const DEFAULT_SHEET_GID = '0';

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

  return s;
}

function parseNumeric(val) {
  if (val === null || val === undefined) return 0;
  const s = String(val).trim();
  if (!s || s === '-' || s === 'None' || s === 'N/A') return 0;
  const cleaned = s.replace(/,/g, '');
  const n = Number(cleaned);
  if (!Number.isNaN(n)) return Math.round(n);
  const m = cleaned.match(/\d+/);
  return m ? parseInt(m[0], 10) : 0;
}

exports.handler = async (event) => {
  const headers = {
    'Content-Type': 'application/json',
    'Cache-Control': 'no-store'
  };

  if (event.httpMethod === 'OPTIONS') {
    return { statusCode: 204, headers, body: '' };
  }

  const envScriptUrl = (process.env.GOOGLE_APPS_SCRIPT_URL || '').trim();
  const sheetId = (process.env.GOOGLE_SHEET_ID || DEFAULT_SHEET_ID).trim();

  if (event.httpMethod === 'GET') {
    const qsScriptUrl = (event.queryStringParameters && event.queryStringParameters.scriptUrl) || '';
    const scriptUrl = envScriptUrl || (qsScriptUrl.startsWith('https://script.google.com/') ? qsScriptUrl : '');

    if (scriptUrl) {
      try {
        const res = await fetch(`${scriptUrl}${scriptUrl.includes('?') ? '&' : '?'}action=read`, { redirect: 'follow' });
        if (res.ok) {
          const data = await res.json();
          const list = data && (data.records || data.colonies);
          if (data && data.ok && Array.isArray(list)) {
            return {
              statusCode: 200,
              headers,
              body: JSON.stringify({
                ok: true,
                source: 'apps-script',
                envConfigured: Boolean(envScriptUrl),
                records: list
              })
            };
          }
        }
      } catch {
        // Fallback to GViz CSV below
      }
    }

    try {
      const csvUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq?tqx=out:csv&gid=${DEFAULT_SHEET_GID}&_=${Date.now()}`;
      const res = await fetch(csvUrl);
      if (!res.ok) throw new Error(`GViz HTTP ${res.status}`);
      const text = await res.text();
      const parsed = parseCSV(text);
      const records = [];

      for (let i = 1; i < parsed.length; i++) {
        const cols = parsed[i];
        const hasData = cols.slice(1, 11).some((v) => v !== undefined && String(v).trim() !== '');
        if (!hasData) continue;
        records.push({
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

      return {
        statusCode: 200,
        headers,
        body: JSON.stringify({
          ok: true,
          source: 'gviz-csv',
          envConfigured: Boolean(envScriptUrl),
          records
        })
      };
    } catch (err) {
      return {
        statusCode: 502,
        headers,
        body: JSON.stringify({ ok: false, error: err.message, envConfigured: Boolean(envScriptUrl) })
      };
    }
  }

  if (event.httpMethod === 'POST') {
    let body = {};
    try {
      body = JSON.parse(event.body || '{}');
    } catch {
      return { statusCode: 400, headers, body: JSON.stringify({ ok: false, error: 'Invalid JSON payload' }) };
    }

    const clientUrl = String(body.scriptUrl || '').trim();
    const scriptUrl = envScriptUrl || (clientUrl.startsWith('https://script.google.com/') ? clientUrl : '');

    if (!scriptUrl) {
      return {
        statusCode: 200,
        headers,
        body: JSON.stringify({
          ok: false,
          needsSetup: true,
          message: 'GOOGLE_APPS_SCRIPT_URL is not configured in Netlify Environment Variables.'
        })
      };
    }

    try {
      const res = await fetch(scriptUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({
          action: body.action,
          data: body.data,
          items: body.items,
          row: body.row
        }),
        redirect: 'follow'
      });
      const text = await res.text();
      return { statusCode: 200, headers, body: text };
    } catch (err) {
      return { statusCode: 502, headers, body: JSON.stringify({ ok: false, error: err.message }) };
    }
  }

  return { statusCode: 405, headers, body: JSON.stringify({ ok: false, error: 'Method not allowed' }) };
};
