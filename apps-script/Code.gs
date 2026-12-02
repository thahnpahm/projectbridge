// ProjectBridge backend: Google Apps Script web app, data lives in this Google Sheet.
// Each table is one tab (users, projects, apps, tx, notes); one row per record.
// Deploy: Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone.
const TABLES = ['users', 'projects', 'apps', 'tx', 'notes'];

function doGet() {
  const cur = load();
  return out({ version: cur.version, db: hidePw(cur.db) });
}

function doPost(e) {
  const req = JSON.parse(e.postData.contents);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cur = load();
    if (req.action === 'login') {
      const email = String(req.email || '').toLowerCase();
      const u = cur.db.users.find(x => String(x.email).toLowerCase() === email);
      return out(u && u.pw === req.pw ? { ok: true, id: u.id } : { ok: false });
    }
    if (req.action === 'save') {
      // Optimistic concurrency: the client must have the latest version, otherwise it gets fresh data and retries.
      if (req.version !== cur.version) return out({ conflict: true, version: cur.version, db: hidePw(cur.db) });
      const pw = {};
      cur.db.users.forEach(u => { pw[u.id] = u.pw; });
      req.db.users.forEach(u => { if (pw[u.id]) u.pw = pw[u.id]; }); // clients never see or change stored hashes
      store(req.db);
      const version = cur.version + 1;
      PropertiesService.getScriptProperties().setProperty('version', String(version));
      return out({ ok: true, version: version });
    }
    return out({ error: 'unknown action' });
  } finally {
    lock.releaseLock();
  }
}

function load() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), db = {};
  TABLES.forEach(name => {
    const sh = ss.getSheetByName(name);
    db[name] = [];
    if (!sh || sh.getLastRow() < 2) return;
    const rows = sh.getDataRange().getValues(), head = rows.shift();
    db[name] = rows.map(r => {
      const o = {};
      head.forEach((h, i) => { if (h !== '' && r[i] !== '') o[h] = parse(r[i]); });
      return o;
    });
  });
  return { version: Number(PropertiesService.getScriptProperties().getProperty('version') || 0), db: db };
}

function store(db) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  TABLES.forEach(name => {
    const rows = db[name] || [];
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.clearContents();
    const head = [];
    rows.forEach(o => Object.keys(o).forEach(k => { if (head.indexOf(k) < 0) head.push(k); }));
    if (!head.length) return;
    sh.getRange(1, 1, rows.length + 1, head.length).setValues([head].concat(rows.map(o => head.map(h => cell(o[h])))));
    sh.setFrozenRows(1);
  });
}

// Numbers and booleans stay native; text and objects are forced to plain text with a leading apostrophe
// (no date auto-conversion, no formula injection). Objects are stored as JSON.
function cell(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number' || typeof v === 'boolean') return v;
  return "'" + (typeof v === 'object' ? JSON.stringify(v) : String(v));
}

function parse(v) {
  if (typeof v !== 'string' || !/^[\[{]/.test(v)) return v;
  try { return JSON.parse(v); } catch (e) { return v; } // ponytail: typed text that is itself valid JSON comes back as JSON
}

function hidePw(db) {
  db.users.forEach(u => { delete u.pw; });
  return db;
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
