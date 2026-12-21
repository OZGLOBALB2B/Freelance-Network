/**
 * OZ Freelancer Directory — Google Sheets backend
 * Paste into the sheet's Extensions > Apps Script, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone). Copy the Web app URL into API_URL in index.html.
 */
const SHEET = 'Freelancers';
const COLS = ['id', 'name', 'specs', 'site', 'linkedin', 'email', 'phone', 'city', 'notes', 'created', 'updated'];

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(COLS);
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
  }
  return sh;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function header_(sh) {
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
}

function rows_(sh) {
  const v = sh.getDataRange().getValues();
  const h = v.shift().map(String);
  return v.map((r, i) => {
    const o = { _row: i + 2 };
    h.forEach((k, j) => (o[k] = r[j]));
    return o;
  });
}

function toItem_(o) {
  const s = k => (o[k] == null ? '' : String(o[k]));
  return {
    id: s('id'), name: s('name'),
    specs: s('specs').split(',').map(x => x.trim()).filter(Boolean),
    site: s('site'), linkedin: s('linkedin'), email: s('email'), phone: s('phone'),
    city: s('city'), notes: s('notes'),
    created: Number(o.created) || 0, updated: Number(o.updated) || 0
  };
}

// Text only: a value starting with = + - @ is stored as text, never as a formula.
function clean_(v) {
  v = String(v == null ? '' : v).slice(0, 5000);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function toRow_(it, h) {
  return h.map(k => {
    if (k === 'specs') return clean_((it.specs || []).join(', '));
    if (k === 'created' || k === 'updated') return Number(it[k]) || Date.now();
    return COLS.indexOf(k) >= 0 ? clean_(it[k]) : '';
  });
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function doGet() {
  try {
    const items = withLock_(() => {
      const sh = sheet_();
      const h = header_(sh);
      const idCol = h.indexOf('id') + 1;
      const rows = rows_(sh);
      // Rows typed straight into the sheet get an id so the site can edit them.
      rows.forEach(r => {
        if (!r.id && String(r.name || '').trim()) {
          r.id = Utilities.getUuid();
          sh.getRange(r._row, idCol).setValue(r.id);
        }
      });
      return rows.filter(r => r.id && String(r.name || '').trim()).map(toItem_);
    });
    return out_({ ok: true, items });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    return withLock_(() => {
      const sh = sheet_();
      const h = header_(sh);
      if (b.action === 'add') {
        const now = Date.now();
        const it = Object.assign(toItem_({}), b.item || {}, { id: Utilities.getUuid(), created: now, updated: now });
        sh.appendRow(toRow_(it, h));
        return out_({ ok: true, item: toItem_(it) });
      }
      const row = rows_(sh).find(r => String(r.id) === String(b.id));
      if (!row) return out_({ ok: false, error: 'not found' });
      if (b.action === 'update') {
        const cur = toItem_(row);
        const it = Object.assign(cur, b.item || {}, { id: cur.id, created: cur.created, updated: Date.now() });
        sh.getRange(row._row, 1, 1, h.length).setValues([toRow_(it, h)]);
        return out_({ ok: true, item: toItem_(it) });
      }
      if (b.action === 'delete') {
        sh.deleteRow(row._row);
        return out_({ ok: true });
      }
      return out_({ ok: false, error: 'unknown action' });
    });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}
