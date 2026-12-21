/**
 * OZ Freelancer Directory — Google Sheets backend
 * Paste into the sheet's Extensions > Apps Script, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone). Copy the Web app URL into API_URL in index.html.
 */
// Change this whenever the code changes; it shows at the top of the Web app URL's answer.
const VERSION = '4 · import diagnostics';
const SHEET = 'Freelancers';
const COLS = ['id', 'name', 'type', 'fav', 'specs', 'site', 'linkedin', 'email', 'phone', 'city', 'notes', 'created', 'updated'];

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

// Returns the header row, adding any column the site needs that the sheet is missing (e.g. after an update).
function header_(sh) {
  let h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const missing = COLS.filter(c => h.indexOf(c) < 0);
  if (missing.length) {
    sh.getRange(1, h.length + 1, 1, missing.length).setValues([missing]);
    h = h.concat(missing);
  }
  return h;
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
    type: /משרד|סטודיו|studio/i.test(s('type')) ? 'studio' : 'solo',
    fav: o.fav === true || /^(★|true|1|כן|yes|v|x)$/i.test(s('fav').trim()),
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
    if (k === 'type') return it.type === 'studio' ? 'משרד' : 'עצמאי';
    if (k === 'fav') return it.fav ? '★' : '';
    if (k === 'created' || k === 'updated') return Number(it[k]) || Date.now();
    return COLS.indexOf(k) >= 0 ? clean_(it[k]) : '';
  });
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- import details from a freelancer's website ---------- */
const UA = { 'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36' };
const SUBPAGE = /(about|contact|info|team|אודות|צור|קשר|עלי|על-?י|bio)/i;

let lastErr_ = '';
function fetchHtml_(url) {
  try {
    const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true, headers: UA, validateHttpsCertificates: false });
    const code = r.getResponseCode();
    if (code >= 400) { lastErr_ = 'http ' + code; return ''; }
    return r.getContentText().slice(0, 1500000);
  } catch (e) {
    const m = String(e && e.message || e);
    lastErr_ = /permission|authoriz|הרשא|external_request/i.test(m) ? 'permission' : 'network: ' + m.slice(0, 160);
    return '';
  }
}

// Fallback for sites built in JavaScript (Wix, Framer...) or that refuse plain requests:
// a public reader service that renders the page and returns its text with links.
function fetchReader_(url) {
  const t = fetchHtml_('https://r.jina.ai/' + url);
  return t ? decode_(t) : '';
}

function decode_(h) {
  return h.replace(/&#64;|&#x40;|&commat;/gi, '@').replace(/&#46;|&period;/gi, '.').replace(/&amp;/g, '&').replace(/&quot;/g, '"');
}

function absolute_(href, base) {
  if (/^https?:\/\//i.test(href)) return href;
  if (href.indexOf('//') === 0) return 'https:' + href;
  const m = base.match(/^(https?:\/\/[^\/]+)/i);
  if (!m) return '';
  return href.charAt(0) === '/' ? m[1] + href : m[1] + '/' + href;
}

function scrape_(url) {
  url = String(url || '').trim();
  if (!url) return { ok: false, error: 'no url' };
  if (!/^https?:\/\//i.test(url)) url = 'https://' + url;
  lastErr_ = '';
  const tried = [];
  const home = fetchHtml_(url);
  tried.push(url + (home ? ' ✓' : ' ✗ ' + lastErr_));
  if (lastErr_ === 'permission') return { ok: false, error: 'permission', tried };
  const host = (url.match(/^https?:\/\/([^\/]+)/i) || [])[1] || '';
  const pages = home ? [decode_(home)] : [];
  // follow up to 3 about / contact links on the same site
  const seen = {};
  const re = /<a\b[^>]*href=["']([^"'#]+)["'][^>]*>([\s\S]*?)<\/a>/gi;
  let m;
  while (home && (m = re.exec(home)) && Object.keys(seen).length < 3) {
    const href = m[1], text = m[2].replace(/<[^>]+>/g, ' ');
    if (!SUBPAGE.test(href) && !SUBPAGE.test(text)) continue;
    const abs = absolute_(decodeURI_(href), url);
    if (!abs || abs.indexOf(host) < 0 || seen[abs] || /\.(pdf|jpe?g|png|zip)$/i.test(abs)) continue;
    seen[abs] = 1;
    const h = fetchHtml_(abs);
    tried.push(abs + (h ? ' ✓' : ' ✗ ' + lastErr_));
    if (h) pages.push(decode_(h));
  }
  let found = extract_(pages.join('\n'), home);
  let via = 'site';
  // nothing useful? try the reader (renders JavaScript sites)
  if (!found.email && !found.phone && !found.linkedin) {
    const txt = fetchReader_(url);
    tried.push('reader ' + (txt ? '✓' : '✗ ' + lastErr_));
    if (txt) {
      const r = extract_(pages.join('\n') + '\n' + txt, home);
      const rt = ((txt.match(/^Title:\s*(.+)$/m) || [])[1] || '').split(/\s[|\-–—·:]\s|\s\|/)[0].trim().slice(0, 80);
      if (rt && !/^(loading|home|homepage)/i.test(rt)) r.name = rt;
      found = r; via = 'reader';
    }
  }
  if (!pages.length && via !== 'reader') return { ok: false, error: lastErr_ || 'unreachable', tried };
  return { ok: true, found, via, tried };
}

function extract_(all, home) {
  home = home || '';
  const bad = /(\.(png|jpe?g|gif|webp|svg)$)|example\.|sentry|wixpress|domain\.com|email\.com|@2x|u003e/i;
  let emails = [];
  (all.match(/mailto:([^"'?\s>)]+)/gi) || []).forEach(x => emails.push(x.slice(7)));
  (all.replace(/<[^>]+>/g, ' ').match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi) || []).forEach(x => emails.push(x));
  emails = emails.map(x => { try { return decodeURIComponent(x).toLowerCase(); } catch (e) { return x.toLowerCase(); } }).filter(x => !bad.test(x));

  let phones = [];
  (all.match(/tel:([+\d\s().-]{7,20})/gi) || []).forEach(x => phones.push(x.slice(4)));
  (all.replace(/<[^>]+>/g, ' ').match(/(?:\+972[\s-]?|0)(?:5\d|[2-9])[\s-]?\d{3}[\s-]?\d{4}/g) || []).forEach(x => phones.push(x));
  phones = phones.map(x => x.trim()).filter(x => x.replace(/\D/g, '').length >= 9);

  const li = (all.match(/https?:\/\/(?:[a-z]{2,3}\.)?linkedin\.com\/(?:in|company)\/[^"'\s<>?#)]+/i) || [])[0] || '';

  const meta = (prop) => {
    const r1 = new RegExp('<meta[^>]+(?:property|name)=["\']' + prop + '["\'][^>]*content=["\']([^"\']+)', 'i');
    const r2 = new RegExp('<meta[^>]+content=["\']([^"\']+)["\'][^>]*(?:property|name)=["\']' + prop, 'i');
    return ((home.match(r1) || home.match(r2) || [])[1] || '').trim();
  };
  let name = meta('og:site_name') || meta('og:title') || ((home.match(/<title[^>]*>([^<]+)/i) || [])[1] || '');
  name = decode_(name).split(/\s[|\-–—·:]\s|\s\|/)[0].trim().slice(0, 80);
  if (/^(home|homepage|דף הבית|portfolio|welcome|loading\.*|untitled)$/i.test(name)) name = '';
  return { name, email: emails[0] || '', phone: phones[0] || '', linkedin: li.replace(/\/$/, '') };
}

function decodeURI_(h) { try { return decodeURI(h); } catch (e) { return h; } }

// Run this once from the Apps Script editor to grant the "connect to external sites" permission.
function authorize() { Logger.log(JSON.stringify(scrape_('https://example.com'))); }

function doGet(e) {
  // Test the import in a browser: <Web app URL>?scrape=example.com
  if (e && e.parameter && e.parameter.scrape) return out_(Object.assign({ version: VERSION }, scrape_(e.parameter.scrape)));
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
    return out_({ ok: true, version: VERSION, items });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.action === 'scrape') return out_(scrape_(b.url));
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
