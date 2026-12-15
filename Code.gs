/**
 * ATLAS — All Tasks, Links, Accounts & Schedules
 * Apps Script backend for the ATLAS PWA. Bound to the ATLAS data Google Sheet.
 * Weave Solutions · https://weavesolution.com/
 *
 * Setup (once):
 * 1. Open the ATLAS data Google Sheet > Extensions > Apps Script, paste this file as Code.gs.
 * 2. Run setupAtlas() once and allow access. It sets the starting PIN to 1234.
 * 3. Deploy > New deployment > Web app: Execute as "Me", Who has access "Anyone". Copy the /exec URL.
 * 4. Open the ATLAS app, paste the URL, log in with 1234, then change the PIN in More > Settings.
 */

const APP_SHEETS = ['Tasks', 'Projects', 'Clients', 'Filings', 'ProjectClients', 'Ledger'];
const VERSION = '3.0.0';
// Columns each sheet must have. Missing ones are added at the end of the header row automatically.
const SCHEMA = {
  Tasks: ['id', 'title', 'notes', 'area', 'group', 'due', 'repeat', 'place', 'status', 'done_on', 'updated', 'star', 'project_id'],
  Projects: ['id', 'area', 'group', 'title', 'type', 'status', 'date', 'summary', 'notes', 'links', 'logo', 'order', 'updated'],
  // A client linked to a project: start date, billing cycle, fee and next renewal.
  ProjectClients: ['id', 'project_id', 'client_id', 'start', 'billing', 'fee', 'renewal', 'status', 'notes', 'updated'],
  // Money: every charge (sale, renewal, filing fee) and every payment received.
  Ledger: ['id', 'date', 'project_id', 'client_id', 'type', 'amount', 'period', 'mode', 'note', 'updated'],
  Clients: ['id', 'kind', 'name', 'pan', 'gstin', 'mobile', 'email', 'address', 'dob', 'filing', 'fees', 'user_id', 'drive', 'docs_folder', 'returns_folder', 'notes', 'updated'],
  Filings: ['id', 'client_id', 'period', 'filed_on', 'amount', 'tax_paid', 'fees', 'docs_issued', 'hsn', 'folder', 'docs', 'notes', 'updated', 'fee_status', 'paid_on', 'r1_on'],
  Secrets: ['client_id', 'field', 'value', 'updated']
};
const SESSION_DAYS = 30;
const MAX_TRIES = 5;

function setupAtlas() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PIN_HASH')) setPinInternal_('1234');
  ensureSchema_(true);
  Logger.log('ATLAS ' + VERSION + ' is ready. Starting PIN: 1234 unless you already changed it.');
}

// Adds any missing columns from SCHEMA to the header row. Checked at most once every 6 hours.
function ensureSchema_(force) {
  const cache = CacheService.getScriptCache();
  if (!force && cache.get('schema_' + VERSION)) return;
  const ss = SpreadsheetApp.getActive();
  Object.keys(SCHEMA).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) { sh = ss.insertSheet(name); sh.getRange('A:Z').setNumberFormat('@'); sh.setFrozenRows(1); }
    const last = Math.max(sh.getLastColumn(), 1);
    const head = sh.getRange(1, 1, 1, last).getDisplayValues()[0].filter(String);
    const missing = SCHEMA[name].filter(h => head.indexOf(h) < 0);
    if (missing.length) sh.getRange(1, head.length + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
  });
  cache.put('schema_' + VERSION, '1', 21600);
}

function doGet() {
  return out_({ ok: true, app: 'ATLAS', version: VERSION });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    if (req.action === 'login') return out_(login_(req));
    if (!checkToken_(req.token)) return out_({ ok: false, error: 'auth' });
    switch (req.action) {
      case 'sync': return out_(sync_(req.since || ''));
      case 'save': return out_(save_(req.sheet, req.row));
      case 'saveMany': return out_({ ok: true, rows: (req.items || []).map(it => save_(it.sheet, it.row).row) });
      case 'secret': return out_(secret_(req.client_id));
      case 'saveSecret': return out_(saveSecret_(req.client_id, req.field, req.value));
      case 'setPin': return out_(changePin_(req.oldPin, req.newPin));
      case 'logout': PropertiesService.getScriptProperties().deleteProperty('TOK_' + req.token); return out_({ ok: true });
      default: return out_({ ok: false, error: 'Unknown action' });
    }
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

/* ---------- auth ---------- */
function hash_(pin, salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pin);
  return Utilities.base64Encode(bytes);
}
function setPinInternal_(pin) {
  const salt = Utilities.getUuid();
  const props = PropertiesService.getScriptProperties();
  props.setProperty('PIN_SALT', salt);
  props.setProperty('PIN_HASH', hash_(pin, salt));
}
function login_(req) {
  const props = PropertiesService.getScriptProperties();
  const cache = CacheService.getScriptCache();
  const tries = Number(cache.get('tries') || 0);
  if (tries >= MAX_TRIES) return { ok: false, error: 'Too many wrong PINs. Try again in 15 minutes.' };
  if (!props.getProperty('PIN_HASH')) setPinInternal_('1234');
  if (hash_(String(req.pin || ''), props.getProperty('PIN_SALT')) !== props.getProperty('PIN_HASH')) {
    cache.put('tries', String(tries + 1), 900);
    return { ok: false, error: 'Wrong PIN' };
  }
  cache.remove('tries');
  cleanTokens_();
  const token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
  props.setProperty('TOK_' + token, String(Date.now() + SESSION_DAYS * 864e5));
  return { ok: true, token: token, sheetUrl: SpreadsheetApp.getActive().getUrl(), version: VERSION };
}
function checkToken_(token) {
  if (!token) return false;
  const exp = PropertiesService.getScriptProperties().getProperty('TOK_' + token);
  return !!exp && Number(exp) > Date.now();
}
function cleanTokens_() {
  const props = PropertiesService.getScriptProperties();
  const all = props.getProperties();
  Object.keys(all).forEach(k => { if (k.indexOf('TOK_') === 0 && Number(all[k]) < Date.now()) props.deleteProperty(k); });
}
function changePin_(oldPin, newPin) {
  const props = PropertiesService.getScriptProperties();
  if (hash_(String(oldPin || ''), props.getProperty('PIN_SALT')) !== props.getProperty('PIN_HASH')) return { ok: false, error: 'Current PIN is wrong' };
  if (!/^\d{4,8}$/.test(String(newPin || ''))) return { ok: false, error: 'PIN must be 4 to 8 digits' };
  setPinInternal_(String(newPin));
  return { ok: true };
}

/* ---------- data ---------- */
function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Sheet not found: ' + name);
  return sh;
}

// Sends only rows changed after `since` (ISO time), as header + arrays to keep the payload small.
function sync_(since) {
  ensureSchema_(false);
  const res = { ok: true, now: new Date().toISOString(), full: !since, data: {} };
  APP_SHEETS.forEach(name => {
    const values = sheet_(name).getDataRange().getDisplayValues();
    const head = values.shift();
    const u = head.indexOf('updated');
    const rows = values.filter(r => r[0] && (!since || (u >= 0 && r[u] > since)));
    res.data[name] = { head: head, rows: rows };
  });
  return res;
}

function save_(name, row) {
  if (APP_SHEETS.indexOf(name) < 0) throw new Error('Cannot save to ' + name);
  if (!row || !row.id) throw new Error('Row needs an id');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_(name);
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
    row.updated = new Date().toISOString();
    const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(r => r[0]) : [];
    const idx = ids.indexOf(String(row.id));
    let current = head.map(() => '');
    if (idx >= 0) current = sh.getRange(idx + 2, 1, 1, head.length).getDisplayValues()[0];
    const merged = head.map((h, i) => (h in row ? String(row[h] == null ? '' : row[h]) : current[i]));
    const target = idx >= 0 ? sh.getRange(idx + 2, 1, 1, head.length) : sh.getRange(sh.getLastRow() + 1, 1, 1, head.length);
    target.setNumberFormat('@').setValues([merged]);
    return { ok: true, row: merged, head: head };
  } finally {
    lock.releaseLock();
  }
}

function secret_(clientId) {
  const values = sheet_('Secrets').getDataRange().getDisplayValues();
  values.shift();
  return { ok: true, items: values.filter(r => r[0] === clientId).map(r => ({ field: r[1], value: r[2] })) };
}

function saveSecret_(clientId, field, value) {
  const sh = sheet_('Secrets');
  const values = sh.getDataRange().getDisplayValues();
  const now = new Date().toISOString();
  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === clientId && values[i][1] === field) {
      sh.getRange(i + 1, 3, 1, 2).setNumberFormat('@').setValues([[value, now]]);
      return { ok: true };
    }
  }
  sh.appendRow([clientId, field, value, now]);
  return { ok: true };
}

/* Stamps the `updated` column when a row is edited by hand in the sheet, so the app picks it up. */
function onEdit(e) {
  const sh = e.range.getSheet();
  if (APP_SHEETS.indexOf(sh.getName()) < 0 && sh.getName() !== 'Secrets') return;
  if (e.range.getRow() < 2) return;
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const u = head.indexOf('updated');
  if (u < 0 || (e.range.getColumn() <= u + 1 && e.range.getLastColumn() >= u + 1)) return;
  const now = new Date().toISOString();
  for (let r = e.range.getRow(); r <= e.range.getLastRow(); r++) {
    sh.getRange(r, u + 1).setNumberFormat('@').setValue(now);
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
