/**
 * College Dude Mailbox Repair CRM - server for the jobs page
 *
 * The jobs page itself now lives on GitHub Pages. This Apps Script project
 * is its server: it reads and writes the Google Sheet, and it only answers
 * someone who has entered the PIN. It replaces the stage 2 code in the
 * same Apps Script project. Stage 1 (alerts and Twilio) stays as it is.
 *
 * Deploy as a web app: run as you, access "Anyone". The page can't use
 * Google's sign-in, so the PIN is what keeps customer details private.
 */

// ===== Settings =====
// The sheet ID (the code between /d/ and /edit in the sheet's address).
const SHEET_ID = '1T7BvEjc8i4MnhP4IEd6MkgpPLYQ1VD010g2riwWR9gI';
// The PIN you and Charlie will type to open the page. Use at least 6 digits.
// After you change it, run setPin once. Changing it signs out every phone.
const NEW_PIN = '';
// ====================

const SESSION_DAYS = 30;       // how long a phone stays signed in
const MAX_TRIES = 5;           // wrong PINs allowed...
const LOCK_MINUTES = 15;       // ...before sign-in pauses for this long

/** Run once from the editor after filling in NEW_PIN. */
function setPin() {
  const pin = String(NEW_PIN).trim();
  if (!/^\d{6,}$/.test(pin)) throw new Error('Set NEW_PIN to at least 6 digits, save, then run setPin again.');
  const props = PropertiesService.getScriptProperties();
  const salt = Utilities.getUuid();
  props.setProperty('PIN_SALT', salt);
  props.setProperty('PIN_HASH', hash_(salt + pin));
  // Sign out every phone that used the old PIN.
  Object.keys(props.getProperties()).forEach(function (k) { if (k.indexOf('TOKEN_') === 0) props.deleteProperty(k); });
  Logger.log('PIN saved. Phones will need the new PIN.');
}

/** Run once from the editor: creates the Jobs and Steps tabs and copies in existing requests. */
function setupJobs() {
  const ss = openSheet_();
  getOrCreate_(ss, JOBS_SHEET, JOB_HEADERS);
  const steps = getOrCreate_(ss, STEPS_SHEET, STEP_HEADERS);
  if (steps.getLastRow() < 2) {
    steps.getRange(2, 1, DEFAULT_STEPS.length, 2).setValues(DEFAULT_STEPS);
  }
  const added = syncJobs_(ss);
  Logger.log('Setup done. Requests copied into Jobs: ' + added + '.');
}

/** A plain check that the server is up. It shows no customer details. */
function doGet() {
  return ContentService.createTextOutput('College Dude CRM server is running.');
}

/** Every request from the jobs page comes here. */
function doPost(e) {
  var req = {};
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return json_({ ok: false, error: 'bad_request' }); }
  try {
    if (req.action === 'login') return json_(login_(String(req.pin || '')));
    if (!checkToken_(req.token)) return json_({ ok: false, error: 'auth' });
    if (req.action === 'getData') return json_({ ok: true, data: getData_() });
    if (req.action === 'saveJob') { saveJob_(req.id, req.changes || {}); return json_({ ok: true }); }
    if (req.action === 'logout') { PropertiesService.getScriptProperties().deleteProperty('TOKEN_' + req.token); return json_({ ok: true }); }
    return json_({ ok: false, error: 'bad_request' });
  } catch (err) {
    return json_({ ok: false, error: 'server', message: String(err && err.message || err) });
  }
}

// ---------- sign-in ----------

function login_(pin) {
  const props = PropertiesService.getScriptProperties();
  const cache = CacheService.getScriptCache();
  const hashStored = props.getProperty('PIN_HASH');
  if (!hashStored) return { ok: false, error: 'no_pin' };
  if (cache.get('LOCKED')) return { ok: false, error: 'locked', minutes: LOCK_MINUTES };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (hash_(props.getProperty('PIN_SALT') + pin.trim()) !== hashStored) {
      const tries = Number(cache.get('FAILS') || 0) + 1;
      cache.put('FAILS', String(tries), LOCK_MINUTES * 60);
      if (tries >= MAX_TRIES) { cache.put('LOCKED', '1', LOCK_MINUTES * 60); cache.remove('FAILS'); }
      return { ok: false, error: 'wrong_pin' };
    }
    cache.remove('FAILS');
    pruneTokens_(props);
    const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    props.setProperty('TOKEN_' + token, String(Date.now() + SESSION_DAYS * 86400000));
    return { ok: true, token: token };
  } finally {
    lock.releaseLock();
  }
}

function checkToken_(token) {
  if (!token || !/^[0-9a-f]{64}$/.test(String(token))) return false;
  const expires = Number(PropertiesService.getScriptProperties().getProperty('TOKEN_' + token) || 0);
  return expires > Date.now();
}

function pruneTokens_(props) {
  const all = props.getProperties();
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('TOKEN_') === 0 && Number(all[k]) < Date.now()) props.deleteProperty(k);
  });
}

function hash_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- jobs ----------

const JOBS_SHEET = 'Jobs';
const STEPS_SHEET = 'Steps';
const TEXTS_SHEET = 'Texts';
const JOB_HEADERS = ['Job ID', 'Submitted', 'Name', 'Email', 'Address', 'City', 'Mobile',
  'Texts OK', 'Work requested', 'Status', 'Start date', 'Quote', 'Notes', 'History', 'Updated'];
const STEP_HEADERS = ['Step', 'Kind'];
// Kind: main = part of the normal flow, side = a pause like rain,
// closed = the job is finished or won't happen. Edit these in the Steps tab.
const DEFAULT_STEPS = [
  ['New request', 'main'],
  ['First contact', 'main'],
  ['Quote sent', 'main'],
  ['Quote accepted', 'main'],
  ['Scheduled', 'main'],
  ['First coats done', 'main'],
  ['Job complete, invoice sent', 'main'],
  ['Thank you and review request', 'closed'],
  ['Rain delay', 'side'],
  ['Out of service area', 'closed']
];

/** Everything the page needs to draw the list. */
function getData_() {
  const ss = openSheet_();
  syncJobs_(ss);
  const tz = ss.getSpreadsheetTimeZone();
  const steps = readSteps_(ss);
  const texts = readTexts_(ss, tz);
  const sheet = ss.getSheetByName(JOBS_SHEET);
  const values = sheet.getLastRow() > 1
    ? sheet.getRange(2, 1, sheet.getLastRow() - 1, JOB_HEADERS.length).getValues() : [];
  const jobs = values.filter(function (r) { return r[0]; }).map(function (r) {
    const phone = digits_(r[6]);
    return {
      id: String(r[0]),
      submitted: fmtDate_(r[1], tz, 'MMM d, yyyy'),
      submittedSort: r[1] instanceof Date ? r[1].getTime() : 0,
      name: String(r[2]), email: String(r[3]), address: String(r[4]), city: String(r[5]),
      mobile: String(r[6]), textsOk: String(r[7]), work: String(r[8]),
      status: String(r[9]) || steps[0].name,
      startDate: fmtDate_(r[10], tz, 'yyyy-MM-dd'),
      quote: r[11] === '' ? '' : String(r[11]),
      notes: String(r[12]), history: String(r[13]),
      texts: phone ? (texts[phone] || []) : []
    };
  });
  jobs.sort(function (a, b) { return b.submittedSort - a.submittedSort; });
  return { steps: steps, jobs: jobs };
}

/** Saves one job's changes. */
function saveJob_(id, changes) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = openSheet_();
    const tz = ss.getSpreadsheetTimeZone();
    const sheet = ss.getSheetByName(JOBS_SHEET);
    const ids = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 1), 1).getValues();
    var row = -1;
    for (var i = 0; i < ids.length; i++) { if (String(ids[i][0]) === String(id)) { row = i + 2; break; } }
    if (row < 0) throw new Error('That job was not found. Reload the page and try again.');

    const current = sheet.getRange(row, 1, 1, JOB_HEADERS.length).getValues()[0];
    const stepNames = readSteps_(ss).map(function (s) { return s.name; });
    const status = stepNames.indexOf(changes.status) >= 0 ? changes.status : current[9];
    var history = String(current[13] || '');
    if (status !== current[9]) {
      history = Utilities.formatDate(new Date(), tz, 'MMM d, yyyy h:mm a') + ': ' + status +
        (history ? '\n' + history : '');
    }
    var start = '';
    if (changes.startDate && /^\d{4}-\d{2}-\d{2}$/.test(changes.startDate)) {
      const p = changes.startDate.split('-');
      start = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
    }
    var quote = String(changes.quote || '').replace(/[^0-9.]/g, '');
    quote = quote === '' ? '' : Number(quote);

    sheet.getRange(row, 10, 1, 6).setValues([[status, start, quote,
      String(changes.notes || '').slice(0, 5000), history, new Date()]]);
    return true;
  } finally {
    lock.releaseLock();
  }
}


// ---------- helpers ----------

function openSheet_() {
  if (!SHEET_ID || SHEET_ID === 'PASTE_SHEET_ID_HERE') {
    throw new Error('Paste the sheet ID into SHEET_ID at the top, then save and run setupJobs again.');
  }
  return SpreadsheetApp.openById(SHEET_ID);
}

function getOrCreate_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** Copies any new form answers into the Jobs tab. Returns how many were added. */
function syncJobs_(ss) {
  const form = findFormSheet_(ss);
  if (!form || form.getLastRow() < 2) return 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const jobs = getOrCreate_(ss, JOBS_SHEET, JOB_HEADERS);
    const data = form.getDataRange().getValues();
    const cols = mapFormColumns_(data[0]);
    const existing = {};
    if (jobs.getLastRow() > 1) {
      jobs.getRange(2, 1, jobs.getLastRow() - 1, 1).getValues()
        .forEach(function (r) { existing[String(r[0])] = true; });
    }
    const firstStep = readSteps_(ss)[0].name;
    const rows = [];
    for (var i = 1; i < data.length; i++) {
      const r = data[i];
      if (!(r[0] instanceof Date)) continue;
      const id = 'J' + r[0].getTime();
      if (existing[id]) continue;
      const pick = function (c) { return c < 0 ? '' : String(r[c]).trim(); };
      rows.push([id, r[0], pick(cols.name), pick(cols.email), pick(cols.address), pick(cols.city),
        pick(cols.mobile), pick(cols.texts) ? 'Yes' : 'No', pick(cols.work), firstStep,
        '', '', '', '', new Date()]);
    }
    if (rows.length) {
      jobs.getRange(jobs.getLastRow() + 1, 1, rows.length, JOB_HEADERS.length).setValues(rows);
    }
    return rows.length;
  } finally {
    lock.releaseLock();
  }
}

function findFormSheet_(ss) {
  const sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) { if (sheets[i].getFormUrl()) return sheets[i]; }
  for (var j = 0; j < sheets.length; j++) { if (/form responses/i.test(sheets[j].getName())) return sheets[j]; }
  return null;
}

/** Works out which form question is which from the question titles. */
function mapFormColumns_(headers) {
  const used = { 0: true };
  const find = function (pattern) {
    for (var i = 1; i < headers.length; i++) {
      if (!used[i] && pattern.test(String(headers[i]))) { used[i] = true; return i; }
    }
    return -1;
  };
  const texts = find(/text message|sms|consent|agree/i);
  const email = find(/e-?mail/i);
  const mobile = find(/mobile|phone|cell/i);
  const address = find(/address|gate/i);
  const city = find(/city/i);
  const work = find(/like done|service|work|describe|repair/i);
  const name = find(/name/i);
  return { name: name, email: email, address: address, city: city, mobile: mobile, texts: texts, work: work };
}

function readSteps_(ss) {
  const sheet = ss.getSheetByName(STEPS_SHEET);
  const rows = sheet && sheet.getLastRow() > 1
    ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues() : DEFAULT_STEPS;
  const steps = rows.filter(function (r) { return String(r[0]).trim(); }).map(function (r) {
    const kind = String(r[1] || 'main').trim().toLowerCase();
    return { name: String(r[0]).trim(), kind: ['main', 'side', 'closed'].indexOf(kind) >= 0 ? kind : 'main' };
  });
  return steps.length ? steps : DEFAULT_STEPS.map(function (r) { return { name: r[0], kind: r[1] }; });
}

/** Groups the Texts tab by the customer's 10-digit number. */
function readTexts_(ss, tz) {
  const sheet = ss.getSheetByName(TEXTS_SHEET);
  const out = {};
  if (!sheet || sheet.getLastRow() < 2) return out;
  sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues().forEach(function (r) {
    const incoming = String(r[1]).toLowerCase() !== 'outgoing';
    const phone = digits_(incoming ? r[2] : r[3]);
    if (!phone) return;
    (out[phone] = out[phone] || []).push({
      at: fmtDate_(r[0], tz, 'MMM d, h:mm a'), dir: incoming ? 'in' : 'out',
      body: String(r[4]), photos: String(r[5]) ? String(r[5]).split('\n').length : 0
    });
  });
  return out;
}

function digits_(v) {
  const d = String(v || '').replace(/\D/g, '');
  return d.length >= 10 ? d.slice(-10) : '';
}

function fmtDate_(v, tz, pattern) {
  return v instanceof Date ? Utilities.formatDate(v, tz, pattern) : (v ? String(v) : '');
}
