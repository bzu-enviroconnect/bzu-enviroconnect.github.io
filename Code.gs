/**
 * BZU EnviroConnect – Alumni Network of the Department of Environmental Sciences, BZU Multan
 * Google Apps Script backend: receives registrations and alumni messages from the website,
 * and serves the public (approved) directory and "Voices of our Alumni".
 *
 * Setup: see README.md. Run setup() once, then Deploy > New deployment > Web app.
 * Nothing is emailed. Review everything in the website's admin panel
 * (https://bzu-enviroconnect.github.io/#admin) or in this Sheet.
 * Set the admin panel password from the Sheet: Alumni Admin > Set website admin password.
 */

const SHEET_NAME = 'Alumni';
const MSG_SHEET = 'Messages';
const AUTO_APPROVE = false;   // keep false: every entry stays PROVISIONAL until the admin approves it

// New columns are always added at the END so existing rows never shift.
const HEADERS = [
  'Timestamp', 'Full Name', 'Gender', 'Email', 'Phone', 'City', 'Country',
  'BS Session', 'MS/M.Phil. Session', 'PhD Admission', 'Roll No', 'Supervisor',
  'Job Title', 'Organisation', 'Sector', 'LinkedIn',
  'Involvement', 'Message', 'Show in Directory', 'Consent', 'Photo', 'Show Photo', 'Approved',
  'Vouched By', 'Voucher Email'
];
const APPROVED_COL = HEADERS.indexOf('Approved') + 1;
const MSG_HEADERS = ['Timestamp', 'Member ID', 'Name', 'Email', 'Message', 'Status', 'Source'];

/** Run once from the editor (safe to run again): headers, dropdowns, colours, Messages tab. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#2d2a86').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.getRange('E:E').setNumberFormat('@');   // phone numbers keep their leading 0
  sh.getRange('H:J').setNumberFormat('@');   // sessions stay as text (e.g. 2010-14)
  sh.getRange(2, 1, sh.getMaxRows() - 1, sh.getMaxColumns()).clearDataValidations();
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No', 'Spam'], true).build();
  sh.getRange(2, APPROVED_COL, sh.getMaxRows() - 1, 1).setDataValidation(rule);

  // Colour rows by status: provisional = amber, approved = green, spam = grey
  const all = sh.getRange(2, 1, sh.getMaxRows() - 1, HEADERS.length);
  const L = columnLetter_(APPROVED_COL);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$' + L + '2="No"').setBackground('#fff4dc').setRanges([all]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$' + L + '2="Yes"').setBackground('#e3f4ec').setRanges([all]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$' + L + '2="Spam"').setBackground('#eeeeee').setFontColor('#999999').setRanges([all]).build()
  ]);
  sh.autoResizeColumns(1, HEADERS.length);
  msgSheet_();
}

function msgSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let m = ss.getSheetByName(MSG_SHEET);
  if (!m) {
    m = ss.insertSheet(MSG_SHEET);
    m.getRange(1, 1, 1, MSG_HEADERS.length).setValues([MSG_HEADERS])
      .setFontWeight('bold').setBackground('#12805a').setFontColor('#ffffff');
    m.setFrozenRows(1);
    m.getRange('B:B').setNumberFormat('@');
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No', 'Spam'], true).build();
    m.getRange(2, 6, m.getMaxRows() - 1, 1).setDataValidation(rule);
  }
  return m;
}

function columnLetter_(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

/* ---------- Admin menu inside the Google Sheet ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Alumni Admin')
    .addItem('Approve selected rows (make public)', 'approveSelected')
    .addItem('Set selected rows back to provisional', 'unapproveSelected')
    .addItem('Mark selected rows as spam', 'spamSelected')
    .addSeparator()
    .addItem('Show provisional entries only', 'showPending')
    .addItem('Show all entries', 'showAll')
    .addSeparator()
    .addItem('Set website admin password', 'setAdminPassword')
    .addToUi();
}

function setStatus_(value) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const ranges = sh.getActiveRangeList();
  if (!ranges) return;
  let n = 0;
  ranges.getRanges().forEach((r) => {
    for (let row = r.getRow(); row < r.getRow() + r.getNumRows(); row++) {
      if (row < 2 || !sh.getRange(row, 2).getValue()) continue;
      sh.getRange(row, APPROVED_COL).setValue(value);
      n++;
    }
  });
  SpreadsheetApp.getActiveSpreadsheet().toast(n + ' row(s) set to "' + value + '"', 'Alumni Admin');
}
function approveSelected()   { setStatus_('Yes'); }
function unapproveSelected() { setStatus_('No'); }
function spamSelected()      { setStatus_('Spam'); }

function showPending() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (sh.getFilter()) sh.getFilter().remove();
  const f = sh.getDataRange().createFilter();
  f.setColumnFilterCriteria(APPROVED_COL, SpreadsheetApp.newFilterCriteria().whenTextEqualTo('No').build());
}
function showAll() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (sh.getFilter()) sh.getFilter().remove();
}

/* ---------- Helpers ---------- */
function clean_(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max || 200);
  if (/^[=+\-@]/.test(s)) s = "'" + s;   // stop spreadsheet formula injection
  return s;
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function norm_(s) { return String(s || '').trim().toLowerCase(); }
function tsId_(v) { return String(v instanceof Date ? v.getTime() : v); }

/** "2010-14" -> [2010, 2014]; "Admitted 2025" -> [2025, 2025]; otherwise null */
function span_(s) {
  s = String(s || '');
  let m = s.match(/^(\d{4})-(\d{2})$/);
  if (m) { const a = +m[1]; let b = Math.floor(a / 100) * 100 + +m[2]; if (b < a) b += 100; return [a, b]; }
  m = s.match(/^Admitted (\d{4})$/);
  return m ? [+m[1], +m[1]] : null;
}
/** Degrees must follow each other: BS ends before MS starts, both before PhD admission. */
function chronoError_(bs, ms, phd) {
  const B = span_(bs), M = span_(ms), P = span_(phd);
  if (B && M && B[1] > M[0]) return 'BS must end before MS/M.Phil. starts';
  if (M && P && M[1] > P[0]) return 'MS/M.Phil. must end before PhD admission';
  if (B && P && B[1] > P[0]) return 'BS must end before PhD admission';
  return '';
}

function sessionsOf_(r, col) {
  return [['BS', r[col('BS Session')]], ['MS/M.Phil.', r[col('MS/M.Phil. Session')]], ['PhD', r[col('PhD Admission')]]]
    .filter((x) => x[1]).map((x) => x[0] + ' ' + x[1]);
}

/* ---------- POST: registrations, messages, admin ---------- */
function doPost(e) {
  const p = (e && e.parameter) || {};
  if (String(p.action || '').indexOf('admin_') === 0) return admin_(p);
  if (p.website) return json_({ ok: true });                       // spam bot (honeypot)
  if (p.action === 'voice') return voice_(p);

  const required = ['name', 'email', 'city', 'country', 'sector'];
  for (const k of required) if (!String(p[k] || '').trim()) return json_({ ok: false, error: 'Missing ' + k });
  if (p.consent !== 'Yes') return json_({ ok: false, error: 'Consent required' });
  const okSession = (v, re) => !v || re.test(v) || v === 'Other / not listed';
  if (!p.bs && !p.ms && !p.phd) return json_({ ok: false, error: 'No degree selected' });
  if (!okSession(p.bs, /^\d{4}-\d{2}$/) || !okSession(p.ms, /^\d{4}-\d{2}$/) || !okSession(p.phd, /^Admitted \d{4}$/))
    return json_({ ok: false, error: 'Bad session' });
  const chrono = chronoError_(p.bs, p.ms, p.phd);
  if (chrono) return json_({ ok: false, error: chrono });

  // Optional photo: a small JPEG made by the website (about 300x300 px)
  const ph = String(p.photo || '');
  const photo = /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(ph) && ph.length < 48000 ? ph : '';

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    sh.appendRow([
      new Date(),
      clean_(p.name, 100), clean_(p.gender, 30), clean_(p.email, 120), clean_(p.phone, 25),
      clean_(p.city, 60), clean_(p.country, 60),
      clean_(p.bs, 30), clean_(p.ms, 30), clean_(p.phd, 30), clean_(p.roll, 60), clean_(p.supervisor, 120),
      clean_(p.jobtitle, 100), clean_(p.org, 120), clean_(p.sector, 60), clean_(p.linkedin, 200),
      clean_(p.engage, 400), clean_(p.message, 600),
      p.directory === 'Yes' ? 'Yes' : 'No', 'Yes',
      photo, photo && p.photo_show === 'Yes' ? 'Yes' : 'No',
      AUTO_APPROVE ? 'Yes' : 'No',
      clean_(p.voucher, 100), clean_(p.voucher_email, 120)
    ]);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}

/** An approved member shares a message. It waits for admin approval before it is shown. */
function voice_(p) {
  const msg = String(p.message || '').trim();
  if (msg.length < 10 || msg.length > 600) return json_({ ok: false, error: 'length' });
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const values = sh.getDataRange().getValues();
  const h = values[0];
  const col = (name) => h.indexOf(name);
  const email = norm_(p.email), sess = String(p.session || '');
  let member = null;
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (r[col('Approved')] === 'Yes' && norm_(r[col('Email')]) === email && sessionsOf_(r, col).indexOf(sess) >= 0) { member = r; break; }
  }
  if (!member) return json_({ ok: false, error: 'notmember' });
  const m = msgSheet_();
  const mid = tsId_(member[0]);
  const pending = m.getDataRange().getValues().filter((r) => String(r[1]) === mid && r[5] === 'No').length;
  if (pending >= 3) return json_({ ok: false, error: 'toomany' });
  m.appendRow([new Date(), mid, String(member[col('Full Name')]), String(member[col('Email')]), clean_(msg, 600), 'No', 'Website']);
  return json_({ ok: true });
}

/* ---------- GET: public directory, photos, voices ---------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const values = sh.getDataRange().getValues();
  const h = values.shift();
  const col = (name) => h.indexOf(name);
  const listed = (r) => r[col('Approved')] === 'Yes' && r[col('Show in Directory')] === 'Yes';
  const photoOk = (r) => listed(r) && r[col('Show Photo')] === 'Yes' && String(r[col('Photo')] || '').indexOf('data:image/jpeg;base64,') === 0;

  if (p.action === 'photos') {   // photos are fetched separately, a few at a time
    const want = String(p.ids || '').split(',').slice(0, 60);
    const photos = {};
    values.forEach((r) => { const id = tsId_(r[0]); if (want.indexOf(id) >= 0 && photoOk(r)) photos[id] = String(r[col('Photo')]); });
    return json_({ ok: true, photos: photos });
  }

  if (p.action === 'voices') {
    const byId = {};
    values.forEach((r) => { if (r[col('Approved')] === 'Yes') byId[tsId_(r[0])] = r; });
    const out = [];
    const m = msgSheet_().getDataRange().getValues();
    for (let i = m.length - 1; i >= 1; i--) {
      const v = m[i], r = byId[String(v[1])];
      if (v[5] !== 'Yes' || !r) continue;
      out.push({
        name: String(r[col('Full Name')]),
        sessions: sessionsOf_(r, col),
        position: [r[col('Job Title')], r[col('Organisation')]].filter(String).join(', '),
        message: String(v[4]),
        id: tsId_(r[0]),
        hasPhoto: photoOk(r)
      });
      if (out.length >= 30) break;
    }
    return json_({ ok: true, voices: out });
  }

  const alumni = [];
  let total = 0;
  values.forEach((r) => {
    if (!r[col('Full Name')] || r[col('Approved')] === 'Spam') return;
    total++;
    if (!listed(r)) return;
    alumni.push({
      id: tsId_(r[0]),
      name: String(r[col('Full Name')]),
      bs: String(r[col('BS Session')] || ''),
      ms: String(r[col('MS/M.Phil. Session')] || ''),
      phd: String(r[col('PhD Admission')] || ''),
      jobtitle: String(r[col('Job Title')]),
      org: String(r[col('Organisation')]),
      sector: String(r[col('Sector')]),
      city: String(r[col('City')]),
      country: String(r[col('Country')]),
      linkedin: String(r[col('LinkedIn')]),
      hasPhoto: photoOk(r)
    });
  });
  return json_({ ok: true, total: total, alumni: alumni });
}

/* ---------- Website admin panel ---------- */
const PROPS = PropertiesService.getScriptProperties();

function hash_(pw, salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return bytes.map((b) => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

/** Sheet menu: Alumni Admin > Set website admin password (only people who can edit the Sheet can do this). */
function setAdminPassword() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Website admin password', 'Choose a password for the admin panel at bzu-enviroconnect.github.io/#admin (at least 10 characters).', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const pw = r.getResponseText().trim();
  if (pw.length < 10) { ui.alert('Please use at least 10 characters.'); return; }
  const salt = Utilities.getUuid();
  PROPS.setProperties({ ADMIN_SALT: salt, ADMIN_HASH: hash_(pw, salt) });
  CacheService.getScriptCache().remove('admin_fails');
  ui.alert('Admin password saved. Use it at bzu-enviroconnect.github.io/#admin');
}

function checkAdmin_(pw) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('admin_fails') || 0);
  if (fails >= 10) return 'locked';
  const salt = PROPS.getProperty('ADMIN_SALT'), h = PROPS.getProperty('ADMIN_HASH');
  if (!salt || !h) return 'notset';
  if (hash_(String(pw || ''), salt) === h) { cache.remove('admin_fails'); return 'ok'; }
  cache.put('admin_fails', String(fails + 1), 900);   // 10 wrong tries locks the panel for 15 minutes
  return 'bad';
}

function admin_(p) {
  const auth = checkAdmin_(p.key);
  if (auth !== 'ok') return json_({ ok: false, auth: auth });
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const values = sh.getDataRange().getValues();
  const h = values[0];
  const col = (name) => h.indexOf(name);
  const idOf = (r) => tsId_(r[0]) + '|' + r[col('Email')];

  if (p.action === 'admin_photo' || p.action === 'admin_photo_remove') {
    for (let i = 1; i < values.length; i++) {
      if (idOf(values[i]) !== p.id) continue;
      if (p.action === 'admin_photo_remove') {
        sh.getRange(i + 1, col('Photo') + 1).setValue('');
        sh.getRange(i + 1, col('Show Photo') + 1).setValue('No');
        return json_({ ok: true });
      }
      return json_({ ok: true, photo: String(values[i][col('Photo')] || '') });
    }
    return json_({ ok: false, error: 'Not found' });
  }

  if (p.action === 'admin_set') {
    if (['Yes', 'No', 'Spam'].indexOf(p.status) < 0) return json_({ ok: false, error: 'Bad status' });
    const ids = String(p.ids || '').split(',').filter(String);
    let n = 0;
    for (let i = 1; i < values.length; i++) {
      if (ids.indexOf(idOf(values[i])) >= 0) { sh.getRange(i + 1, col('Approved') + 1).setValue(p.status); n++; }
    }
    return json_({ ok: true, updated: n });
  }

  if (p.action === 'admin_feature') {   // publish the message a graduate wrote in the registration form
    for (let i = 1; i < values.length; i++) {
      const r = values[i];
      if (idOf(r) !== p.id) continue;
      const text = String(r[col('Message')] || '').trim();
      if (!text) return json_({ ok: false, error: 'No message' });
      msgSheet_().appendRow([new Date(), tsId_(r[0]), String(r[col('Full Name')]), String(r[col('Email')]), text, 'Yes', 'Registration']);
      return json_({ ok: true });
    }
    return json_({ ok: false, error: 'Not found' });
  }

  if (p.action === 'admin_msg_set') {
    if (['Yes', 'No', 'Spam'].indexOf(p.status) < 0) return json_({ ok: false, error: 'Bad status' });
    const m = msgSheet_(), mv = m.getDataRange().getValues();
    for (let i = 1; i < mv.length; i++) {
      if (tsId_(mv[i][0]) === String(p.id)) { m.getRange(i + 1, 6).setValue(p.status); return json_({ ok: true }); }
    }
    return json_({ ok: false, error: 'Not found' });
  }

  // admin_list: registrations (with vouch + duplicate checks) and messages
  const approved = [];
  for (let i = 1; i < values.length; i++) if (values[i][col('Approved')] === 'Yes') approved.push(values[i]);
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[col('Full Name')]) continue;
    const o = { id: idOf(r) };
    h.forEach((name, k) => { if (name !== 'Photo') o[name] = r[k] instanceof Date ? Utilities.formatDate(r[k], 'Asia/Karachi', 'dd MMM yyyy, HH:mm') : String(r[k]); });
    o.hasPhoto = String(r[col('Photo')] || '').indexOf('data:image/jpeg;base64,') === 0;

    // Vouch check: is the named referee an approved member, ideally from the same session?
    const vEmail = norm_(r[col('Voucher Email')]), vName = norm_(r[col('Vouched By')]);
    if (vEmail || vName) {
      const mine = sessionsOf_(r, col);
      const ref = approved.find((a) => a !== r && ((vEmail && norm_(a[col('Email')]) === vEmail) || (!vEmail && vName && norm_(a[col('Full Name')]) === vName)));
      o.vouch = !ref ? 'notfound' : (sessionsOf_(ref, col).some((s) => mine.indexOf(s) >= 0) ? 'same' : 'member');
      if (ref) o.vouchName = String(ref[col('Full Name')]);
    }
    // Duplicate check: same email or same roll number in another entry
    const dups = [];
    const em = norm_(r[col('Email')]), roll = norm_(r[col('Roll No')]);
    for (let j = 1; j < values.length; j++) {
      if (j === i || !values[j][col('Full Name')]) continue;
      if ((em && norm_(values[j][col('Email')]) === em) || (roll && norm_(values[j][col('Roll No')]) === roll)) dups.push(String(values[j][col('Full Name')]));
    }
    if (dups.length) o.dups = dups;
    rows.push(o);
  }
  const msgs = [];
  const mv = msgSheet_().getDataRange().getValues();
  for (let i = mv.length - 1; i >= 1; i--) {
    const v = mv[i];
    if (!v[2]) continue;
    msgs.push({ id: tsId_(v[0]), when: v[0] instanceof Date ? Utilities.formatDate(v[0], 'Asia/Karachi', 'dd MMM yyyy, HH:mm') : String(v[0]),
      name: String(v[2]), email: String(v[3]), message: String(v[4]), status: String(v[5]), source: String(v[6]) });
  }
  return json_({ ok: true, rows: rows.reverse(), messages: msgs });
}
