/**
 * BZU EnviroConnect – Alumni Network of the Department of Environmental Sciences, BZU Multan
 * Google Apps Script backend: receives registrations from the website
 * and serves the public (verified) alumni directory.
 *
 * Setup: see README.md. Run setup() once, then Deploy > New deployment > Web app.
 * New registrations are NOT emailed. Review them in the website's admin panel
 * (https://bzu-enviroconnect.github.io/#admin) or in this Sheet.
 * Set the admin panel password from the Sheet: Alumni Admin > Set website admin password.
 */

const SHEET_NAME = 'Alumni';
const AUTO_APPROVE = false;   // keep false: every entry stays PROVISIONAL until the admin approves it

const HEADERS = [
  'Timestamp', 'Full Name', 'Gender', 'Email', 'Phone', 'City', 'Country',
  'BS Session', 'MS/M.Phil. Session', 'PhD Admission', 'Roll No', 'Supervisor',
  'Job Title', 'Organisation', 'Sector', 'LinkedIn',
  'Involvement', 'Message', 'Show in Directory', 'Consent', 'Photo', 'Show Photo', 'Approved'
];

/** Run once from the editor to create the sheet, headers and the Approved dropdown. */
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
  sh.getRange(2, HEADERS.length, sh.getMaxRows() - 1, 1).setDataValidation(rule);

  // Colour rows by status: provisional = amber, approved = green, spam = grey
  const all = sh.getRange(2, 1, sh.getMaxRows() - 1, HEADERS.length);
  const L = columnLetter_(HEADERS.length);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$' + L + '2="No"').setBackground('#fff4dc').setRanges([all]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$' + L + '2="Yes"').setBackground('#e3f4ec').setRanges([all]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$' + L + '2="Spam"').setBackground('#eeeeee').setFontColor('#999999').setRanges([all]).build()
  ]);
  sh.autoResizeColumns(1, HEADERS.length);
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
      sh.getRange(row, HEADERS.length).setValue(value);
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
  f.setColumnFilterCriteria(HEADERS.length, SpreadsheetApp.newFilterCriteria().whenTextEqualTo('No').build());
}
function showAll() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (sh.getFilter()) sh.getFilter().remove();
}

function clean_(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max || 200);
  if (/^[=+\-@]/.test(s)) s = "'" + s;   // stop spreadsheet formula injection
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Registration form submissions */
function doPost(e) {
  const p = (e && e.parameter) || {};
  if (String(p.action || '').indexOf('admin_') === 0) return admin_(p);
  if (p.website) return json_({ ok: true });                       // spam bot (honeypot)
  const required = ['name', 'email', 'city', 'country', 'sector'];
  for (const k of required) if (!String(p[k] || '').trim()) return json_({ ok: false, error: 'Missing ' + k });
  if (p.consent !== 'Yes') return json_({ ok: false, error: 'Consent required' });
  const okSession = (v, re) => !v || re.test(v) || v === 'Other / not listed';
  if (!p.bs && !p.ms && !p.phd) return json_({ ok: false, error: 'No degree selected' });
  if (!okSession(p.bs, /^\d{4}-\d{2}$/) || !okSession(p.ms, /^\d{4}-\d{2}$/) || !okSession(p.phd, /^Admitted \d{4}$/))
    return json_({ ok: false, error: 'Bad session' });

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
      AUTO_APPROVE ? 'Yes' : 'No'
    ]);
  } finally {
    lock.releaseLock();
  }

  return json_({ ok: true });
}

/** Public directory: only approved entries that agreed to be listed; never email/phone. */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const values = sh.getDataRange().getValues();
  const h = values.shift();
  const col = (name) => h.indexOf(name);
  const pubId = (r) => String(r[0] instanceof Date ? r[0].getTime() : r[0]);
  const listed = (r) => r[col('Approved')] === 'Yes' && r[col('Show in Directory')] === 'Yes';
  const photoOk = (r) => listed(r) && r[col('Show Photo')] === 'Yes' && String(r[col('Photo')] || '').indexOf('data:image/jpeg;base64,') === 0;

  if (p.action === 'photos') {   // photos are fetched separately, a session at a time
    const want = String(p.ids || '').split(',').slice(0, 60);
    const photos = {};
    values.forEach((r) => { const id = pubId(r); if (want.indexOf(id) >= 0 && photoOk(r)) photos[id] = String(r[col('Photo')]); });
    return json_({ ok: true, photos: photos });
  }

  const alumni = [];
  let total = 0;
  values.forEach((r) => {
    if (!r[col('Full Name')] || r[col('Approved')] === 'Spam') return;
    total++;
    if (!listed(r)) return;
    alumni.push({
      id: pubId(r),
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
  const idOf = (r) => (r[0] instanceof Date ? r[0].getTime() : String(r[0])) + '|' + r[col('Email')];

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

  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[col('Full Name')]) continue;
    const o = { id: idOf(r) };
    h.forEach((name, k) => { if (name !== 'Photo') o[name] = r[k] instanceof Date ? Utilities.formatDate(r[k], 'Asia/Karachi', 'dd MMM yyyy, HH:mm') : String(r[k]); });
    o.hasPhoto = String(r[col('Photo')] || '').indexOf('data:image/jpeg;base64,') === 0;
    rows.push(o);
  }
  return json_({ ok: true, rows: rows.reverse() });
}
