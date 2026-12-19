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
  'Vouched By', 'Voucher Email', 'Mentor Listing'
];
const APPROVED_COL = HEADERS.indexOf('Approved') + 1;
const MSG_HEADERS = ['Timestamp', 'Member ID', 'Name', 'Email', 'Message', 'Status', 'Source'];
// Extra tabs, created by setup() and on first use. Status is always the last column.
const TABS = {
  Notices: ['Timestamp', 'Title', 'Category', 'Body', 'Link', 'Expires', 'Status'],
  Requests: ['Timestamp', 'Member ID', 'Name', 'Email', 'Type', 'Changes', 'Photo', 'Status'],
  Jobs: ['Timestamp', 'Member ID', 'Posted By', 'Email', 'Title', 'Organisation', 'Kind', 'Location', 'Details', 'How to Apply', 'Deadline', 'Status'],
  MentorRequests: ['Timestamp', 'Student Name', 'Contact', 'Programme', 'Mentor ID', 'Mentor Name', 'Message', 'Status'],
  Edits: ['Timestamp', 'Member ID', 'Name', 'Field', 'Old Value', 'New Value']   // log of corrections made by the admin
};
// Registration fields the admin may correct on the website, with their maximum length.
// Consent, directory, photo and mentor choices are left out on purpose: those belong to the graduate.
const EDITABLE = {
  'Full Name': 100, 'Gender': 30, 'Email': 120, 'Phone': 25, 'City': 60, 'Country': 60,
  'BS Session': 30, 'MS/M.Phil. Session': 30, 'PhD Admission': 30, 'Roll No': 60, 'Supervisor': 120,
  'Job Title': 100, 'Organisation': 120, 'Sector': 60, 'LinkedIn': 200, 'Message': 600
};
function tab_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let t = ss.getSheetByName(name);
  if (!t) {
    const hd = TABS[name];
    t = ss.insertSheet(name);
    t.getRange(1, 1, 1, hd.length).setValues([hd]).setFontWeight('bold').setBackground('#2d2a86').setFontColor('#ffffff');
    t.setFrozenRows(1);
    try { t.getRange('A:' + columnLetter_(hd.length)).setNumberFormat('@'); } catch (e) {}   // keep ids, dates and phone numbers as text
  }
  return t;
}
function rowsOf_(name) {
  const v = tab_(name).getDataRange().getValues();
  const h = v.shift();
  return v.map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => (o[k] = r[j] instanceof Date ? Utilities.formatDate(r[j], 'Asia/Karachi', 'yyyy-MM-dd') : String(r[j]))); return o; }).filter((o) => o.Timestamp !== '');
}
function setTabStatus_(name, id, status) {
  const t = tab_(name), v = t.getDataRange().getValues();
  const sc = TABS[name].indexOf('Status') + 1;
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(id)) { t.getRange(i + 1, sc).setValue(status); return true; }
  return false;
}
function stamp_() { return String(Date.now()); }   // text id stored in the Timestamp column of the extra tabs
function today_() { return Utilities.formatDate(new Date(), 'Asia/Karachi', 'yyyy-MM-dd'); }
function when_(id) { const n = Number(id); return n ? Utilities.formatDate(new Date(n), 'Asia/Karachi', 'dd MMM yyyy') : ''; }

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
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No', 'Spam', 'Removed'], true).build();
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
  Object.keys(TABS).forEach(tab_);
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
/** Pakistani and international numbers compared by their last 10 digits: 0333-5475212, +92 333 5475212 and 923335475212 match. */
function phoneKey_(s) { const d = String(s || '').replace(/\D/g, ''); return d.length >= 10 ? d.slice(-10) : ''; }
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
  if (p.action === 'request') return request_(p);
  if (p.action === 'job') return job_(p);
  if (p.action === 'mentor_req') return mentorReq_(p);

  const required = ['name', 'email', 'phone', 'city', 'country', 'sector'];
  for (const k of required) if (!String(p[k] || '').trim()) return json_({ ok: false, error: 'Missing ' + k });
  if (p.consent !== 'Yes') return json_({ ok: false, error: 'Consent required' });
  if (!phoneKey_(p.phone)) return json_({ ok: false, error: 'Bad phone' });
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
    // One entry per email and per WhatsApp/phone number (entries marked Spam or Removed don't count)
    const all = sh.getDataRange().getValues(), hd = all[0], c = (n) => hd.indexOf(n);
    const em = norm_(p.email), ph = phoneKey_(p.phone);
    for (let i = 1; i < all.length; i++) {
      const r = all[i], st = r[c('Approved')];
      if (!r[c('Full Name')] || st === 'Spam' || st === 'Removed') continue;
      const sameEmail = em && norm_(r[c('Email')]) === em, samePhone = ph && phoneKey_(r[c('Phone')]) === ph;
      if (sameEmail || samePhone) return json_({ ok: false, error: 'duplicate', by: sameEmail ? 'email' : 'phone', status: st === 'Yes' ? 'approved' : 'pending' });
    }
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
      clean_(p.voucher, 100), clean_(p.voucher_email, 120),
      p.mentor_list === 'Yes' ? 'Yes' : 'No'
    ]);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}

/** Finds an approved member by registered email + one of their sessions (e.g. "BS 2010-14"). */
function member_(email, sess) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const values = sh.getDataRange().getValues();
  const h = values[0];
  const col = (name) => h.indexOf(name);
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (r[col('Approved')] === 'Yes' && norm_(r[col('Email')]) === norm_(email) && sessionsOf_(r, col).indexOf(String(sess || '')) >= 0)
      return { r: r, row: i + 1, col: col, sh: sh };
  }
  return null;
}

/** Approved member asks to update or remove their entry; the admin approves it. */
function request_(p) {
  const m = member_(p.email, p.session);
  if (!m) return json_({ ok: false, error: 'notmember' });
  const type = p.type === 'Remove' ? 'Remove' : 'Update';
  const allowed = ['jobtitle', 'org', 'sector', 'city', 'country', 'linkedin', 'directory', 'photo_show', 'mentor_list'];
  const ch = {};
  if (type === 'Update') allowed.forEach((k) => { const v = String(p[k] || '').trim(); if (v) ch[k] = v.slice(0, 200); });
  const ph = String(p.photo || '');
  const photo = /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(ph) && ph.length < 48000 ? ph : '';
  if (type === 'Update' && !Object.keys(ch).length && !photo) return json_({ ok: false, error: 'nochange' });
  const mid = tsId_(m.r[0]);
  const pend = rowsOf_('Requests').filter((x) => x['Member ID'] === mid && x.Status === 'No').length;
  if (pend >= 3) return json_({ ok: false, error: 'toomany' });
  tab_('Requests').appendRow([stamp_(), mid, String(m.r[m.col('Full Name')]), String(m.r[m.col('Email')]), type,
    type === 'Remove' ? clean_(p.reason, 300) : JSON.stringify(ch), photo, 'No']);
  return json_({ ok: true });
}

/** Approved member posts a job or internship; shown after admin approval. */
function job_(p) {
  const m = member_(p.email, p.session);
  if (!m) return json_({ ok: false, error: 'notmember' });
  if (!String(p.title || '').trim() || !String(p.org || '').trim() || !String(p.apply || '').trim()) return json_({ ok: false, error: 'missing' });
  const dl = /^\d{4}-\d{2}-\d{2}$/.test(String(p.deadline || '')) ? String(p.deadline) : '';
  tab_('Jobs').appendRow([stamp_(), tsId_(m.r[0]), String(m.r[m.col('Full Name')]), String(m.r[m.col('Email')]),
    clean_(p.title, 120), clean_(p.org, 120), p.kind === 'Internship' ? 'Internship' : 'Job', clean_(p.location, 80),
    clean_(p.details, 800), clean_(p.apply, 200), dl, 'No']);
  return json_({ ok: true });
}

/** A student asks to be connected with a listed mentor; goes to the admin only. */
function mentorReq_(p) {
  const name = String(p.name || '').trim(), contact = String(p.contact || '').trim(), msg = String(p.message || '').trim();
  if (!name || !contact || msg.length < 10) return json_({ ok: false, error: 'missing' });
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const values = sh.getDataRange().getValues(), h = values[0], col = (n) => h.indexOf(n);
  const r = values.find((x, i) => i > 0 && tsId_(x[0]) === String(p.mentor) && x[col('Approved')] === 'Yes' && x[col('Mentor Listing')] === 'Yes');
  if (!r) return json_({ ok: false, error: 'nomentor' });
  tab_('MentorRequests').appendRow([stamp_(), clean_(name, 100), clean_(contact, 120), clean_(p.programme, 80), tsId_(r[0]), String(r[col('Full Name')]), clean_(msg, 600), 'No']);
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

  if (p.action === 'notices') {
    const t = today_();
    const out = rowsOf_('Notices').filter((n) => n.Status === 'Yes' && (!n.Expires || n.Expires >= t)).reverse()
      .map((n) => ({ id: n.Timestamp, date: when_(n.Timestamp), title: n.Title, category: n.Category, body: n.Body, link: n.Link }));
    return json_({ ok: true, notices: out.slice(0, 30) });
  }
  if (p.action === 'jobs') {
    const t = today_();
    const out = rowsOf_('Jobs').filter((j) => j.Status === 'Yes' && (!j.Deadline || j.Deadline >= t)).reverse()
      .map((j) => ({ id: j.Timestamp, date: when_(j.Timestamp), title: j.Title, org: j.Organisation, kind: j.Kind, location: j.Location,
        details: j['Details'], apply: j['How to Apply'], deadline: j.Deadline, by: j['Posted By'] }));
    return json_({ ok: true, jobs: out.slice(0, 50) });
  }
  if (p.action === 'mentors') {
    const out = [];
    values.forEach((r) => {
      if (!listed(r) || r[col('Mentor Listing')] !== 'Yes') return;
      out.push({ id: tsId_(r[0]), name: String(r[col('Full Name')]), sessions: sessionsOf_(r, col),
        position: [r[col('Job Title')], r[col('Organisation')]].filter(String).join(', '), sector: String(r[col('Sector')]),
        city: [r[col('City')], r[col('Country')]].filter(String).join(', '), hasPhoto: photoOk(r) });
    });
    return json_({ ok: true, mentors: out });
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
    if (!r[col('Full Name')] || r[col('Approved')] === 'Spam' || r[col('Approved')] === 'Removed') return;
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

/**
 * Admin corrects a registration (e.g. a misspelled name). p.changes = {"Full Name": {"from": "...", "to": "..."}}.
 * Every correction is logged in the Edits tab. Only called from admin_(), after the password check.
 */
function adminEdit_(p) {
  let ch;
  try { ch = JSON.parse(p.changes || '{}'); } catch (e) { return json_({ ok: false, error: 'bad' }); }
  const fields = Object.keys(ch || {});
  if (!fields.length) return json_({ ok: false, error: 'nochange' });
  if (fields.some((f) => !Object.prototype.hasOwnProperty.call(EDITABLE, f) || !ch[f])) return json_({ ok: false, error: 'bad' });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const values = sh.getDataRange().getValues(), h = values[0], col = (n) => h.indexOf(n);
    const i = values.findIndex((r, k) => k > 0 && tsId_(r[0]) + '|' + r[col('Email')] === p.id);
    if (i < 0) return json_({ ok: false, error: 'stale' });
    const r = values[i];
    const text = (v) => v instanceof Date ? Utilities.formatDate(v, 'Asia/Karachi', 'dd MMM yyyy, HH:mm') : String(v);
    if (fields.some((f) => text(r[col(f)]) !== String(ch[f].from))) return json_({ ok: false, error: 'stale' });

    const to = {};
    fields.forEach((f) => { to[f] = clean_(ch[f].to, EDITABLE[f]); });
    const now = (f) => f in to ? to[f] : String(r[col(f)] || '');

    for (const f of ['Full Name', 'Email', 'Phone', 'City', 'Country', 'Sector']) if (f in to && !to[f]) return json_({ ok: false, error: 'missing', field: f });
    if ('Email' in to && !/^[^\s@,|]+@[^\s@,|]+\.[^\s@,|]+$/.test(to.Email)) return json_({ ok: false, error: 'email' });
    if ('Phone' in to && !phoneKey_(to.Phone)) return json_({ ok: false, error: 'phone' });
    if (to.LinkedIn && !/^https?:\/\//i.test(to.LinkedIn)) return json_({ ok: false, error: 'linkedin' });
    const SESS = { 'BS Session': /^\d{4}-\d{2}$/, 'MS/M.Phil. Session': /^\d{4}-\d{2}$/, 'PhD Admission': /^Admitted \d{4}$/ };
    const touched = Object.keys(SESS).filter((f) => f in to);
    if (touched.some((f) => to[f] && !SESS[f].test(to[f]) && to[f] !== 'Other / not listed')) return json_({ ok: false, error: 'bad' });
    if (touched.length) {
      const s = Object.keys(SESS).map(now);
      if (!s.some(String)) return json_({ ok: false, error: 'nodegree' });
      const chrono = chronoError_(s[0], s[1], s[2]);
      if (chrono) return json_({ ok: false, error: 'chrono', detail: chrono });
    }
    // A corrected email or phone must not belong to another entry
    for (let k = 1; k < values.length; k++) {
      const o = values[k];
      if (k === i || !o[col('Full Name')] || o[col('Approved')] === 'Spam' || o[col('Approved')] === 'Removed') continue;
      if (('Email' in to && norm_(o[col('Email')]) === norm_(to.Email)) || ('Phone' in to && phoneKey_(o[col('Phone')]) === phoneKey_(to.Phone)))
        return json_({ ok: false, error: 'duplicate', name: String(o[col('Full Name')]) });
    }

    const mid = tsId_(r[0]), log = tab_('Edits');
    fields.forEach((f) => {
      log.appendRow([stamp_(), mid, clean_(now('Full Name'), 100), f, clean_(r[col(f)], 600), to[f]]);
      sh.getRange(i + 1, col(f) + 1).setValue(to[f]);
    });

    // Name and email are copied into other tabs (e.g. "posted by" on a job): correct those copies too
    const copy = (sheet, idName, from, name) => {
      if (!(from in to)) return;
      const v = sheet.getDataRange().getValues(), a = v[0].indexOf(idName), b = v[0].indexOf(name);
      for (let k = 1; k < v.length; k++) if (String(v[k][a]) === mid) sheet.getRange(k + 1, b + 1).setValue(to[from]);
    };
    const ms = msgSheet_();
    copy(ms, 'Member ID', 'Full Name', 'Name');          copy(ms, 'Member ID', 'Email', 'Email');
    copy(tab_('Requests'), 'Member ID', 'Full Name', 'Name'); copy(tab_('Requests'), 'Member ID', 'Email', 'Email');
    copy(tab_('Jobs'), 'Member ID', 'Full Name', 'Posted By'); copy(tab_('Jobs'), 'Member ID', 'Email', 'Email');
    copy(tab_('MentorRequests'), 'Mentor ID', 'Full Name', 'Mentor Name');
    if (to.Message) {   // registration message already featured in Voices
      const v = ms.getDataRange().getValues();
      for (let k = 1; k < v.length; k++)
        if (String(v[k][1]) === mid && v[k][6] === 'Registration' && String(v[k][4]).trim() === String(r[col('Message')]).trim()) ms.getRange(k + 1, 5).setValue(to.Message);
    }
    return json_({ ok: true, edited: fields.length });
  } finally {
    lock.releaseLock();
  }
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

  if (p.action === 'admin_edit') return adminEdit_(p);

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

  if (p.action === 'admin_notice_add') {
    if (!String(p.title || '').trim()) return json_({ ok: false, error: 'missing' });
    const link = /^https:\/\//i.test(String(p.link || '')) ? clean_(p.link, 300) : '';
    const exp = /^\d{4}-\d{2}-\d{2}$/.test(String(p.expires || '')) ? String(p.expires) : '';
    tab_('Notices').appendRow([stamp_(), clean_(p.title, 150), clean_(p.category, 40), clean_(p.body, 1500), link, exp, 'Yes']);
    return json_({ ok: true });
  }
  if (p.action === 'admin_tab_set') {   // Notices / Jobs / MentorRequests status
    if (['Notices', 'Jobs', 'MentorRequests'].indexOf(p.tab) < 0 || ['Yes', 'No', 'Spam', 'Done'].indexOf(p.status) < 0) return json_({ ok: false, error: 'bad' });
    return json_({ ok: setTabStatus_(p.tab, p.id, p.status) });
  }
  if (p.action === 'admin_request') {   // approve or reject an update/removal request
    const rq = rowsOf_('Requests').find((x) => x.Timestamp === String(p.id));
    if (!rq) return json_({ ok: false, error: 'Not found' });
    if (p.decision === 'approve') {
      let row = 0;
      for (let i = 1; i < values.length; i++) if (tsId_(values[i][0]) === rq['Member ID']) row = i + 1;
      if (!row) return json_({ ok: false, error: 'member gone' });
      const put = (name, v) => sh.getRange(row, col(name) + 1).setValue(v);
      if (rq.Type === 'Remove') { put('Approved', 'Removed'); put('Show in Directory', 'No'); }
      else {
        const ch = JSON.parse(rq.Changes || '{}');
        const map = { jobtitle: 'Job Title', org: 'Organisation', sector: 'Sector', city: 'City', country: 'Country', linkedin: 'LinkedIn',
          directory: 'Show in Directory', photo_show: 'Show Photo', mentor_list: 'Mentor Listing' };
        Object.keys(ch).forEach((k) => { if (map[k]) put(map[k], clean_(ch[k], 200)); });
        if (rq.Photo) { put('Photo', rq.Photo); if (!ch.photo_show) put('Show Photo', 'Yes'); }
      }
    }
    tab_('Requests').getRange(rq._row, TABS.Requests.indexOf('Status') + 1).setValue(p.decision === 'approve' ? 'Yes' : 'Rejected');
    return json_({ ok: true });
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
    const em = norm_(r[col('Email')]), roll = norm_(r[col('Roll No')]), ph = phoneKey_(r[col('Phone')]);
    for (let j = 1; j < values.length; j++) {
      const o2 = values[j];
      if (j === i || !o2[col('Full Name')] || o2[col('Approved')] === 'Removed') continue;
      if ((em && norm_(o2[col('Email')]) === em) || (roll && norm_(o2[col('Roll No')]) === roll) || (ph && phoneKey_(o2[col('Phone')]) === ph))
        dups.push(String(o2[col('Full Name')]) + ' (' + (o2[col('Approved')] === 'Yes' ? 'approved' : o2[col('Approved')] === 'Spam' ? 'spam' : 'provisional') + ', ' + (o2[0] instanceof Date ? Utilities.formatDate(o2[0], 'Asia/Karachi', 'dd MMM') : '') + ')');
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
  const curOf = {};
  for (let i = 1; i < values.length; i++) curOf[tsId_(values[i][0])] = values[i];
  const reqs = rowsOf_('Requests').reverse().map((x) => {
    const cur = curOf[x['Member ID']];
    return { id: x.Timestamp, when: when_(x.Timestamp), name: x.Name, email: x.Email, type: x.Type, changes: x.Type === 'Update' ? JSON.parse(x.Changes || '{}') : {},
      reason: x.Type === 'Remove' ? x.Changes : '', hasPhoto: !!x.Photo, photo: x.Photo, status: x.Status,
      current: cur ? { jobtitle: String(cur[col('Job Title')]), org: String(cur[col('Organisation')]), sector: String(cur[col('Sector')]), city: String(cur[col('City')]),
        country: String(cur[col('Country')]), linkedin: String(cur[col('LinkedIn')]), directory: String(cur[col('Show in Directory')]),
        photo_show: String(cur[col('Show Photo')]), mentor_list: String(cur[col('Mentor Listing')]) } : null };
  });
  const plain = (name) => rowsOf_(name).reverse().map((x) => { const o = {}; Object.keys(x).forEach((k) => { if (k !== '_row') o[k] = String(x[k]); }); o.when = when_(x.Timestamp); return o; });
  return json_({ ok: true, rows: rows.reverse(), messages: msgs, requests: reqs, notices: plain('Notices'), jobs: plain('Jobs'), mreqs: plain('MentorRequests') });
}
