/**
 * BZU EnviroConnect – Alumni Network of the Department of Environmental Sciences, BZU Multan
 * Google Apps Script backend: receives registrations from the website
 * and serves the public (verified) alumni directory.
 *
 * Setup: see README.md. Run setup() once, then Deploy > New deployment > Web app.
 */

const SHEET_NAME = 'Alumni';
const NOTIFY_EMAIL = 'drdawood@bzu.edu.pk';      // optional: your email to get a notice for each new registration
const AUTO_APPROVE = false;   // keep false: every entry stays PROVISIONAL until the admin approves it

const HEADERS = [
  'Timestamp', 'Full Name', 'Gender', 'Email', 'Phone', 'City', 'Country',
  'BS Session', 'MS/M.Phil. Session', 'PhD Admission', 'Roll No', 'Supervisor',
  'Job Title', 'Organisation', 'Sector', 'LinkedIn',
  'Involvement', 'Message', 'Show in Directory', 'Consent', 'Approved'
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
  if (p.website) return json_({ ok: true });                       // spam bot (honeypot)
  const required = ['name', 'email', 'city', 'country', 'sector'];
  for (const k of required) if (!String(p[k] || '').trim()) return json_({ ok: false, error: 'Missing ' + k });
  if (p.consent !== 'Yes') return json_({ ok: false, error: 'Consent required' });
  const okSession = (v, re) => !v || re.test(v) || v === 'Other / not listed';
  if (!p.bs && !p.ms && !p.phd) return json_({ ok: false, error: 'No degree selected' });
  if (!okSession(p.bs, /^\d{4}-\d{2}$/) || !okSession(p.ms, /^\d{4}-\d{2}$/) || !okSession(p.phd, /^Admitted \d{4}$/))
    return json_({ ok: false, error: 'Bad session' });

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
      AUTO_APPROVE ? 'Yes' : 'No'
    ]);
  } finally {
    lock.releaseLock();
  }

  if (NOTIFY_EMAIL) {
    try {
      MailApp.sendEmail(NOTIFY_EMAIL, 'BZU EnviroConnect – new registration: ' + clean_(p.name, 100),
        clean_(p.name, 100) + '\n' + [p.bs && 'BS ' + p.bs, p.ms && 'MS/M.Phil. ' + p.ms, p.phd && 'PhD ' + p.phd].filter(String).join(' | ') + '\n' +
        [p.jobtitle, p.org].filter(String).join(', ') + '\n' + p.city + ', ' + p.country +
        '\nInvolvement: ' + (p.engage || '-') + '\n\nStatus: PROVISIONAL. Open the sheet and use Alumni Admin > Approve selected rows to make it public.');
    } catch (err) {}
  }
  return json_({ ok: true });
}

/** Public directory: only verified entries that agreed to be listed; no email/phone ever. */
function doGet(e) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const values = sh.getDataRange().getValues();
  const h = values.shift();
  const col = (name) => h.indexOf(name);
  const alumni = [];
  let total = 0;
  values.forEach((r) => {
    if (r[col('Approved')] === 'Spam') return;
    total++;
    if (r[col('Approved')] !== 'Yes' || r[col('Show in Directory')] !== 'Yes') return;
    alumni.push({
      name: String(r[col('Full Name')]),
      bs: String(r[col('BS Session')] || ''),
      ms: String(r[col('MS/M.Phil. Session')] || ''),
      phd: String(r[col('PhD Admission')] || ''),
      jobtitle: String(r[col('Job Title')]),
      org: String(r[col('Organisation')]),
      sector: String(r[col('Sector')]),
      city: String(r[col('City')]),
      country: String(r[col('Country')]),
      linkedin: String(r[col('LinkedIn')])
    });
  });
  return json_({ ok: true, total: total, alumni: alumni });
}
