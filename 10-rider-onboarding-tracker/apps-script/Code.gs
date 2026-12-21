/**
 * Code.gs – connects the rules in Logic.gs to the Google Sheet.
 *
 * Menu "Rider onboarding":
 *   Run checks            -> fills Missing documents, Days in stage, Priority, Next action
 *   Update funnel         -> rebuilds the Funnel sheet (reached, conversion, drop-off)
 *   Create reminder drafts -> one Gmail DRAFT per applicant with missing documents
 *   Install daily trigger -> runs checks + funnel every morning at 8:00
 * Automations:
 *   onEdit  -> when Stage changes, stamps "Stage since" and "Last contact" with today
 *   doPost  -> webhook: a job board or form can POST a new applicant as JSON
 */

var SHEET_APPLICANTS = 'Applicants';
var SHEET_FUNNEL = 'Funnel';
var SHEET_SETTINGS = 'Settings';

var COLOR = { 1: '#f4c7c3', 2: '#fce8b2', 3: '#d9ead3', 4: '#eeeeee' };

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Rider onboarding')
    .addItem('Run checks', 'runChecks')
    .addItem('Update funnel', 'updateFunnel')
    .addItem('Create reminder drafts', 'createReminderDrafts')
    .addSeparator()
    .addItem('Install daily trigger (8:00)', 'installDailyTrigger')
    .addToUi();
}

/** Reads the Settings sheet (column A = rule key, column B = value). */
function getRules_() {
  var rules = {};
  Object.keys(DEFAULT_RULES).forEach(function (k) { rules[k] = DEFAULT_RULES[k]; });
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET_SETTINGS);
  if (!sh) return rules;
  sh.getDataRange().getValues().forEach(function (row) {
    if (row[0] in rules && row[1] !== '') rules[row[0]] = Number(row[1]);
  });
  return rules;
}

/** Turns the Applicants sheet into objects keyed by header name. */
function readApplicants_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET_APPLICANTS);
  var values = sh.getDataRange().getValues();
  var headers = values.shift();
  var col = {};
  headers.forEach(function (h, i) { col[h] = i; });
  var rows = values.filter(function (v) { return v[col['ID']] !== ''; }).map(function (v) {
    return {
      id: v[col['ID']], name: v[col['Name']], email: v[col['Email']], city: v[col['City']],
      stage: v[col['Stage']], stageSince: v[col['Stage since']] || null, lastStage: v[col['Last stage']],
      lastContact: v[col['Last contact']] || null, permitType: v[col['Permit type']],
      permitValidUntil: v[col['Permit valid until']] || null, contractHours: v[col['Contract hours/week']],
      idChecked: v[col['ID checked']], taxId: v[col['Tax ID']], socialSecurity: v[col['Social security no.']],
      healthInsurance: v[col['Health insurance']], bankDetails: v[col['Bank details']],
      bikeReady: v[col['Bike ready']], gearReady: v[col['Gear ready']], firstShift: v[col['First shift']] || null
    };
  });
  return { sheet: sh, headers: headers, col: col, rows: rows };
}

function runChecks() {
  var data = readApplicants_();
  var today = new Date();
  var rules = getRules_();
  var outCols = ['Missing documents', 'Days in stage', 'Days since contact', 'Priority', 'Next action'];
  var out = data.rows.map(function (r) {
    var c = checkApplicant(r, today, rules);
    return [c.missing.join(', '), c.daysInStage, c.daysSinceContact, c.priority, c.nextAction];
  });
  if (!out.length) return;
  var firstCol = data.col[outCols[0]] + 1;
  data.sheet.getRange(2, firstCol, out.length, outCols.length).setValues(out);
  // Colour each row by priority so the team sees blockers first.
  var colors = out.map(function (o) {
    return data.headers.map(function () { return COLOR[o[3]] || null; });
  });
  data.sheet.getRange(2, 1, out.length, data.headers.length).setBackgrounds(colors);
  SpreadsheetApp.getActive().toast(
    out.filter(function (o) { return o[3] === 1; }).length + ' blockers, ' +
    out.filter(function (o) { return o[3] === 2; }).length + ' actions', 'Checks done', 5);
}

function updateFunnel() {
  var data = readApplicants_();
  var funnel = funnelSummary(data.rows);
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(SHEET_FUNNEL) || ss.insertSheet(SHEET_FUNNEL);
  sh.clearContents();
  var table = [['Stage', 'Reached', 'Conversion from previous', 'Conversion from applied', 'Drop-off']];
  funnel.forEach(function (f) {
    table.push([f.stage, f.reached, f.conversionFromPrevious, f.conversionFromApplied, f.dropOff]);
  });
  sh.getRange(1, 1, table.length, 5).setValues(table);
  sh.getRange(2, 3, funnel.length, 2).setNumberFormat('0%');
  sh.getRange(table.length + 2, 1).setValue('Updated ' + new Date().toLocaleString());
}

/**
 * Creates Gmail drafts (not sent!) so a recruiter can check each one and press Send.
 * Only for applicants in "Screened" with documents missing and no contact today.
 */
function createReminderDrafts() {
  var data = readApplicants_();
  var today = new Date();
  var rules = getRules_();
  var count = 0;
  data.rows.forEach(function (r) {
    if (String(r.stage).trim() !== 'Screened' || !r.email) return;
    var c = checkApplicant(r, today, rules);
    if (!c.missing.length || c.daysSinceContact === 0) return;
    var mail = reminderEmail(r, c.missing, 'Rider Recruiting Team');
    GmailApp.createDraft(r.email, mail.subject, mail.body);
    count++;
  });
  SpreadsheetApp.getActive().toast(count + ' drafts created in Gmail', 'Reminders', 5);
}

function installDailyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'dailyRun') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyRun').timeBased().everyDays(1).atHour(8).create();
}

function dailyRun() {
  runChecks();
  updateFunnel();
}

/** Simple trigger: when someone changes Stage, stamp today's date. */
function onEdit(e) {
  var sh = e.range.getSheet();
  if (sh.getName() !== SHEET_APPLICANTS || e.range.getRow() < 2) return;
  var headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var stageCol = headers.indexOf('Stage') + 1;
  if (e.range.getColumn() !== stageCol) return;
  var today = new Date();
  var row = e.range.getRow();
  if (EXIT_STATUSES.indexOf(String(e.value)) >= 0 && e.oldValue) {
    sh.getRange(row, headers.indexOf('Last stage') + 1).setValue(e.oldValue);
  }
  sh.getRange(row, headers.indexOf('Stage since') + 1).setValue(today);
  sh.getRange(row, headers.indexOf('Last contact') + 1).setValue(today);
}

/**
 * Webhook. Deploy as web app, then POST JSON like
 * {"token":"...","name":"Ravi K.","email":"ravi@example.com","city":"Berlin","source":"Job board"}
 * The token must match the Script Property WEBHOOK_TOKEN.
 */
function doPost(e) {
  var payload;
  try { payload = JSON.parse(e.postData.contents); } catch (err) { payload = null; }
  var token = PropertiesService.getScriptProperties().getProperty('WEBHOOK_TOKEN');
  if (!payload || !token || payload.token !== token) return json_({ ok: false, errors: ['Unauthorised'] });
  var check = validateWebhookApplicant(payload);
  if (!check.ok) return json_(check);

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var data = readApplicants_();
    var dup = data.rows.some(function (r) { return String(r.email).toLowerCase() === check.row.email; });
    if (dup) return json_({ ok: false, errors: ['Applicant already exists'] });
    var id = 'R' + String(data.rows.length + 1).padStart(4, '0');
    var today = new Date();
    var newRow = data.headers.map(function () { return ''; });
    var set = function (h, v) { newRow[data.col[h]] = v; };
    set('ID', id); set('Name', check.row.name); set('Email', check.row.email); set('Phone', check.row.phone);
    set('City', check.row.city); set('Source', check.row.source); set('Language', check.row.language);
    set('Applied on', today); set('Stage', 'Applied'); set('Stage since', today);
    data.sheet.appendRow(newRow);
    return json_({ ok: true, id: id });
  } finally {
    lock.releaseLock();
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
