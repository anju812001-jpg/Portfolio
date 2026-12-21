// Runs the Apps Script rules (Logic.gs) on the sample data outside Google,
// exactly as runChecks() and updateFunnel() would on the report date.
// Usage: node test/run_checks.js   -> writes data/checked_applicants.json
const fs = require('fs');
const path = require('path');
const logic = require(path.join(__dirname, 'load_logic.js'));

const REPORT_DATE = new Date(2026, 11, 21); // 21 Dec 2026
const csvPath = path.join(__dirname, '..', 'data', 'applicants.csv');
const lines = fs.readFileSync(csvPath, 'utf8').trim().split(/\r?\n/);
const headers = lines.shift().split(',');
const toDate = (s) => (s ? new Date(s + 'T00:00:00') : null);

const raw = lines.map((l) => {
  const v = l.split(',');
  const o = {};
  headers.forEach((h, i) => { o[h] = v[i]; });
  return o;
});
const rows = raw.map((o) => ({
  id: o['ID'], name: o['Name'], email: o['Email'], city: o['City'], stage: o['Stage'],
  stageSince: toDate(o['Stage since']), lastStage: o['Last stage'], lastContact: toDate(o['Last contact']),
  permitType: o['Permit type'], permitValidUntil: toDate(o['Permit valid until']),
  contractHours: o['Contract hours/week'], idChecked: o['ID checked'], taxId: o['Tax ID'],
  socialSecurity: o['Social security no.'], healthInsurance: o['Health insurance'],
  bankDetails: o['Bank details'], bikeReady: o['Bike ready'], gearReady: o['Gear ready'],
  firstShift: toDate(o['First shift'])
}));

const checked = rows.map((r, i) => {
  const c = logic.checkApplicant(r, REPORT_DATE, logic.DEFAULT_RULES);
  return Object.assign({}, raw[i], {
    'Missing documents': c.missing.join('; '),
    'Days in stage': c.daysInStage,
    'Days since contact': c.daysSinceContact,
    'Priority': c.priority,
    'Next action': c.nextAction,
    'All flags': c.flags.join(' | ')
  });
});
const funnel = logic.funnelSummary(rows);
const drafts = rows
  .map((r, i) => ({ r, c: logic.checkApplicant(r, REPORT_DATE) }))
  .filter(({ r, c }) => r.stage === 'Screened' && c.missing.length && c.daysSinceContact !== 0)
  .map(({ r, c }) => Object.assign({ to: r.email }, logic.reminderEmail(r, c.missing)));

const out = path.join(__dirname, '..', 'data', 'checked_applicants.json');
fs.writeFileSync(out, JSON.stringify({ reportDate: '2026-12-21', applicants: checked, funnel, drafts }, null, 2));
const by = (p) => checked.filter((c) => c.Priority === p).length;
console.log(`checked ${checked.length}: blockers ${by(1)}, actions ${by(2)}, on track ${by(3)}, closed ${by(4)}; drafts ${drafts.length}`);
