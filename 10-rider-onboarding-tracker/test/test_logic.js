// Unit tests for the rules in Logic.gs. Run: node test/test_logic.js
const assert = require('assert');
const path = require('path');
const L = require(path.join(__dirname, 'load_logic.js'));

const today = new Date(2026, 11, 21);
const d = (s) => new Date(s + 'T00:00:00');
const base = {
  name: 'Test Rider', city: 'Berlin', stage: 'Screened', stageSince: d('2026-12-20'),
  lastContact: d('2026-12-20'), permitType: 'EU citizen', permitValidUntil: null, contractHours: 20,
  idChecked: 'Yes', taxId: 'Yes', socialSecurity: 'Yes', healthInsurance: 'Yes', bankDetails: 'Yes',
  bikeReady: 'No', gearReady: 'No', firstShift: null
};
const rider = (over) => Object.assign({}, base, over);
let passed = 0;
const test = (name, fn) => { fn(); passed++; console.log('ok -', name); };

test('complete EU applicant is on track', () => {
  const c = L.checkApplicant(rider({}), today);
  assert.strictEqual(c.priority, 3);
  assert.deepStrictEqual(c.missing, []);
});

test('non-EU applicant without permit needs a right-to-work document', () => {
  const c = L.checkApplicant(rider({ permitType: 'Not provided', taxId: 'No' }), today);
  assert.deepStrictEqual(c.missing, ['Right-to-work document', 'Tax ID']);
  assert.strictEqual(c.priority, 2);
  assert.ok(c.nextAction.startsWith('Request documents'));
});

test('missing documents after "Documents complete" is a blocker', () => {
  const c = L.checkApplicant(rider({ stage: 'Contract signed', bankDetails: 'No' }), today);
  assert.strictEqual(c.priority, 1);
});

test('expired residence permit blocks shifts', () => {
  const c = L.checkApplicant(rider({ stage: 'Active', permitType: 'Residence permit', permitValidUntil: d('2026-12-01') }), today);
  assert.strictEqual(c.priority, 1);
  assert.ok(c.nextAction.includes('expired 20 days ago'));
});

test('permit ending within 60 days asks for renewal proof', () => {
  const c = L.checkApplicant(rider({ stage: 'Active', permitType: 'Residence permit', permitValidUntil: d('2027-01-30') }), today);
  assert.strictEqual(c.priority, 2);
  assert.ok(c.nextAction.includes('40 days'));
});

test('student permit over 20 h/week is a blocker', () => {
  const c = L.checkApplicant(rider({ stage: 'Contract signed', permitType: 'Student permit', permitValidUntil: d('2028-01-01'), contractHours: 25 }), today);
  assert.strictEqual(c.priority, 1);
  assert.ok(c.nextAction.includes('max 20 h'));
});

test('partner account pending more than 5 days is chased', () => {
  const c = L.checkApplicant(rider({ stage: 'Contract signed', stageSince: d('2026-12-14'), lastContact: d('2026-12-20') }), today);
  assert.ok(c.flags.some((f) => f.includes('chase partner')));
});

test('first shift in 1 day without bike is a blocker', () => {
  const c = L.checkApplicant(rider({ stage: 'First shift booked', firstShift: d('2026-12-22'), gearReady: 'Yes' }), today);
  assert.strictEqual(c.priority, 1);
  assert.ok(c.nextAction.includes('bike'));
});

test('no contact for 5 days asks for a follow-up', () => {
  const c = L.checkApplicant(rider({ lastContact: d('2026-12-16') }), today);
  assert.ok(c.flags.some((f) => f.includes('follow up')));
});

test('rejected applicants are closed and count in the funnel up to their last stage', () => {
  const rows = [
    rider({ stage: 'Active' }),
    rider({ stage: 'Rejected', lastStage: 'Screened' }),
    rider({ stage: 'Applied' })
  ];
  assert.strictEqual(L.checkApplicant(rows[1], today).priority, 4);
  const f = L.funnelSummary(rows);
  assert.strictEqual(f[0].reached, 3);
  assert.strictEqual(f[1].reached, 2);
  assert.strictEqual(f[6].reached, 1);
  assert.strictEqual(f[2].dropOff, 1);
});

test('reminder email lists each missing document', () => {
  const m = L.reminderEmail(rider({ name: 'Ravi K.' }), ['Tax ID', 'Health insurance']);
  assert.ok(m.body.startsWith('Hi Ravi,'));
  assert.ok(m.body.includes('- Tax ID') && m.body.includes('- Health insurance'));
  assert.strictEqual(m.subject, 'Your rider onboarding: 2 documents missing');
});

test('webhook validation rejects bad input and cleans good input', () => {
  assert.strictEqual(L.validateWebhookApplicant({ name: 'A', email: 'bad', city: 'Berlin' }).ok, false);
  const ok = L.validateWebhookApplicant({ name: ' Aisha M. ', email: 'AISHA@Example.com', city: 'Hamburg' });
  assert.strictEqual(ok.ok, true);
  assert.strictEqual(ok.row.email, 'aisha@example.com');
  assert.strictEqual(ok.row.source, 'Webhook');
});

console.log(`\n${passed} tests passed`);
