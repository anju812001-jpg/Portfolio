/**
 * Logic.gs – pure rules for the rider onboarding tracker.
 *
 * Nothing in this file touches Google Sheets, Gmail or the internet, so the
 * same rules can be tested outside Google (see ../test/test_logic.js).
 * Code.gs reads the sheet, calls these functions and writes the results back.
 */

/** Funnel stages in order. Rejected / Withdrawn are exits, not stages. */
var STAGES = [
  'Applied',
  'Screened',
  'Documents complete',
  'Contract signed',
  'Partner account active',
  'First shift booked',
  'Active'
];
var EXIT_STATUSES = ['Rejected', 'Withdrawn'];

/** Default rules. Code.gs overrides them with the values on the Settings sheet. */
var DEFAULT_RULES = {
  followUpDays: 3,          // no contact for more than 3 days -> follow up
  stuckDays: 7,             // more than 7 days in the same stage -> stuck
  partnerChaseDays: 5,      // partner account pending for more than 5 days -> chase partner
  permitWarningDays: 60,    // residence permit ends within 60 days -> warn
  studentMaxHours: 20       // student permit: max 20 h/week during the semester
};

var DAY_MS = 24 * 60 * 60 * 1000;

function daysBetween_(from, to) {
  if (!from || !to) return null;
  var a = Date.UTC(from.getFullYear(), from.getMonth(), from.getDate());
  var b = Date.UTC(to.getFullYear(), to.getMonth(), to.getDate());
  return Math.round((b - a) / DAY_MS);
}

function isYes_(value) {
  return String(value || '').trim().toLowerCase() === 'yes';
}

function stageIndex(stage) {
  return STAGES.indexOf(String(stage || '').trim());
}

/**
 * Which documents are still missing for one applicant.
 * EU/EEA/Swiss citizens need no work permit; everyone else needs a residence
 * permit that allows work ("Residence permit" or "Student permit").
 */
function missingDocuments(r) {
  var missing = [];
  if (!isYes_(r.idChecked)) missing.push('ID / passport check');
  var permit = String(r.permitType || '').trim();
  if (permit !== 'EU citizen') {
    if (permit === '' || permit === 'Not provided') missing.push('Right-to-work document');
    else if (!r.permitValidUntil) missing.push('Permit end date');
  }
  if (!isYes_(r.taxId)) missing.push('Tax ID');
  if (!isYes_(r.socialSecurity)) missing.push('Social security number');
  if (!isYes_(r.healthInsurance)) missing.push('Health insurance');
  if (!isYes_(r.bankDetails)) missing.push('Bank details (IBAN)');
  return missing;
}

/**
 * All checks for one applicant on the report date.
 * Returns {missing, flags, priority, nextAction, daysInStage, daysSinceContact}.
 * priority: 1 = blocker (fix today), 2 = action needed, 3 = on track.
 */
function checkApplicant(r, today, rules) {
  rules = rules || DEFAULT_RULES;
  var out = {
    missing: [],
    flags: [],
    priority: 3,
    nextAction: 'On track',
    daysInStage: daysBetween_(r.stageSince, today),
    daysSinceContact: daysBetween_(r.lastContact, today)
  };
  var status = String(r.stage || '').trim();
  if (EXIT_STATUSES.indexOf(status) >= 0) {
    out.nextAction = 'Closed (' + status + ')';
    out.priority = 4;
    return out;
  }
  var idx = stageIndex(status);
  var blockers = [];
  var actions = [];

  out.missing = missingDocuments(r);
  // Missing documents only block once the applicant has passed screening.
  if (idx >= stageIndex('Documents complete') && out.missing.length) {
    blockers.push('Stage says documents complete but missing: ' + out.missing.join(', '));
  } else if (idx === stageIndex('Screened') && out.missing.length) {
    actions.push('Request documents: ' + out.missing.join(', '));
  }

  // Right-to-work rules (non-EU applicants).
  var permit = String(r.permitType || '').trim();
  if (permit !== 'EU citizen' && r.permitValidUntil) {
    var left = daysBetween_(today, r.permitValidUntil);
    if (left < 0) blockers.push('Residence permit expired ' + (-left) + ' days ago – no shifts allowed');
    else if (left <= rules.permitWarningDays) actions.push('Permit ends in ' + left + ' days – ask for renewal proof');
  }
  if (permit === 'Student permit' && Number(r.contractHours) > rules.studentMaxHours) {
    blockers.push('Student permit: contract has ' + r.contractHours + ' h/week, max ' + rules.studentMaxHours + ' h in semester');
  }

  // Partner app account.
  if (idx === stageIndex('Contract signed') && out.daysInStage > rules.partnerChaseDays) {
    actions.push('Partner account pending ' + out.daysInStage + ' days – chase partner');
  }

  // First shift readiness.
  if (idx === stageIndex('First shift booked')) {
    var notReady = [];
    if (!isYes_(r.bikeReady)) notReady.push('bike');
    if (!isYes_(r.gearReady)) notReady.push('gear');
    if (notReady.length) {
      var shiftIn = daysBetween_(today, r.firstShift);
      var msg = 'Not shift ready (' + notReady.join(' + ') + ')';
      if (shiftIn !== null && shiftIn <= 2) blockers.push(msg + ' – shift in ' + shiftIn + ' days');
      else actions.push(msg);
    }
  }

  // Follow-ups and stuck applicants.
  if (idx >= 0 && idx < stageIndex('Active')) {
    if (out.daysSinceContact !== null && out.daysSinceContact > rules.followUpDays) {
      actions.push('No contact for ' + out.daysSinceContact + ' days – follow up');
    }
    // Contract signed has its own partner rule; First shift booked waits for a date.
    var ownRule = idx === stageIndex('Contract signed') || idx === stageIndex('First shift booked');
    if (!ownRule && out.daysInStage !== null && out.daysInStage > rules.stuckDays) {
      actions.push('Stuck in "' + status + '" for ' + out.daysInStage + ' days');
    }
  }

  out.flags = blockers.concat(actions);
  if (blockers.length) { out.priority = 1; out.nextAction = blockers[0]; }
  else if (actions.length) { out.priority = 2; out.nextAction = actions[0]; }
  return out;
}

/**
 * Funnel: how many applicants reached each stage (people who left after a
 * stage are counted up to their last stage) and the drop-off between stages.
 */
function funnelSummary(rows) {
  var reached = STAGES.map(function () { return 0; });
  rows.forEach(function (r) {
    var status = String(r.stage || '').trim();
    var idx = stageIndex(status);
    if (idx < 0 && EXIT_STATUSES.indexOf(status) >= 0) idx = stageIndex(r.lastStage);
    for (var i = 0; i <= idx; i++) reached[i]++;
  });
  return STAGES.map(function (stage, i) {
    var prev = i === 0 ? reached[0] : reached[i - 1];
    return {
      stage: stage,
      reached: reached[i],
      conversionFromPrevious: prev ? reached[i] / prev : 0,
      conversionFromApplied: reached[0] ? reached[i] / reached[0] : 0,
      dropOff: i === 0 ? 0 : prev - reached[i]
    };
  });
}

/** Short, friendly reminder email listing what an applicant still has to send. */
function reminderEmail(r, missing, recruiterName) {
  var first = String(r.name || '').split(' ')[0] || 'there';
  var lines = [
    'Hi ' + first + ',',
    '',
    'thanks again for applying to ride with us in ' + r.city + '! To finish your onboarding we still need:',
    ''
  ];
  missing.forEach(function (m) { lines.push('- ' + m); });
  lines.push('');
  lines.push('You can upload them in the applicant portal or reply to this email with a photo or scan.');
  lines.push('If anything is unclear (for example which permit counts), just reply and I will help.');
  lines.push('');
  lines.push('Best,');
  lines.push(recruiterName || 'Rider Recruiting Team');
  return {
    subject: 'Your rider onboarding: ' + missing.length + ' document' + (missing.length === 1 ? '' : 's') + ' missing',
    body: lines.join('\n')
  };
}

/**
 * Validates a new applicant sent to the webhook (for example from a job board
 * or a landing-page form). Returns {ok, errors, row}.
 */
function validateWebhookApplicant(payload) {
  var errors = [];
  if (!payload || typeof payload !== 'object') return { ok: false, errors: ['Body must be JSON'], row: null };
  ['name', 'email', 'city'].forEach(function (f) {
    if (!payload[f] || !String(payload[f]).trim()) errors.push('Missing field: ' + f);
  });
  if (payload.email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(payload.email))) errors.push('Email looks wrong');
  if (errors.length) return { ok: false, errors: errors, row: null };
  return {
    ok: true,
    errors: [],
    row: {
      name: String(payload.name).trim(),
      email: String(payload.email).trim().toLowerCase(),
      phone: String(payload.phone || '').trim(),
      city: String(payload.city).trim(),
      source: String(payload.source || 'Webhook').trim(),
      language: String(payload.language || '').trim()
    }
  };
}

// Lets Node load this file for tests; ignored inside Apps Script.
if (typeof module !== 'undefined') {
  module.exports = {
    STAGES: STAGES, DEFAULT_RULES: DEFAULT_RULES, missingDocuments: missingDocuments,
    checkApplicant: checkApplicant, funnelSummary: funnelSummary,
    reminderEmail: reminderEmail, validateWebhookApplicant: validateWebhookApplicant
  };
}
