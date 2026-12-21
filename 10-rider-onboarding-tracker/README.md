# Rider Onboarding Tracker – Google Sheets + Apps Script Automation

**Area:** Recruiting operations · onboarding · **Tools:** Google Sheets, Google Apps Script (JavaScript), Gmail drafts, time-based and onEdit triggers, webhook (web app `doPost`), Node.js tests, Python (openpyxl, matplotlib) · **Data:** 120 fictional applicants, report date 21 Dec 2026

## Business case
A quick-commerce company hires its own delivery riders in five German cities and is launching a new one. Recruiters track applicants in a shared Google Sheet, but things slip:
- applicants wait days for a reply and drop out,
- someone is marked "documents complete" while the tax ID is still missing,
- a rider on a **student permit** gets a 25-hour contract (the limit is 20 h/week during the semester),
- a residence permit expires and nobody notices,
- a new rider arrives for the first shift and there is no bike.

The team asks for a tracker that **checks every applicant automatically each morning**, tells each recruiter what to do first, shows where the hiring funnel loses people, and takes new applicants straight from a job board without copy and paste.

## Deliverable
| File | What it is |
|---|---|
| [`apps-script/Logic.gs`](apps-script/Logic.gs) | The rules: missing documents, right-to-work checks, follow-ups, stuck applicants, shift readiness, funnel maths, reminder text, webhook validation. No Google calls, so it can be tested |
| [`apps-script/Code.gs`](apps-script/Code.gs) | Connects the rules to the sheet: custom menu, colours rows by priority, builds the Funnel sheet, creates Gmail **drafts** (never sends on its own), daily 8:00 trigger, `onEdit` date stamps, `doPost` webhook with a secret token, a lock against double entries and a duplicate check |
| [`rider_onboarding_tracker.xlsx`](rider_onboarding_tracker.xlsx) | Ready to import into Google Sheets: Applicants, Action list, Funnel, Settings, Reminder drafts, How to use |
| [`test/test_logic.js`](test/test_logic.js) | 12 tests for the rules (`node test/test_logic.js`) |
| [`build_tracker.py`](build_tracker.py) | Makes the sample data, runs the Apps Script rules on it with Node, builds the workbook and charts |

### How the automation works
```
Job board / form ──POST JSON──▶ doPost webhook ──▶ new row "Applied" (token check, duplicate check)
Recruiter changes Stage ──────▶ onEdit ──────────▶ stamps "Stage since" + "Last contact"
Every day 08:00 ──────────────▶ dailyRun ────────▶ Run checks (priority, next action, colours) + Update funnel
Menu "Create reminder drafts" ▶ Gmail drafts for applicants with missing documents (recruiter checks and sends)
```

## Checks the script runs
| Check | Rule | Priority |
|---|---|---|
| Right-to-work | EU citizens need no permit; everyone else needs a residence or student permit with an end date | Action |
| Permit expired | No shifts allowed until a new permit is shown | **Blocker** |
| Permit ends soon | Ends within 60 days: ask for proof of renewal | Action |
| Student permit hours | Contract over 20 h/week during the semester (§16b AufenthG) | **Blocker** |
| Documents | ID check, tax ID, social security number, health insurance, IBAN. Missing after "Documents complete" = data error | Action / **Blocker** |
| Partner app account | Pending more than 5 days after the contract: chase the partner | Action |
| First shift readiness | Bike or gear not ready; blocker if the shift is within 2 days | Action / **Blocker** |
| Follow-up | No contact for more than 3 days | Action |
| Stuck | More than 7 days in the same stage | Action |

All limits sit on the **Settings** sheet, so the team can change them without touching code.

## Key results (sample data, 21 Dec 2026)
| KPI | Value |
|---|---|
| Applicants | 120 |
| Active riders | 31 (26% of applicants) |
| Blockers to fix today | 17 |
| Other actions | 51 |
| On track | 33 |
| Closed (rejected / withdrawn) | 19 |
| Reminder drafts created | 19 |

![Funnel](charts/1_funnel.png)

**The biggest leak is document collection:** 28 of 105 screened applicants (27%) never got their documents complete. The second is the partner app account (18 lost between contract and an active account).

![Flags](charts/2_flags.png)

The check also found mistakes a busy team would miss: 10 applicants marked "documents complete" with a document still missing, 4 student-permit riders with contracts over 20 hours and 3 expired permits.

![Languages](charts/3_languages.png)

## Recommendations
- **Send the document reminder on the same day as screening**, with a simple list of what counts as a right-to-work document. This attacks the biggest drop-off.
- **Lock the stage:** only allow "Documents complete" when the Missing documents column is empty (data validation or a script check).
- **Check permit end dates monthly** and block shift planning for expired permits.
- **Chase the partner after 5 days**, not when the rider complains; track partner turnaround as a KPI.
- **Support applicants in their own language:** many applicants prefer Hindi, Urdu, Arabic or Turkish. A short FAQ in the top languages would cut back-and-forth.

## Set it up in Google Sheets
1. Open Google Sheets → File → Import → upload `rider_onboarding_tracker.xlsx` → Replace spreadsheet.
2. Extensions → Apps Script → create `Logic.gs` and `Code.gs` with the code from `apps-script/` → Save → reload the sheet.
3. Use the new **Rider onboarding** menu. Run **Install daily trigger** once.
4. Webhook (optional): Project Settings → Script Properties → add `WEBHOOK_TOKEN`. Deploy → New deployment → Web app. Then test it:
```bash
curl -L -X POST "<web app URL>" -H "Content-Type: application/json" \
  -d '{"token":"<your token>","name":"Aisha M.","email":"aisha@example.com","city":"Berlin","source":"Job board","language":"Hindi"}'
```

Run locally: `node test/test_logic.js` and `python build_tracker.py` (needs Node.js and `pip install openpyxl matplotlib`).

## Method notes
- The same `Logic.gs` file runs in Apps Script and in Node.js (the tests load it directly), so the numbers in this README come from the real script rules.
- The funnel counts how far each applicant got. Rejected and withdrawn applicants count up to their last stage.
- Reminder emails are created as **drafts** on purpose: a recruiter checks each one before it goes out.
- All names, emails and numbers are invented. The 20-hour student rule is real German law; the other limits are example team rules.

## What I learned
I learned that most hiring problems are not about finding people but about losing them between steps, especially while waiting for documents. Writing the rules made me think like a recruiter: what blocks a first shift today, and what can wait until tomorrow? I also know these document rules from my own life, because as an international student I went through the residence permit process myself. Apps Script was new for me. The part I liked most was the webhook and the daily trigger, because the sheet now updates itself instead of someone copying data every morning.

Built with help from Claude (AI assistant) for code and structure; rules, checks and results reviewed and explained by me.
