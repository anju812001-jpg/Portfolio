# HR Admin Dashboard – Employee Data, Onboarding, Absences and Payroll Prep

**Area:** HR administration · **Tools:** Excel (INDEX/MATCH, COUNTIFS, SUMIFS, NETWORKDAYS, EDATE, data validation, conditional formatting, charts), Python (pandas, openpyxl, matplotlib) · **Data:** fictional company, simulated data, real German legal values for 2026

## Business case
"Spreeloop GmbH" is a fictional software start-up in Berlin with about 50 people: full-time and part-time staff, working students and mini-jobbers. HR administration is done in scattered lists, and things get forgotten: a missing tax ID stops payroll, a sick note is never collected, a working student works too many hours.

The HR team asks for **one workbook** that:
1. keeps clean employee master data,
2. makes sure every onboarding and offboarding step is done,
3. tracks sick days and holidays,
4. prepares the monthly data for the payroll provider and catches errors before the cut-off,
5. shows the HR KPIs management asks for: headcount, turnover, sick rate, time to hire.

## Deliverable
[`hr_admin_dashboard.xlsx`](hr_admin_dashboard.xlsx), built by [`build_hr.py`](build_hr.py). Yellow cells are inputs; everything else is a live formula, so the workbook keeps working when you add a new employee or absence.

| Sheet | What it does |
|---|---|
| Dashboard | 10 key figures and an **action list** of what HR must fix now, with charts |
| How to use | Step-by-step guide and colour code |
| Settings & rules | Report date, minimum wage, Minijob limit, 20-hour rule, holiday policy, Berlin public holidays |
| Employees | Master data for 58 contracts: status, tenure, probation end, document checklist, automatic compliance checks |
| Onboarding | 14-step checklist per new hire (before day 1 → probation review), due dates, % done, overdue tasks |
| Offboarding | 9-step checklist per leaver: access, equipment, final pay, exit interview, reference letter |
| Absences | 306 sick days, child-sick days, holidays and unpaid leave; working days without weekends and Berlin holidays; sick-note check |
| Holiday balance | Entitlement pro rata by days per week and months employed, days taken, days left, carry-over warning |
| Payroll prep | December data for payroll: salary or hours × rate, pro rata for joiners/leavers, unpaid leave, and checks |
| Recruiting | 18 hires: time to hire, time to start, source, applicants, time to hire by source |
| Monthly KPIs | Headcount, FTE, hires, leavers, turnover, sick rate and holiday days per month; headcount by department and contract |

## Automatic checks
These are the mistakes that cost real money or break the law if HR admin misses them:

| Check | Rule used |
|---|---|
| Working student over 20 hours a week | Werkstudent status (no health and unemployment insurance) only holds for up to 20 h/week during the semester |
| Mini-jobber over the earnings limit | **603 € a month in 2026** (633 € from January 2027) |
| Hourly rate below minimum wage | **13.90 € in 2026** (14.60 € from January 2027) |
| Missing contract, tax ID, social security no., health insurance or enrolment certificate | Payroll cannot run without them |
| Sick for more than 3 calendar days without a sick note | Certificate needed from day 4 (§5 EFZG), retrieved as eAU |
| Probation ending within 60 days | Manager must hold the review in time |
| Holiday left at year end | Remind employees before leave expires |

## Key results (31 Dec 2026)
| KPI | Value |
|---|---|
| Headcount | 47 (+4 starting in January 2027) |
| FTE | 40.6 |
| Hires / leavers in 2026 | 14 / 8 |
| Turnover rate | 17.6% |
| Sick rate (incl. child sick days) | 4.8% |
| Average time to hire | 48 days |
| December gross payroll | 181,191 € |

**Action list the dashboard found:**
- 4 employees with missing documents (one Tax ID, one social security number, one unsigned contract, one missing enrolment certificate)
- 4 payroll checks to clear before cut-off, including a mini-jobber at **638 € in December, over the 603 € limit**, and a working student averaging **more than 20 hours a week**
- 6 overdue onboarding tasks for the January starters
- 1 sick note (eAU) to chase
- 4 probation reviews due in the next 60 days
- 13 employees who should plan their remaining holiday

![Headcount](charts/1_headcount.png)
![Sick rate](charts/2_sick_rate.png)
![Headcount by department](charts/3_headcount_by_department.png)
![Time to hire](charts/4_time_to_hire.png)

## Recommendations for HR
- Collect all documents **before day 1** and block payroll entry until the checklist is complete.
- Check working-student hours every month, not only at year end, and warn managers early.
- Before December, check mini-jobbers' extra shifts against the monthly limit.
- Sick rate is highest in December and January: plan cover for customer-facing teams in winter.
- Agency hires were fastest (29 days) and LinkedIn hires slowest (59 days): keep agencies for urgent roles only, because they cost a fee.

## Method notes
- Headcount = everyone under contract on the last day of the month. Turnover = leavers ÷ average headcount.
- Sick rate = sick working days ÷ planned working days (weighted by each person's days per week).
- Holiday entitlement = 28 days × days per week ÷ 5, pro rata per month employed. In real life the full entitlement applies after the 6-month waiting period (BUrlG); this is simplified.
- Payroll prep stops at gross pay. Tax and social security are calculated by the payroll provider.
- All names, people and numbers are invented. Legal values are real German figures for 2026, listed with sources on the Settings sheet.

Run it: `pip install pandas matplotlib openpyxl python-dateutil` then `python build_hr.py`

## What I learned
I learned that HR admin is mostly about details. One missing tax ID or one unsigned contract can stop a person's pay, so the checklist matters more than the dashboard. I also learned the German rules that come up every day: the Minijob limit, the 20-hour rule for working students and when a sick note is needed. The part I liked most was building checks that find mistakes on their own, because then HR can fix them before the payroll cut-off instead of after.

Built with help from Claude (AI assistant) for code and structure; checks and results reviewed and explained by me.
