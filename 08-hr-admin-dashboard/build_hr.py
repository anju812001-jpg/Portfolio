"""
HR admin dashboard for a fictional 50-person Berlin tech start-up ("Spreeloop GmbH"), year 2026.
Creates hr_admin_dashboard.xlsx (employee master data, onboarding/offboarding checklists,
absence log, holiday balances, payroll-data prep, recruiting, monthly KPIs, dashboard)
and the PNG charts in charts/.
All people and numbers are SIMULATED for practice. Legal values (minimum wage, Minijob limit,
Werkstudent 20-hour rule) are real German figures for 2026, see the "Settings & rules" sheet.
"""
from datetime import date, timedelta
from pathlib import Path
import numpy as np, pandas as pd
import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
from dateutil.easter import easter
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule, DataBarRule
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.properties import CalcProperties

HERE = Path(__file__).parent
(HERE / "charts").mkdir(exist_ok=True)
rng = np.random.default_rng(42)
YEAR = 2026
REPORT_DATE = date(2026, 12, 31)

# ---------------------------------------------------------------- styles
TEAL = "1F6F78"
hdr_font = Font(bold=True, color="FFFFFF"); hdr_fill = PatternFill("solid", fgColor=TEAL)
inp_fill = PatternFill("solid", fgColor="FFF4C2")      # yellow = input
red_fill = PatternFill("solid", fgColor="F8D7DA"); green_fill = PatternFill("solid", fgColor="D4EDDA")
amber_fill = PatternFill("solid", fgColor="FFE8B3")
thin = Border(bottom=Side(style="thin", color="DDDDDD"))
DATE = "DD.MM.YYYY"; EUR = '#,##0 "€"'; EUR2 = '#,##0.00 "€"'; PCT = "0.0%"

def header(ws, row, cols, widths):
    for j, (c, w) in enumerate(zip(cols, widths), 1):
        cell = ws.cell(row, j, c); cell.font, cell.fill = hdr_font, hdr_fill
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[L(j)].width = w
    ws.row_dimensions[row].height = 32
    ws.freeze_panes = ws.cell(row + 1, 1)

def title(ws, text, sub=None):
    ws["A1"] = text; ws["A1"].font = Font(bold=True, size=14, color=TEAL)
    if sub: ws["A2"] = sub; ws["A2"].font = Font(italic=True, color="666666")

# ---------------------------------------------------------------- Berlin public holidays
def berlin_holidays(y):
    e = easter(y)
    return sorted({date(y, 1, 1), date(y, 3, 8), e - timedelta(2), e + timedelta(1), date(y, 5, 1),
                   e + timedelta(39), e + timedelta(50), date(y, 10, 3), date(y, 12, 25), date(y, 12, 26)})
HOLIDAYS = berlin_holidays(2026) + berlin_holidays(2027)
hol_np = np.array(HOLIDAYS, dtype="datetime64[D]")
def workdays(a, b):  # inclusive, Mon-Fri minus Berlin holidays (same as Excel NETWORKDAYS)
    return int(np.busday_count(np.datetime64(a), np.datetime64(b + timedelta(1)), holidays=hol_np))

# ---------------------------------------------------------------- employees
first = ["Lena", "Jonas", "Aylin", "Mateo", "Priya", "Felix", "Sofia", "Emre", "Hannah", "Luca", "Mei", "Noah",
         "Amara", "Paul", "Zeynep", "David", "Clara", "Omar", "Julia", "Tobias", "Nina", "Kwame", "Laura", "Ben",
         "Elif", "Max", "Ananya", "Simon", "Marta", "Yusuf", "Lea", "Ivan", "Sara", "Tim", "Fatima", "Moritz",
         "Chiara", "Leon", "Aisha", "Erik", "Rosa", "Jan", "Hana", "Niklas", "Ines", "Ali", "Greta", "Raj",
         "Maja", "Oskar", "Lina", "Diego", "Emma", "Karim", "Ida", "Arjun", "Frida", "Malik"]
last = ["Schneider", "Weber", "Yilmaz", "García", "Nair", "Fischer", "Rossi", "Kaya", "Becker", "Bianchi", "Chen",
        "Wagner", "Okafor", "Hoffmann", "Demir", "Klein", "Wolf", "Haddad", "Neumann", "Schulz", "Kowalski",
        "Mensah", "Braun", "Krüger", "Aksoy", "Hartmann", "Iyer", "Lange", "Nowak", "Çelik", "Koch", "Petrov",
        "Costa", "Richter", "Rahman", "Vogel", "Romano", "Schmitt", "Bello", "Lindqvist", "Ortega", "Zimmermann",
        "Tanaka", "Keller", "Santos", "Hassan", "Werner", "Patel", "Kraus", "Berg", "Frank", "Morales", "Huber",
        "Saleh", "Jensen", "Menon", "Schröder", "Diallo"]
depts = {  # dept: (share, titles, monthly salary range full-time)
    "Engineering": (0.34, ["Software Engineer", "Senior Software Engineer", "QA Engineer", "Data Engineer"], (4600, 7200)),
    "Sales": (0.16, ["Account Executive", "Sales Development Rep"], (3600, 5600)),
    "Customer Success": (0.16, ["Customer Success Manager", "Support Specialist"], (3300, 4800)),
    "Operations": (0.12, ["Operations Analyst", "Office Manager"], (3200, 4600)),
    "Marketing": (0.12, ["Content Marketing Manager", "Performance Marketer"], (3500, 5200)),
    "People & Finance": (0.10, ["HR Generalist", "Accountant", "Finance Controller"], (3600, 5400)),
}
N = 58
dnames = list(depts); dshare = np.array([depts[d][0] for d in dnames]); dshare /= dshare.sum()
contract_p = {"Full-time": 0.66, "Part-time": 0.12, "Working student": 0.16, "Minijob": 0.06}
rows = []
for i in range(N):
    d = rng.choice(dnames, p=dshare)
    c = rng.choice(list(contract_p), p=list(contract_p.values()))
    if c == "Working student" and d == "Engineering" and rng.random() < .5: c = "Full-time"
    hours = {"Full-time": 40, "Part-time": int(rng.choice([24, 30, 32])), "Working student": int(rng.choice([12, 16, 20])),
             "Minijob": int(rng.choice([6, 8, 9]))}[c]
    days_pw = {"Full-time": 5, "Part-time": 4 if hours >= 30 else 3, "Working student": 3 if hours > 12 else 2, "Minijob": 2}[c]
    lo, hi = depts[d][2]
    salary = round(rng.uniform(lo, hi) / 50) * 50 * (hours / 40) if c in ("Full-time", "Part-time") else None
    rate = {"Working student": float(rng.choice([15.0, 15.5, 16.0, 16.5, 17.0])), "Minijob": 14.5}.get(c)
    job = rng.choice(depts[d][1]) if c in ("Full-time", "Part-time") else f"Working Student {d}" if c == "Working student" else f"Mini-jobber {d}"
    # start dates: most before 2026, ~14 hires during 2026, 2 starting Jan 2027
    if i < 40: start = date(int(rng.integers(2020, 2026)), int(rng.integers(1, 13)), 1)
    elif i < 54: start = date(2026, int(rng.integers(1, 13)), int(rng.choice([1, 1, 15])))
    else: start = date(2027, 1, int(rng.choice([4, 15])))
    rows.append(dict(ID=f"E{1001 + i}", First=first[i], Last=last[i], Department=d, Job=job, Contract=c,
                     Hours=hours, DaysPW=days_pw, Start=start, End=None, Salary=salary, Rate=rate,
                     Contract_signed="Yes", Tax_ID="Yes", SV_no="Yes", Health_ins="Yes",
                     Enrolment="Yes" if c == "Working student" else "n/a"))
emp = pd.DataFrame(rows)
emp.loc[emp.index >= 54, "Start"] = [date(2027, 1, 4), date(2027, 1, 4), date(2027, 1, 15), date(2027, 1, 15)]
# leavers in 2026 (some hired before 2026) + 2 leaving in Dec/Jan
leaver_idx = rng.choice(range(40), 8, replace=False)
end_dates = [date(2026, m, 1) - timedelta(1) for m in [3, 4, 6, 7, 8, 10, 11]] + [date(2026, 12, 31)]
for k, idx in enumerate(leaver_idx): emp.at[idx, "End"] = end_dates[k]
one_more = 42; emp.at[one_more, "End"] = date(2027, 1, 31)   # notice given, leaves end of January
# deliberate data issues an HR admin should catch
ws_idx = emp.index[(emp.Contract == "Working student") & emp.End.isna() & (emp.Start <= REPORT_DATE)]
mj_idx = emp.index[(emp.Contract == "Minijob") & emp.End.isna() & (emp.Start <= REPORT_DATE)]
if len(mj_idx) == 0:
    k = emp.index[(emp.Contract == "Part-time") & emp.End.isna()][0]
    emp.loc[k, ["Contract", "Hours", "DaysPW", "Salary", "Rate", "Job"]] = ["Minijob", 9, 2, None, 14.5, f"Mini-jobber {emp.at[k,'Department']}"]
    mj_idx = [k]
emp.at[ws_idx[0], "Hours"] = 22                       # working student above 20 h
emp.at[ws_idx[1], "Enrolment"] = "Missing"            # no current enrolment certificate
emp.at[emp.index[(emp.Start.apply(lambda s: s.year) == 2026)][2], "Tax_ID"] = "Missing"
emp.at[emp.index[emp.Start >= date(2027, 1, 1)][0], "SV_no"] = "Missing"
emp.at[emp.index[emp.Start >= date(2027, 1, 1)][1], "Contract_signed"] = "Missing"
emp.at[mj_idx[0], "Hours"] = 10                       # mini-jobber who drifts above the €603 limit in December

active = lambda s, e, d: s <= d and (e is None or e >= d)

# ---------------------------------------------------------------- absences (each absence inside one month)
def rand_workday(m):
    while True:
        d = date(YEAR, m, int(rng.integers(1, 29)))
        if d.weekday() < 5 and d not in HOLIDAYS: return d
abs_rows = []
for _, e in emp.iterrows():
    for m in range(1, 13):
        ms, me = date(YEAR, m, 1), (date(YEAR, m + 1, 1) if m < 12 else date(YEAR + 1, 1, 1)) - timedelta(1)
        if not (e.Start <= me and (e.End is None or e.End >= ms)): continue
        winter = m in (1, 2, 3, 11, 12)
        if rng.random() < (0.28 if winter else 0.14) * (e.DaysPW / 5 + .3):     # sick spell
            s = rand_workday(m); length = int(rng.choice([1, 1, 2, 2, 3, 3, 4, 5, 5, 8, 10]))
            abs_rows.append((e.ID, "Sick", s, length))
        if rng.random() < (0.10 if m in (6, 7, 8) else 0.06):                   # child sick
            if rng.random() < .35: abs_rows.append((e.ID, "Child sick", rand_workday(m), int(rng.choice([1, 2, 3]))))
    # holidays: 3-4 blocks spread over the year
    for m in sorted(rng.choice([2, 3, 4, 5, 6, 7, 8, 9, 10, 12], 5, replace=False)):
        abs_rows.append((e.ID, "Holiday", rand_workday(int(m)), int(rng.choice([3, 5, 5, 7, 8, 10]))))
    if rng.random() < .05: abs_rows.append((e.ID, "Unpaid leave", rand_workday(int(rng.integers(2, 11))), 5))
absn = []
for eid, typ, s, n in abs_rows:
    e = emp.set_index("ID").loc[eid]
    # walk n working days forward, stay inside the month
    d, cnt, end = s, 0, s
    while cnt < n and d.month == s.month:
        if d.weekday() < 5 and d not in HOLIDAYS: cnt += 1; end = d
        d += timedelta(1)
    if not (e.Start <= s and (e.End is None or e.End >= end)): continue
    absn.append(dict(ID=eid, Type=typ, From=s, To=end))
absn = pd.DataFrame(absn).sort_values("From").reset_index(drop=True)
# keep holidays realistic: cap holiday taken at entitlement
def entitlement(e):
    base = round(28 * e.DaysPW / 5 * 2) / 2
    s = max(e.Start, date(YEAR, 1, 1)); en = min(e.End or date(YEAR, 12, 31), date(YEAR, 12, 31))
    if s > en: return 0.0
    months = (en.year - s.year) * 12 + en.month - s.month + 1
    return float(np.ceil(base * months / 12 * 2) / 2)
emp["Entitlement"] = emp.apply(entitlement, axis=1)
absn["WD"] = [workdays(f, t) for f, t in zip(absn.From, absn.To)]
keep = []
taken = {}
for i, r in absn.iterrows():
    if r.Type == "Holiday":
        ent = emp.set_index("ID").at[r.ID, "Entitlement"]
        if taken.get(r.ID, 0) + r.WD > ent - 1: continue
        taken[r.ID] = taken.get(r.ID, 0) + r.WD
    keep.append(i)
absn = absn.loc[keep].reset_index(drop=True)
absn["AU_received"] = np.where((absn.Type == "Sick") & ((absn.To - absn.From).apply(lambda x: x.days) + 1 > 3), "Yes", "")
big_sick = absn.index[(absn.Type == "Sick") & (absn.AU_received == "Yes") & (absn.From.apply(lambda d: d.month) == 12)]
if len(big_sick): absn.at[big_sick[0], "AU_received"] = "No"      # missing sick note to chase

# ---------------------------------------------------------------- recruiting (hires in 2026 + Jan 2027 starters)
sources = ["LinkedIn", "Referral", "Careers page", "StepStone", "University job board", "Agency"]
rec = []
for _, e in emp[emp.Start > date(2025, 12, 31)].iterrows():
    tth = int(rng.integers(18, 40)) if e.Contract in ("Working student", "Minijob") else int(rng.integers(28, 75))
    if e.Department == "Engineering" and e.Contract == "Full-time": tth += 15
    accepted = e.Start - timedelta(int(rng.integers(14, 45)))
    rec.append(dict(Role=e.Job, Department=e.Department, Contract=e.Contract, Opened=accepted - timedelta(tth),
                    Accepted=accepted, Start=e.Start, Hire=f"{e.First} {e.Last}", Source=rng.choice(sources),
                    Applicants=int(rng.integers(25, 180))))
rec = pd.DataFrame(rec).sort_values("Opened").reset_index(drop=True)

# ---------------------------------------------------------------- onboarding / offboarding tasks
ONB = [("Before day 1", -14, "Send contract and collect signed copy", "HR"),
       ("Before day 1", -10, "Collect tax ID, social security no., health insurance, bank details", "HR"),
       ("Before day 1", -10, "Working students: collect enrolment certificate", "HR"),
       ("Before day 1", -7, "Create employee record and payroll master data", "HR"),
       ("Before day 1", -5, "Order laptop, create email and tool accounts", "IT"),
       ("Before day 1", -3, "Send welcome email with day-1 plan", "HR"),
       ("Day 1", 0, "Welcome, office tour, keys/badge", "HR"),
       ("Day 1", 0, "Data protection and IT security briefing (signed)", "HR"),
       ("Day 1", 0, "Meet buddy and team", "Manager"),
       ("Week 1", 4, "Occupational safety briefing", "Office"),
       ("Week 1", 4, "Agree first goals with manager", "Manager"),
       ("Month 1-3", 30, "30-day check-in", "HR"),
       ("Month 1-3", 90, "90-day feedback talk", "Manager"),
       ("Month 1-3", 150, "Probation review before month 6", "Manager")]
OFF = [("Notice", 0, "Confirm resignation/termination in writing, check notice period", "HR"),
       ("Notice", 3, "Calculate remaining holiday and agree leave plan", "HR"),
       ("Notice", 5, "Inform payroll: last working day, final pay items", "HR"),
       ("Last weeks", 10, "Knowledge handover plan", "Manager"),
       ("Last day", 0, "Collect laptop, keys, badge", "IT"),
       ("Last day", 0, "Remove system access", "IT"),
       ("Last day", 0, "Exit interview", "HR"),
       ("After leaving", 14, "Issue employment reference (Arbeitszeugnis)", "HR"),
       ("After leaving", 14, "Send final payslip and tax certificate", "HR")]
new_hires = emp[(emp.Start >= date(2026, 10, 1))].copy()
onb = []
for _, e in new_hires.iterrows():
    for ph, off, task, owner in ONB:
        if "Working students" in task and e.Contract != "Working student": continue
        due = e.Start + timedelta(off)
        done = due <= date(2026, 12, 12) or (due <= REPORT_DATE and rng.random() < .6)
        onb.append(dict(ID=e.ID, Phase=ph, Task=task, Owner=owner, Offset=off, Status="Done" if done else "Open"))
onb = pd.DataFrame(onb)
# match master data: missing docs -> related task still open
for eid in emp.loc[(emp.SV_no == "Missing") | (emp.Contract_signed == "Missing"), "ID"]:
    onb.loc[(onb.ID == eid) & onb.Task.str.startswith(("Send contract", "Collect tax")), "Status"] = "Open"
leavers = emp[emp.End.notna() & (emp.End >= date(2026, 10, 1))]
off_rows = []
for _, e in leavers.iterrows():
    notice = e.End - timedelta(30)
    for ph, off, task, owner in OFF:
        base = notice if ph in ("Notice", "Last weeks") else e.End
        due = base + timedelta(off)
        off_rows.append(dict(ID=e.ID, Phase=ph, Task=task, Owner=owner, Due=due,
                             Status="Done" if due <= date(2026, 12, 15) else "Open"))
offb = pd.DataFrame(off_rows)

# ---------------------------------------------------------------- December hours for hourly staff
dec_hours = {}
for _, e in emp.iterrows():
    if e.Contract in ("Working student", "Minijob") and active(e.Start, e.End, date(2026, 12, 1)):
        wk = e.Hours * 4.2
        dec_hours[e.ID] = round(wk + (rng.normal(0, 2) if e.Contract == "Working student" else 0), 1)
dec_hours[emp.at[mj_idx[0], "ID"]] = 44.0     # extra Christmas shifts -> 44 h × 14.50 = 638 € > 603 € limit

# ================================================================ WORKBOOK
wb = Workbook()
wb.calculation = CalcProperties(fullCalcOnLoad=True)
dash = wb.active; dash.title = "Dashboard"

# ---------------- Settings & rules
st = wb.create_sheet("Settings & rules")
title(st, "Settings & legal rules used in the checks", "Yellow cells are inputs. Change them once a year (e.g. 2027: minimum wage 14.60 €, Minijob limit 633 €).")
settings = [("Report date", REPORT_DATE, DATE, "Status, tenure and open-task checks use this date"),
            ("Payroll month (first day)", date(2026, 12, 1), DATE, "Month prepared on the 'Payroll prep' sheet"),
            ("Statutory minimum wage 2026 (€/h)", 13.90, EUR2, "Mindestlohn from 1 Jan 2026 (MiLoG); 14.60 € from 1 Jan 2027"),
            ("Minijob monthly earnings limit 2026 (€)", 603, EUR, "Geringfügigkeitsgrenze 2026 (Minijob-Zentrale / DRV); 633 € from 1 Jan 2027"),
            ("Working student max. hours/week (lecture period)", 20, "0", "Werkstudentenprivileg: up to 20 h/week during the semester"),
            ("Full-time hours/week", 40, "0", "Company standard"),
            ("Holiday days, full-time 5-day week", 28, "0", "Company policy; legal minimum is 20 days on a 5-day week (BUrlG)"),
            ("Sick note (AU) required after calendar days", 3, "0", "EFZG §5: certificate from day 4 (eAU, retrieved by employer)"),
            ("Holiday carry-over warning (days left at year end)", 5, "0", "Remind employees to plan leave before 31 Dec / 31 Mar")]
for i, (k, v, fmt, note) in enumerate(settings, 4):
    st.cell(i, 1, k).font = Font(bold=True); c = st.cell(i, 2, v); c.number_format = fmt; c.fill = inp_fill
    st.cell(i, 3, note).font = Font(color="555555")
st.column_dimensions["A"].width = 48; st.column_dimensions["B"].width = 14; st.column_dimensions["C"].width = 80
S = {k: f"'Settings & rules'!$B${i}" for i, k in enumerate(
    ["report", "paymonth", "minwage", "minijob", "wsmax", "fthours", "holft", "au", "carry"], 4)}
st.cell(15, 1, "Berlin public holidays 2026-27").font = Font(bold=True, color=TEAL)
for i, h in enumerate(HOLIDAYS, 16): st.cell(i, 1, h).number_format = DATE
HOL = f"'Settings & rules'!$A$16:$A${15 + len(HOLIDAYS)}"
st.cell(15, 3, "Contract types").font = Font(bold=True, color=TEAL)
for i, t in enumerate(contract_p, 16): st.cell(i, 3, t)

# ---------------- Employees
em = wb.create_sheet("Employees")
cols = ["ID", "First name", "Last name", "Department", "Job title", "Contract", "Hours / week", "Days / week",
        "Start date", "End date", "Monthly salary (€)", "Hourly rate (€)", "Status", "Tenure (years)",
        "Probation ends", "Contract signed", "Tax ID", "Social security no.", "Health insurance", "Enrolment cert.",
        "Documents complete", "Compliance check"]
header(em, 1, cols, [8, 11, 13, 17, 28, 15, 8, 8, 11, 11, 11, 9, 10, 8, 11, 9, 8, 10, 9, 10, 11, 34])
em.freeze_panes = "D2"
NE = len(emp)
for r, e in enumerate(emp.itertuples(), 2):
    vals = [e.ID, e.First, e.Last, e.Department, e.Job, e.Contract, e.Hours, e.DaysPW, e.Start, e.End,
            e.Salary, e.Rate]
    for j, v in enumerate(vals, 1):
        c = em.cell(r, j, None if (isinstance(v, float) and np.isnan(v)) else v)
    em.cell(r, 9).number_format = em.cell(r, 10).number_format = DATE
    em.cell(r, 11).number_format = EUR; em.cell(r, 12).number_format = EUR2
    em.cell(r, 13, f'=IF(I{r}>{S["report"]},"Starting",IF(J{r}="","Active",IF(J{r}<{S["report"]},"Left","Leaving")))')
    em.cell(r, 14, f'=IF(I{r}>{S["report"]},0,ROUND((IF(J{r}="",{S["report"]},MIN(J{r},{S["report"]}))-I{r})/365.25,1))')
    em.cell(r, 15, f"=EDATE(I{r},6)").number_format = DATE
    for j, v in enumerate([e.Contract_signed, e.Tax_ID, e.SV_no, e.Health_ins, e.Enrolment], 16): em.cell(r, j, v)
    em.cell(r, 21, f'=IF(COUNTIF(P{r}:T{r},"Missing")=0,"Yes","No")')
    em.cell(r, 22, (f'=IF(M{r}="Left","",TRIM(IF(AND(F{r}="Working student",G{r}>{S["wsmax"]}),"Working student over 20 h/week. ","")'
                    f'&IF(AND(L{r}<>"",L{r}<{S["minwage"]}),"Below minimum wage. ","")'
                    f'&IF(AND(F{r}="Minijob",G{r}*4.33*L{r}>{S["minijob"]}),"Minijob plan over limit. ","")'
                    f'&IF(U{r}="No","Documents missing. ","")'
                    f'&IF(AND(M{r}="Active",O{r}>{S["report"]},O{r}-{S["report"]}<=60),"Probation ends within 60 days. ","")))'))
last_e = NE + 1
dv = DataValidation(type="list", formula1=f"='Settings & rules'!$C$16:$C$19"); em.add_data_validation(dv); dv.add(f"F2:F{last_e}")
dv2 = DataValidation(type="list", formula1='"Yes,Missing,n/a"'); em.add_data_validation(dv2); dv2.add(f"P2:T{last_e}")
em.conditional_formatting.add(f"P2:U{last_e}", CellIsRule(operator="equal", formula=['"Missing"'], fill=red_fill))
em.conditional_formatting.add(f"U2:U{last_e}", CellIsRule(operator="equal", formula=['"No"'], fill=red_fill))
em.conditional_formatting.add(f"V2:V{last_e}", FormulaRule(formula=[f'LEN(V2)>0'], fill=amber_fill))
em.conditional_formatting.add(f"M2:M{last_e}", CellIsRule(operator="equal", formula=['"Left"'], font=Font(color="999999")))
em.auto_filter.ref = f"A1:V{last_e}"
E = lambda col: f"Employees!${col}$2:${col}${last_e}"

# ---------------- Onboarding
ob = wb.create_sheet("Onboarding")
title(ob, "Onboarding checklist – hires from Oct 2026 and Jan 2027 starters",
      "Due date = start date + offset. 'Overdue' = open and due before the report date.")
nh = new_hires.reset_index(drop=True)
ob.cell(4, 1, "Summary per new hire").font = Font(bold=True, color=TEAL)
for j, (h, w) in enumerate(zip(["ID", "Name", "Start", "Tasks", "Done", "% done", "Overdue"], [8, 24, 11, 7, 7, 8, 9]), 1):
    c = ob.cell(5, j, h); c.font, c.fill = hdr_font, hdr_fill; ob.column_dimensions[L(j)].width = w
t0 = 5 + len(nh) + 3
for i, e in enumerate(nh.itertuples(), 6):
    ob.cell(i, 1, e.ID)
    ob.cell(i, 2, f'=INDEX({E("B")},MATCH(A{i},{E("A")},0))&" "&INDEX({E("C")},MATCH(A{i},{E("A")},0))')
    ob.cell(i, 3, f'=INDEX({E("I")},MATCH(A{i},{E("A")},0))').number_format = DATE
    ob.cell(i, 4, f'=COUNTIF($A${t0+1}:$A${t0+len(onb)},A{i})')
    ob.cell(i, 5, f'=COUNTIFS($A${t0+1}:$A${t0+len(onb)},A{i},$G${t0+1}:$G${t0+len(onb)},"Done")')
    ob.cell(i, 6, f"=IF(D{i}=0,0,E{i}/D{i})").number_format = "0%"
    ob.cell(i, 7, f'=COUNTIFS($A${t0+1}:$A${t0+len(onb)},A{i},$H${t0+1}:$H${t0+len(onb)},"Overdue")')
ob.conditional_formatting.add(f"F6:F{5+len(nh)}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="5DA9B0"))
ob.conditional_formatting.add(f"G6:G{5+len(nh)}", CellIsRule(operator="greaterThan", formula=["0"], fill=red_fill))
for j, (h, w) in enumerate(zip(["ID", "Phase", "Task", "Owner", "Offset (days)", "Due date", "Status", "Check"], [8, 24, 58, 9, 8, 11, 9, 10]), 1):
    c = ob.cell(t0, j, h); c.font, c.fill = hdr_font, hdr_fill
    ob.column_dimensions[L(j)].width = max(ob.column_dimensions[L(j)].width or 0, w)
for r, t in enumerate(onb.itertuples(), t0 + 1):
    ob.cell(r, 1, t.ID); ob.cell(r, 2, t.Phase); ob.cell(r, 3, t.Task); ob.cell(r, 4, t.Owner); ob.cell(r, 5, t.Offset)
    ob.cell(r, 6, f'=INDEX({E("I")},MATCH(A{r},{E("A")},0))+E{r}').number_format = DATE
    ob.cell(r, 7, t.Status).fill = inp_fill
    ob.cell(r, 8, f'=IF(G{r}="Done","OK",IF(F{r}<{S["report"]},"Overdue","Upcoming"))')
dvs = DataValidation(type="list", formula1='"Done,Open"'); ob.add_data_validation(dvs); dvs.add(f"G{t0+1}:G{t0+len(onb)}")
ob.conditional_formatting.add(f"H{t0+1}:H{t0+len(onb)}", CellIsRule(operator="equal", formula=['"Overdue"'], fill=red_fill))
ob.conditional_formatting.add(f"H{t0+1}:H{t0+len(onb)}", CellIsRule(operator="equal", formula=['"OK"'], fill=green_fill))

# ---------------- Offboarding
of = wb.create_sheet("Offboarding")
title(of, "Offboarding checklist – leavers from Oct 2026", "Nothing may be forgotten when someone leaves: access, equipment, final pay, reference.")
for j, (h, w) in enumerate(zip(["ID", "Name", "Last day", "Phase", "Task", "Owner", "Due date", "Status", "Check"],
                               [8, 22, 11, 13, 58, 9, 11, 9, 10]), 1):
    c = of.cell(4, j, h); c.font, c.fill = hdr_font, hdr_fill; of.column_dimensions[L(j)].width = w
for r, t in enumerate(offb.itertuples(), 5):
    of.cell(r, 1, t.ID)
    of.cell(r, 2, f'=INDEX({E("B")},MATCH(A{r},{E("A")},0))&" "&INDEX({E("C")},MATCH(A{r},{E("A")},0))')
    of.cell(r, 3, f'=INDEX({E("J")},MATCH(A{r},{E("A")},0))').number_format = DATE
    of.cell(r, 4, t.Phase); of.cell(r, 5, t.Task); of.cell(r, 6, t.Owner)
    of.cell(r, 7, t.Due).number_format = DATE; of.cell(r, 8, t.Status).fill = inp_fill
    of.cell(r, 9, f'=IF(H{r}="Done","OK",IF(G{r}<{S["report"]},"Overdue","Upcoming"))')
of.conditional_formatting.add(f"I5:I{4+len(offb)}", CellIsRule(operator="equal", formula=['"Overdue"'], fill=red_fill))
of.conditional_formatting.add(f"I5:I{4+len(offb)}", CellIsRule(operator="equal", formula=['"OK"'], fill=green_fill))
of.freeze_panes = "A5"

# ---------------- Absences
ab = wb.create_sheet("Absences")
header(ab, 1, ["#", "ID", "Name", "Department", "Type", "From", "To", "Working days", "Month", "Sick note (AU) received", "Check"],
       [5, 8, 22, 17, 13, 11, 11, 9, 10, 11, 26])
NA = len(absn)
for r, a in enumerate(absn.itertuples(), 2):
    ab.cell(r, 1, r - 1); ab.cell(r, 2, a.ID)
    ab.cell(r, 3, f'=INDEX({E("B")},MATCH(B{r},{E("A")},0))&" "&INDEX({E("C")},MATCH(B{r},{E("A")},0))')
    ab.cell(r, 4, f'=INDEX({E("D")},MATCH(B{r},{E("A")},0))')
    ab.cell(r, 5, a.Type); ab.cell(r, 6, a.From).number_format = DATE; ab.cell(r, 7, a.To).number_format = DATE
    ab.cell(r, 8, f"=NETWORKDAYS(F{r},G{r},{HOL})")
    ab.cell(r, 9, f"=DATE(YEAR(F{r}),MONTH(F{r}),1)").number_format = "MMM YYYY"
    ab.cell(r, 10, a.AU_received or None)
    ab.cell(r, 11, f'=IF(AND(E{r}="Sick",G{r}-F{r}+1>{S["au"]},J{r}<>"Yes"),"Chase sick note (eAU)","")')
last_a = NA + 1
dva = DataValidation(type="list", formula1='"Sick,Holiday,Child sick,Unpaid leave"'); ab.add_data_validation(dva); dva.add(f"E2:E{last_a+200}")
ab.conditional_formatting.add(f"K2:K{last_a}", FormulaRule(formula=["LEN(K2)>0"], fill=red_fill))
ab.auto_filter.ref = f"A1:K{last_a}"
A = lambda col: f"Absences!${col}$2:${col}${last_a}"

# ---------------- Holiday balance
hb = wb.create_sheet("Holiday balance")
title(hb, f"Holiday balance {YEAR}", "Entitlement = 28 days × (days per week ÷ 5), pro rata per month employed in 2026 (rounded up to ½ day).")
header(hb, 4, ["ID", "Name", "Contract", "Days / week", "Months in 2026", "Entitlement", "Taken", "Remaining", "Flag"],
       [8, 24, 15, 8, 9, 11, 8, 10, 30])
hb.freeze_panes = "A5"
hb_emp = emp[(emp.Start <= date(2026, 12, 31))].reset_index(drop=True)
for r, e in enumerate(hb_emp.itertuples(), 5):
    m = lambda col: f'INDEX({E(col)},MATCH($A{r},{E("A")},0))'
    hb.cell(r, 1, e.ID); hb.cell(r, 2, f'={m("B")}&" "&{m("C")}'); hb.cell(r, 3, f"={m('F')}"); hb.cell(r, 4, f"={m('H')}")
    endc = f'MIN(IF({m("J")}="",DATE({YEAR},12,31),{m("J")}),DATE({YEAR},12,31))'
    startc = f'MAX({m("I")},DATE({YEAR},1,1))'
    hb.cell(r, 5, f"=MAX(0,(YEAR({endc})-YEAR({startc}))*12+MONTH({endc})-MONTH({startc})+1)")
    hb.cell(r, 6, f"=CEILING(ROUND({S['holft']}*D{r}/5*2,0)/2*E{r}/12,0.5)")
    hb.cell(r, 7, f'=SUMIFS({A("H")},{A("B")},A{r},{A("E")},"Holiday")')
    hb.cell(r, 8, f"=F{r}-G{r}")
    hb.cell(r, 9, f'=IF(INDEX({E("M")},MATCH(A{r},{E("A")},0))="Left","Left – pay out or check final balance",IF(H{r}<0,"Over-booked",IF(H{r}>{S["carry"]},"Plan remaining leave","")))')
lh = 4 + len(hb_emp)
hb.conditional_formatting.add(f"I5:I{lh}", FormulaRule(formula=['LEFT(I5,4)="Plan"'], fill=amber_fill))
hb.conditional_formatting.add(f"I5:I{lh}", FormulaRule(formula=['I5="Over-booked"'], fill=red_fill))

# ---------------- Payroll prep
pp = wb.create_sheet("Payroll prep")
title(pp, "Payroll data prep – December 2026 (input for the payroll provider, e.g. DATEV)",
      "HR prepares and checks the variable data; tax and social security are calculated by payroll. Yellow = monthly input (timesheets).")
pay_emp = emp[emp.apply(lambda e: e.Start <= date(2026, 12, 31) and (e.End is None or e.End >= date(2026, 12, 1)), axis=1)].reset_index(drop=True)
header(pp, 4, ["ID", "Name", "Contract", "Monthly salary (€)", "Hourly rate (€)", "Hours worked (timesheet)",
               "Workdays in month", "Workdays employed", "Unpaid leave days", "Gross pay (€)", "Change this month", "Payroll check"],
       [8, 24, 15, 11, 9, 11, 10, 10, 9, 11, 22, 46])
pp.freeze_panes = "C5"
PM = S["paymonth"]; PME = f"EOMONTH({PM},0)"
for r, e in enumerate(pay_emp.itertuples(), 5):
    m = lambda col: f'INDEX({E(col)},MATCH($A{r},{E("A")},0))'
    pp.cell(r, 1, e.ID); pp.cell(r, 2, f'={m("B")}&" "&{m("C")}'); pp.cell(r, 3, f"={m('F')}")
    pp.cell(r, 4, f'=IF({m("K")}="","",{m("K")})').number_format = EUR
    pp.cell(r, 5, f'=IF({m("L")}="","",{m("L")})').number_format = EUR2
    h = pp.cell(r, 6, dec_hours.get(e.ID)); h.fill = inp_fill
    pp.cell(r, 7, f"=NETWORKDAYS({PM},{PME},{HOL})")
    pp.cell(r, 8, f'=NETWORKDAYS(MAX({PM},{m("I")}),IF({m("J")}="",{PME},MIN({PME},{m("J")})),{HOL})')
    pp.cell(r, 9, f'=SUMIFS({A("H")},{A("B")},A{r},{A("E")},"Unpaid leave",{A("I")},{PM})')
    pp.cell(r, 10, f'=ROUND(IF(D{r}<>"",D{r}*(H{r}-I{r})/G{r},F{r}*E{r}),2)').number_format = EUR2
    pp.cell(r, 11, f'=TRIM(IF(AND({m("I")}>={PM},{m("I")}<={PME}),"New hire (pro rata) ","")&IF(AND({m("J")}<>"",{m("J")}<={PME}),"Leaver – final pay ","")&IF(I{r}>0,"Unpaid leave ",""))')
    pp.cell(r, 12, (f'=TRIM(IF(AND(C{r}="Minijob",J{r}>{S["minijob"]}),"Minijob over 603 € limit – check (max. 2 months/year allowed) ","")'
                    f'&IF(AND(E{r}<>"",E{r}<{S["minwage"]}),"Rate below minimum wage ","")'
                    f'&IF(AND(C{r}="Working student",F{r}/4.33>{S["wsmax"]}),"Working student avg. over 20 h/week ","")'
                    f'&IF(AND(E{r}<>"",F{r}=""),"Timesheet missing ","")'
                    f'&IF({m("U")}="No","Master data incomplete – payroll may fail ",""))'))
lp = 4 + len(pay_emp)
pp.cell(lp + 1, 2, "Total gross").font = Font(bold=True)
pp.cell(lp + 1, 10, f"=SUM(J5:J{lp})").number_format = EUR; pp.cell(lp + 1, 10).font = Font(bold=True)
pp.conditional_formatting.add(f"L5:L{lp}", FormulaRule(formula=["LEN(L5)>0"], fill=red_fill))
pp.conditional_formatting.add(f"K5:K{lp}", FormulaRule(formula=["LEN(K5)>0"], fill=amber_fill))

# ---------------- Recruiting
rc = wb.create_sheet("Recruiting")
header(rc, 1, ["Role", "Department", "Contract", "Job opened", "Offer accepted", "Start date", "Hired", "Source", "Applicants", "Time to hire (days)", "Time to start (days)"],
       [30, 17, 15, 11, 11, 11, 22, 18, 10, 10, 10])
for r, t in enumerate(rec.itertuples(), 2):
    for j, v in enumerate([t.Role, t.Department, t.Contract, t.Opened, t.Accepted, t.Start, t.Hire, t.Source, t.Applicants], 1):
        c = rc.cell(r, j, v)
        if j in (4, 5, 6): c.number_format = DATE
    rc.cell(r, 10, f"=E{r}-D{r}"); rc.cell(r, 11, f"=F{r}-D{r}")
lr = len(rec) + 1
rc.cell(lr + 2, 1, "Average").font = Font(bold=True)
rc.cell(lr + 2, 10, f"=ROUND(AVERAGE(J2:J{lr}),0)"); rc.cell(lr + 2, 11, f"=ROUND(AVERAGE(K2:K{lr}),0)")
rc.cell(lr + 4, 1, "Time to hire by source").font = Font(bold=True, color=TEAL)
for i, s in enumerate(sources, lr + 5):
    rc.cell(i, 1, s); rc.cell(i, 2, f'=COUNTIF($H$2:$H${lr},A{i})')
    rc.cell(i, 3, f'=IFERROR(ROUND(AVERAGEIF($H$2:$H${lr},A{i},$J$2:$J${lr}),0),"-")')
rc.cell(lr + 4, 2, "Hires"); rc.cell(lr + 4, 3, "Avg. days")

# ---------------- Monthly KPIs
mk = wb.create_sheet("Monthly KPIs")
title(mk, f"HR KPIs by month, {YEAR}", "Headcount = employees under contract on the last day of the month (all contract types). Turnover = leavers ÷ average headcount.")
header(mk, 4, ["Month", "Month end", "Headcount", "FTE", "Hires", "Leavers", "Turnover (month)", "Workdays", "Sick days", "Sick rate", "Holiday days"],
       [10, 11, 10, 8, 7, 8, 10, 9, 9, 9, 9])
mk.freeze_panes = "A5"
for i, m in enumerate(range(1, 13), 5):
    mk.cell(i, 1, date(YEAR, m, 1)).number_format = "MMM YYYY"
    mk.cell(i, 2, f"=EOMONTH(A{i},0)").number_format = DATE
    mk.cell(i, 3, f'=COUNTIFS({E("I")},"<="&B{i},{E("J")},"")+COUNTIFS({E("I")},"<="&B{i},{E("J")},">="&B{i})')
    mk.cell(i, 4, (f'=ROUND((SUMIFS({E("G")},{E("I")},"<="&B{i},{E("J")},"")+SUMIFS({E("G")},{E("I")},"<="&B{i},{E("J")},">="&B{i}))/{S["fthours"]},1)'))
    mk.cell(i, 5, f'=COUNTIFS({E("I")},">="&A{i},{E("I")},"<="&B{i})')
    mk.cell(i, 6, f'=COUNTIFS({E("J")},">="&A{i},{E("J")},"<="&B{i})')
    mk.cell(i, 7, f"=IFERROR(F{i}/AVERAGE(C{i},C{i}+F{i}-E{i}),0)").number_format = PCT
    mk.cell(i, 8, f"=NETWORKDAYS(A{i},B{i},{HOL})")
    mk.cell(i, 9, f'=SUMIFS({A("H")},{A("I")},A{i},{A("E")},"Sick")+SUMIFS({A("H")},{A("I")},A{i},{A("E")},"Child sick")')
    # sick rate: sick working days ÷ (planned working days of all staff, weighted by days/week)
    mk.cell(i, 10, (f'=I{i}/(H{i}*(SUMIFS({E("H")},{E("I")},"<="&B{i},{E("J")},"")+SUMIFS({E("H")},{E("I")},"<="&B{i},{E("J")},">="&B{i}))/5)')).number_format = PCT
    mk.cell(i, 11, f'=SUMIFS({A("H")},{A("I")},A{i},{A("E")},"Holiday")')
mk.cell(18, 1, "Year").font = Font(bold=True)
mk.cell(18, 3, "=C16"); mk.cell(18, 4, "=D16"); mk.cell(18, 5, "=SUM(E5:E16)"); mk.cell(18, 6, "=SUM(F5:F16)")
mk.cell(18, 7, "=F18/AVERAGE(C5:C16)").number_format = PCT
mk.cell(18, 9, "=SUM(I5:I16)"); mk.cell(18, 10, "=SUMPRODUCT(J5:J16,H5:H16)/SUM(H5:H16)").number_format = PCT
mk.cell(18, 11, "=SUM(K5:K16)")
for c in range(1, 12): mk.cell(18, c).font = Font(bold=True)
mk.cell(20, 1, "Headcount by department and contract (report date)").font = Font(bold=True, color=TEAL)
ctypes = list(contract_p)
for j, h in enumerate(["Department"] + ctypes + ["Total"], 1):
    c = mk.cell(21, j, h); c.font, c.fill = hdr_font, hdr_fill
for i, d in enumerate(dnames, 22):
    mk.cell(i, 1, d)
    for j, ct in enumerate(ctypes, 2):
        mk.cell(i, j, f'=COUNTIFS({E("D")},$A{i},{E("F")},{L(j)}$21,{E("M")},"Active")+COUNTIFS({E("D")},$A{i},{E("F")},{L(j)}$21,{E("M")},"Leaving")')
    mk.cell(i, 6, f"=SUM(B{i}:E{i})")
tr = 22 + len(dnames)
mk.cell(tr, 1, "Total").font = Font(bold=True)
for j in range(2, 7): mk.cell(tr, j, f"=SUM({L(j)}22:{L(j)}{tr-1})").font = Font(bold=True)

# ---------------- Dashboard
title(dash, f"Spreeloop GmbH – HR Admin Dashboard {YEAR}", "Fictional Berlin software start-up, simulated data. All numbers below are live formulas.")
dash.column_dimensions["A"].width = 38; dash.column_dimensions["B"].width = 14; dash.column_dimensions["C"].width = 4
dash.column_dimensions["D"].width = 44; dash.column_dimensions["E"].width = 10
kpis = [("Headcount (31.12.2026)", "='Monthly KPIs'!C16", "0"),
        ("FTE (31.12.2026)", "='Monthly KPIs'!D16", "0.0"),
        ("Hires 2026", "='Monthly KPIs'!E18", "0"),
        ("Leavers 2026", "='Monthly KPIs'!F18", "0"),
        ("Turnover rate 2026", "='Monthly KPIs'!G18", PCT),
        ("Sick rate 2026 (incl. child sick)", "='Monthly KPIs'!J18", PCT),
        ("Avg. time to hire (days, job opened → offer accepted)", f"=Recruiting!J{lr+2}", "0"),
        ("Avg. tenure, current staff (years)", f'=ROUND(AVERAGEIFS({E("N")},{E("M")},"Active"),1)', "0.0"),
        ("Starting in January 2027", f'=COUNTIF({E("M")},"Starting")', "0"),
        ("December gross payroll (€)", f"='Payroll prep'!J{lp+1}", EUR)]
dash.cell(4, 1, "Key figures").font = Font(bold=True, color=TEAL, size=12)
for i, (k, f, fmt) in enumerate(kpis, 5):
    dash.cell(i, 1, k); c = dash.cell(i, 2, f); c.number_format = fmt; c.font = Font(bold=True, size=12)
    dash.cell(i, 1).border = dash.cell(i, 2).border = thin
dash.cell(4, 4, "Action list – what HR admin must fix now").font = Font(bold=True, color="B03A2E", size=12)
actions = [("Employees with missing documents", f'=COUNTIF({E("U")},"No")-COUNTIFS({E("U")},"No",{E("M")},"Left")'),
           ("Compliance flags in master data", f'=COUNTIF({E("V")},"?*")'),
           ("Payroll checks to clear before cut-off", f"=COUNTIF('Payroll prep'!L5:L{lp},\"?*\")"),
           ("Sick notes (eAU) to chase", f'=COUNTIF({A("K")},"?*")'),
           ("Overdue onboarding tasks", f'=COUNTIF(Onboarding!H{t0+1}:H{t0+len(onb)},"Overdue")'),
           ("Overdue offboarding tasks", f'=COUNTIF(Offboarding!I5:I{4+len(offb)},"Overdue")'),
           ("Employees who should plan remaining leave", f"=COUNTIF('Holiday balance'!I5:I{lh},\"Plan*\")"),
           ("Probation reviews due within 60 days", f'=COUNTIF({E("V")},"*Probation*")')]
for i, (k, f) in enumerate(actions, 5):
    dash.cell(i, 4, k); c = dash.cell(i, 5, f); c.font = Font(bold=True, size=12)
    dash.cell(i, 4).border = dash.cell(i, 5).border = thin
dash.conditional_formatting.add(f"E5:E{4+len(actions)}", CellIsRule(operator="greaterThan", formula=["0"], fill=red_fill))
dash.conditional_formatting.add(f"E5:E{4+len(actions)}", CellIsRule(operator="equal", formula=["0"], fill=green_fill))
# native Excel charts
ch = LineChart(); ch.title = "Headcount by month"; ch.height, ch.width = 7, 13
ch.add_data(Reference(mk, min_col=3, min_row=4, max_row=16), titles_from_data=True)
ch.set_categories(Reference(mk, min_col=1, min_row=5, max_row=16)); ch.legend = None
dash.add_chart(ch, "A17")
ch2 = BarChart(); ch2.title = "Sick rate by month"; ch2.height, ch2.width = 7, 13
ch2.add_data(Reference(mk, min_col=10, min_row=4, max_row=16), titles_from_data=True)
ch2.set_categories(Reference(mk, min_col=1, min_row=5, max_row=16)); ch2.legend = None; ch2.y_axis.numFmt = "0%"
dash.add_chart(ch2, "D17")
ch3 = BarChart(); ch3.type = "bar"; ch3.grouping = "stacked"; ch3.overlap = 100; ch3.title = "Headcount by department and contract"
ch3.height, ch3.width = 8, 13
ch3.add_data(Reference(mk, min_col=2, max_col=5, min_row=21, max_row=21 + len(dnames)), titles_from_data=True)
ch3.set_categories(Reference(mk, min_col=1, min_row=22, max_row=21 + len(dnames)))
dash.add_chart(ch3, "A32")

# ---------------- How to use
hw = wb.create_sheet("How to use")
title(hw, "How to use this workbook")
steps = ["1. Settings & rules: set the report date and payroll month. Update legal values every January.",
         "2. Employees: one row per contract. New hire → add a row; leaver → fill in the end date. Status updates itself.",
         "3. Onboarding / Offboarding: set tasks to Done. Overdue tasks turn red and show on the Dashboard.",
         "4. Absences: log every sick day, holiday or unpaid leave. Working days exclude weekends and Berlin public holidays.",
         "5. Payroll prep: type hours from timesheets (yellow). Clear every red payroll check before sending data to payroll.",
         "6. Dashboard: monthly HR KPIs and the action list for management and the HR team.",
         "",
         "Colour code: yellow = input, red = must act, amber = check soon, green = OK.",
         "All people are fictional and all data is simulated. Legal values are real German figures for 2026 (see Settings & rules)."]
for i, s in enumerate(steps, 3): hw.cell(i, 1, s)
hw.column_dimensions["A"].width = 120
wb.move_sheet("How to use", offset=-(len(wb.sheetnames) - 2))
wb.save(HERE / "hr_admin_dashboard.xlsx")

# ================================================================ Python cross-check + charts
def hc(d): return sum(1 for e in emp.itertuples() if e.Start <= d and (e.End is None or e.End >= d))
months = [date(YEAR, m, 1) for m in range(1, 13)]
mends = [(date(YEAR, m + 1, 1) if m < 12 else date(YEAR + 1, 1, 1)) - timedelta(1) for m in range(1, 13)]
heads = [hc(d) for d in mends]
hires = [sum(1 for e in emp.itertuples() if ms <= e.Start <= me) for ms, me in zip(months, mends)]
leav = [sum(1 for e in emp.itertuples() if e.End and ms <= e.End <= me) for ms, me in zip(months, mends)]
absn["Month"] = absn.From.apply(lambda d: d.month)
sick = [absn[(absn.Month == m) & absn.Type.isin(["Sick", "Child sick"])].WD.sum() for m in range(1, 13)]
wdays = [workdays(ms, me) for ms, me in zip(months, mends)]
dpw = [sum(e.DaysPW for e in emp.itertuples() if e.Start <= me and (e.End is None or e.End >= me)) for me in mends]
srate = [s / (w * d / 5) for s, w, d in zip(sick, wdays, dpw)]
year_rate = sum(r * w for r, w in zip(srate, wdays)) / sum(wdays)
turnover = sum(leav) / np.mean(heads)
rec["TTH"] = [(a - o).days for a, o in zip(rec.Accepted, rec.Opened)]
summary = {"headcount_dec": heads[-1], "hires_2026": sum(hires), "leavers_2026": sum(leav),
           "turnover_2026": round(turnover, 3), "sick_rate_2026": round(year_rate, 4),
           "avg_time_to_hire": round(rec.TTH.mean()), "absence_rows": len(absn), "employees_rows": len(emp)}
pd.Series(summary).to_csv(HERE / "results_summary.csv", header=["value"])
print(summary)

plt.rcParams.update({"font.size": 10, "axes.spines.top": False, "axes.spines.right": False})
lab = [d.strftime("%b") for d in months]
fig, ax = plt.subplots(figsize=(9, 4.2))
ax.plot(lab, heads, color="#1F6F78", lw=2.5, marker="o", label="Headcount (month end)")
ax2 = ax.twinx(); x = np.arange(12)
ax2.bar(x - .2, hires, .4, color="#5DA9B0", alpha=.75, label="Hires"); ax2.bar(x + .2, leav, .4, color="#D98C5F", alpha=.85, label="Leavers")
ax2.set_ylim(0, max(max(hires), max(leav)) * 3); ax2.set_ylabel("Hires / leavers"); ax.set_ylabel("Headcount")
ax.set_ylim(min(heads) - 8, max(heads) + 3)
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels(); ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False)
ax.set_title(f"Headcount grew from {heads[0]} to {heads[-1]} in 2026 – turnover {turnover:.0%}", loc="left", fontweight="bold")
fig.tight_layout(); fig.savefig(HERE / "charts/1_headcount.png", dpi=150); plt.close(fig)

fig, ax = plt.subplots(figsize=(9, 4))
cols_ = ["#D98C5F" if r > year_rate * 1.15 else "#5DA9B0" for r in srate]
ax.bar(lab, [r * 100 for r in srate], color=cols_); ax.axhline(year_rate * 100, color="#333", ls="--", lw=1)
ax.text(11.4, year_rate * 100 + .1, f"year {year_rate:.1%}", ha="right", va="bottom", fontsize=9)
ax.set_ylabel("Sick days ÷ planned workdays (%)")
ax.set_title("Sick rate peaks in winter months (orange = 15% above the yearly average)", loc="left", fontweight="bold")
fig.tight_layout(); fig.savefig(HERE / "charts/2_sick_rate.png", dpi=150); plt.close(fig)

cur = emp[emp.apply(lambda e: e.Start <= REPORT_DATE and (e.End is None or e.End >= REPORT_DATE), axis=1)]
tab = pd.crosstab(cur.Department, cur.Contract).reindex(columns=ctypes, fill_value=0)
tab = tab.loc[tab.sum(axis=1).sort_values().index]
fig, ax = plt.subplots(figsize=(9, 4.2)); left = np.zeros(len(tab))
for ct, col in zip(ctypes, ["#1F6F78", "#5DA9B0", "#E8B04B", "#D98C5F"]):
    ax.barh(tab.index, tab[ct], left=left, color=col, label=ct); left += tab[ct].values
ax.legend(frameon=False, ncol=4, loc="lower right", bbox_to_anchor=(1, 1.0))
ax.set_xlabel("Employees"); ax.set_title(f"{len(cur)} employees on 31 Dec 2026 by department and contract", loc="left", fontweight="bold", pad=24)
fig.tight_layout(); fig.savefig(HERE / "charts/3_headcount_by_department.png", dpi=150); plt.close(fig)

tth = rec.groupby("Department").TTH.mean().sort_values()
fig, ax = plt.subplots(figsize=(9, 3.8))
ax.barh(tth.index, tth.values, color="#5DA9B0")
for i, v in enumerate(tth.values): ax.text(v + .8, i, f"{v:.0f} d", va="center", fontsize=9)
ax.set_xlabel("Days from job opened to offer accepted")
ax.set_title(f"Average time to hire: {rec.TTH.mean():.0f} days", loc="left", fontweight="bold")
fig.tight_layout(); fig.savefig(HERE / "charts/4_time_to_hire.png", dpi=150); plt.close(fig)
