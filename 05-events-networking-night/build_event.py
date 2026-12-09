"""
"Connect Berlin": networking night for international students and Berlin startups (120 guests).
Creates event_plan.xlsx (project plan, budget with formulas, run sheet, risk register, sponsor packages,
registration funnel) and feedback_survey_analysis.xlsx + charts.
Survey and registration data are SIMULATED for practice.
"""
import numpy as np, pandas as pd
import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.chart import BarChart, Reference
from openpyxl.workbook.properties import CalcProperties
from pathlib import Path
HERE = Path(__file__).parent
rng = np.random.default_rng(11)
hdr = Font(bold=True, color="FFFFFF"); fill = PatternFill("solid", fgColor="5B2C6F")
eur = '#,##0 "€";[Red]-#,##0 "€"'
wb = Workbook()

def header(ws, row, cols, widths=None):
    for j, c in enumerate(cols, 1):
        cell = ws.cell(row, j, c); cell.font, cell.fill = hdr, fill
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    if widths:
        for j, w in enumerate(widths, 1): ws.column_dimensions[chr(64 + j)].width = w

# Overview
ov = wb.active; ov.title = "Overview"
ov["A1"] = "Connect Berlin – International Students x Startups Networking Night"; ov["A1"].font = Font(bold=True, size=14)
info = [
    ("Date / time", "Thursday 22 April 2027, 18:00–21:30"),
    ("Venue", "Coworking event space, Kreuzberg (capacity 150, step-free access, near U-Bahn)"),
    ("Goal", "Help international students find working-student jobs and internships; help startups meet English-speaking talent"),
    ("Audience", "100 students (Viadrina, TU, HU, FU, HTW, Berlin business schools) + 20 startup representatives"),
    ("Format", "Welcome, 3 lightning talks, startup speed-meeting (6-minute rounds), open networking with food"),
    ("Success KPIs", "≥110 attendees, show-up rate ≥70%, NPS ≥ +40, ≥8 sponsors/partners, ≥30 follow-up interviews reported after 4 weeks, budget break-even"),
    ("Team", "Event lead (me), 2 co-organisers, 6 volunteers"),
    ("Language", "English (German-friendly)"),
]
for i, (k, v) in enumerate(info, 3):
    ov.cell(i, 1, k).font = Font(bold=True); ov.cell(i, 2, v)
ov.column_dimensions["A"].width = 18; ov.column_dimensions["B"].width = 120
ov.cell(13, 1, "Fictional event plan created as a portfolio project. Registration and survey data are simulated.").font = Font(italic=True)

# Project plan (12 weeks, Gantt-style)
pp = wb.create_sheet("Project plan")
tasks = [
    ("Define goals, audience, KPIs, budget draft", "Concept", 1, 1, "Event lead"),
    ("Book venue & sign contract", "Venue", 1, 2, "Event lead"),
    ("Sponsor deck & outreach to 25 startups/companies", "Partners", 2, 6, "Event lead"),
    ("Partner with university career services & student clubs", "Partners", 2, 4, "Co-organiser 1"),
    ("Speakers: invite 3 lightning-talk speakers", "Programme", 3, 5, "Co-organiser 2"),
    ("Branding, Luma registration page, Canva templates", "Marketing", 3, 4, "Co-organiser 2"),
    ("Social media & LinkedIn campaign, newsletter", "Marketing", 4, 11, "Co-organiser 2"),
    ("Catering, drinks, AV & photographer quotes and booking", "Logistics", 5, 7, "Co-organiser 1"),
    ("Speed-meeting design, table plan, name badges", "Programme", 7, 9, "Event lead"),
    ("Volunteer recruitment & briefing", "Team", 8, 11, "Co-organiser 1"),
    ("Reminder emails (7 days, 1 day, 3 hours)", "Marketing", 11, 12, "Co-organiser 2"),
    ("Final run sheet, risk check, venue walk-through", "Logistics", 11, 12, "Event lead"),
    ("EVENT DAY", "Event", 12, 12, "All"),
    ("Feedback survey, thank-you emails, photos, sponsor report", "Follow-up", 13, 14, "Event lead"),
]
header(pp, 1, ["Task", "Workstream", "Start week", "End week", "Owner"] + [f"W{w}" for w in range(1, 15)],
       [52, 13, 10, 10, 15] + [4.5] * 14)
gfill = PatternFill("solid", fgColor="AF7AC5"); efill = PatternFill("solid", fgColor="C0392B")
for i, (t, ws_, s, e, o) in enumerate(tasks, 2):
    for j, v in enumerate([t, ws_, s, e, o], 1): pp.cell(i, j, v)
    for w in range(s, e + 1):
        pp.cell(i, 5 + w).fill = efill if t == "EVENT DAY" else gfill
pp.freeze_panes = "B2"

# Budget with formulas
bd = wb.create_sheet("Budget")
header(bd, 1, ["Category", "Item", "Qty", "Unit €", "Total €", "Notes"], [14, 46, 8, 10, 12, 60])
income = [("Income", "Gold sponsor (logo, 3-min talk, booth)", 2, 1000, "Target: HR-tech / fintech startups"),
          ("Income", "Silver sponsor (logo, booth table)", 4, 400, ""),
          ("Income", "Partner (in-kind: drinks / venue discount)", 3, 0, "Value counted as cost reduction"),
          ("Income", "Student tickets (early bird €5 / regular €8, avg €6)", 100, 6, "Small fee reduces no-shows"),
          ("Income", "University career service contribution", 1, 750, "")]
costs = [("Cost", "Venue hire (4.5 h incl. setup)", 1, 1200, "Partner discount 20% included"),
         ("Cost", "Catering: finger food per person", 125, 12, "Incl. vegetarian/vegan, halal options"),
         ("Cost", "Drinks: soft drinks, beer, alcohol-free options", 125, 5, ""),
         ("Cost", "AV: microphone, projector, technician", 1, 350, ""),
         ("Cost", "Photographer (3 h)", 1, 300, "Photos for sponsor report & social media"),
         ("Cost", "Name badges, table numbers, signage, print", 1, 180, ""),
         ("Cost", "Paid social ads (LinkedIn / Instagram)", 1, 250, ""),
         ("Cost", "Speaker & volunteer thank-you gifts", 9, 20, ""),
         ("Cost", "Luma / payment fees (≈5% of ticket income)", 1, 30, ""),
         ("Cost", "Contingency (≈7%)", 1, 300, "")]
r = 2
for row in income + costs:
    cat, item, q, u, note = row
    bd.cell(r, 1, cat); bd.cell(r, 2, item); bd.cell(r, 3, q); bd.cell(r, 4, u); bd.cell(r, 5, f"=C{r}*D{r}"); bd.cell(r, 6, note)
    bd.cell(r, 4).number_format = eur; bd.cell(r, 5).number_format = eur; r += 1
last = r - 1
bd.cell(r + 1, 2, "Total income").font = Font(bold=True); bd.cell(r + 1, 5, f'=SUMIF(A2:A{last},"Income",E2:E{last})')
bd.cell(r + 2, 2, "Total costs").font = Font(bold=True); bd.cell(r + 2, 5, f'=SUMIF(A2:A{last},"Cost",E2:E{last})')
bd.cell(r + 3, 2, "Result (income - costs)").font = Font(bold=True); bd.cell(r + 3, 5, f"=E{r+1}-E{r+2}")
bd.cell(r + 4, 2, "Cost per attendee (planned 120)"); bd.cell(r + 4, 5, f"=E{r+2}/120")
bd.cell(r + 5, 2, "Break-even: tickets needed at planned price (other income as planned)")
bd.cell(r + 5, 5, f"=MAX(0,ROUNDUP((E{r+2}-(E{r+1}-E5))/D5,0))")
for k in range(1, 5): bd.cell(r + k, 5).number_format = eur
bd.conditional_formatting.add(f"E{r+3}", CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor="F8CBAD")))
bd.conditional_formatting.add(f"E{r+3}", CellIsRule(operator="greaterThanOrEqual", formula=["0"], fill=PatternFill("solid", fgColor="C6EFCE")))

# Run sheet
rs = wb.create_sheet("Run sheet")
header(rs, 1, ["Time", "Duration", "What happens", "Owner", "Equipment / notes"], [8, 10, 60, 18, 55])
run = [("14:00", "120 min", "Venue setup: tables, speed-meeting stations 1-20, signage, registration desk", "Co-organiser 1 + 4 volunteers", "Table plan printed, numbered table cards"),
       ("16:00", "30 min", "AV check: mic, slides, music, Wi-Fi password on screen", "Event lead + technician", "Laptop, HDMI/USB-C adapters, clicker"),
       ("16:30", "30 min", "Volunteer briefing: roles, emergency exits, FAQ", "Event lead", "Briefing sheet, first-aid kit location"),
       ("17:00", "30 min", "Startup reps arrive, booth setup", "Co-organiser 2", "Sponsor checklist, roll-ups"),
       ("17:30", "30 min", "Catering delivered and set up; final walk-through", "Co-organiser 1", "Allergen labels"),
       ("18:00", "30 min", "Doors open: check-in via Luma QR, name badges (colour = student / startup)", "2 volunteers at desk", "Tablets, spare badges, walk-in list"),
       ("18:30", "10 min", "Welcome & purpose of the evening", "Event lead (host)", "Mic 1, slide 1-3"),
       ("18:40", "25 min", "3 lightning talks (7 min each): 'How I got my Werkstudent job', startup hiring, German workplace culture", "Speakers", "Timer on stage, slides on host laptop"),
       ("19:05", "50 min", "Startup speed-meeting: students rotate every 6 min, bell signal", "Event lead + 3 volunteers", "Bell, rotation plan, 20 stations"),
       ("19:55", "5 min", "Group photo + sponsor thank-you", "Photographer", ""),
       ("20:00", "75 min", "Open networking, food & drinks; 'ask me about jobs' badges for recruiters", "All volunteers", "Feedback QR code on tables"),
       ("21:15", "15 min", "Closing: thank-you, survey QR, next event date", "Event lead", "Slide with QR"),
       ("21:30", "60 min", "Teardown, deposit returns, lost & found", "All", "Bin bags, checklist"),
       ("Next day", "", "Thank-you emails + survey reminder; photos to sponsors within 48 h", "Event lead", "Email templates")]
for i, row in enumerate(run, 2):
    for j, v in enumerate(row, 1): rs.cell(i, j, v).alignment = Alignment(wrap_text=True, vertical="top")

# Risk register
rk = wb.create_sheet("Risk register")
header(rk, 1, ["Risk", "Likelihood (1-5)", "Impact (1-5)", "Score", "Mitigation", "Owner"], [42, 12, 12, 8, 70, 16])
risks = [("High no-show rate (free events often 40-50%)", 4, 4, "€5-8 ticket, reminders at 7 d / 1 d / 3 h, waiting list, overbook 15%"),
         ("Too few startups → students feel no value", 3, 5, "Confirm ≥15 startups by week 8, else switch format to panel + workshop"),
         ("Sponsor drops out", 2, 4, "Contingency budget, sign agreements with payment before week 9"),
         ("Speaker cancels on the day", 2, 3, "Back-up speaker from own team, 2 extra slides prepared"),
         ("Catering late or wrong dietary options", 2, 3, "Confirm 48 h before, labels, emergency budget for pizza"),
         ("Over capacity / fire safety", 2, 5, "Hard cap 150 incl. staff, check-in count, exits briefed"),
         ("AV / Wi-Fi failure", 3, 3, "Test at 16:00, backup laptop and slides on USB, mobile hotspot"),
         ("Low diversity of universities", 3, 2, "Partner with 6+ career services and student clubs"),
         ("Data protection (GDPR) for guest list & photos", 2, 4, "Consent checkbox in Luma, 'no photo' lanyard option, delete data after 6 months")]
for i, (t, l, im, m) in enumerate(risks, 2):
    rk.cell(i, 1, t); rk.cell(i, 2, l); rk.cell(i, 3, im); rk.cell(i, 4, f"=B{i}*C{i}"); rk.cell(i, 5, m)
    rk.cell(i, 6, "Event lead" if i % 2 else "Co-organiser 1")
    for j in (1, 5): rk.cell(i, j).alignment = Alignment(wrap_text=True, vertical="top")
rk.conditional_formatting.add(f"D2:D{len(risks)+1}", ColorScaleRule(start_type="num", start_value=1, start_color="C6EFCE",
                                                                   mid_type="num", mid_value=8, mid_color="FFEB84",
                                                                   end_type="num", end_value=20, end_color="F8696B"))

# Sponsor packages
sp = wb.create_sheet("Sponsor packages")
header(sp, 1, ["Package", "Price", "Benefits", "Target sponsors"], [12, 10, 80, 50])
for i, row in enumerate([("Gold", 1000, "Logo on all materials, 3-min stage pitch, booth, CV book of opted-in attendees (GDPR consent), LinkedIn feature post", "Scale-ups hiring working students (fintech, HR-tech, mobility)"),
                         ("Silver", 400, "Logo on website & slides, booth table in speed-meeting", "Seed/Series A startups, agencies"),
                         ("Partner", 0, "In-kind: drinks, venue discount, prizes; logo on slides", "Drinks brands, coworking spaces, language schools")], 2):
    for j, v in enumerate(row, 1): sp.cell(i, j, v).alignment = Alignment(wrap_text=True, vertical="top")
    sp.cell(i, 2).number_format = eur

# Registration funnel (simulated)
fn = wb.create_sheet("Registration funnel")
header(fn, 1, ["Week", "Page views", "Registrations (cum.)", "Conversion page→registration"], [18, 12, 20, 26])
views = np.array([300, 480, 650, 800, 900, 650, 950, 1250])
regs = np.cumsum((views * rng.normal(0.025, 0.004, 8)).round())
for i, (v, rg) in enumerate(zip(views, regs), 2):
    fn.cell(i, 1, f"{10 - i} weeks before" if i < 9 else "Event week"); fn.cell(i, 2, int(v)); fn.cell(i, 3, int(rg))
    fn.cell(i, 4, f"=(C{i}-IF(ROW()=2,0,C{i-1}))/B{i}" if i > 2 else f"=C{i}/B{i}"); fn.cell(i, 4).number_format = "0.0%"
registered, attended = int(regs[-1]), 0
attended = int(round(registered * 0.74))
fn.cell(11, 1, "Registered"); fn.cell(11, 3, registered)
fn.cell(12, 1, "Checked in"); fn.cell(12, 3, attended)
fn.cell(13, 1, "Show-up rate"); fn.cell(13, 3, "=C12/C11"); fn.cell(13, 3).number_format = "0%"
wb.calculation = CalcProperties(fullCalcOnLoad=True)
wb.save(HERE / "event_plan.xlsx")
print(f"Registered {registered}, attended {attended}")

# ---------------- Feedback survey (simulated) ----------------
n = 64
nps_raw = rng.choice(range(0, 11), n, p=[0, 0, .01, .01, .02, .04, .06, .12, .22, .26, .26])
items = {"Speed-meeting with startups": 4.4, "Lightning talks": 3.9, "Venue & atmosphere": 4.3,
         "Food & drinks": 3.6, "Registration & check-in": 4.5, "Time for open networking": 3.7}
sat = pd.DataFrame({k: np.clip(np.round(rng.normal(m, 0.8, n)), 1, 5).astype(int) for k, m in items.items()})
sat["NPS score"] = nps_raw
sat["Group"] = rng.choice(["Student", "Startup"], n, p=[0.83, 0.17])
sat["Got at least one contact for a job/interview"] = rng.choice(["Yes", "No"], n, p=[0.62, 0.38])
themes = ["Wanted more time per startup", "Great format, please repeat", "More vegan food", "Talks were too long",
          "Met a startup I will apply to", "Room got loud during networking", "Would like a CV check corner",
          "Clear organisation, friendly volunteers"]
sat["Comment theme"] = rng.choice(themes, n, p=[.17, .2, .1, .09, .16, .1, .08, .1])
prom = (sat["NPS score"] >= 9).mean(); detr = (sat["NPS score"] <= 6).mean(); nps = (prom - detr) * 100
means = sat[list(items)].mean().sort_values()
theme_counts = sat["Comment theme"].value_counts()
with pd.ExcelWriter(HERE / "feedback_survey_analysis.xlsx", engine="openpyxl") as xw:
    pd.DataFrame([["Responses", n], ["Response rate (of attendees)", f"{n / attended:.0%}"], ["Promoters (9-10)", f"{prom:.0%}"],
                  ["Detractors (0-6)", f"{detr:.0%}"], ["NPS", f"{nps:+.0f}"],
                  ["Got job/interview contact", f"{(sat.iloc[:, 8] == 'Yes').mean():.0%}"]],
                 columns=["Metric", "Value"]).to_excel(xw, sheet_name="Summary", index=False)
    means.round(2).rename("Average (1-5)").to_excel(xw, sheet_name="Satisfaction")
    theme_counts.rename("Mentions").to_excel(xw, sheet_name="Comment themes")
    sat.to_excel(xw, sheet_name="Raw responses", index=False)
print(f"Responses {n} ({n/attended:.0%}), NPS {nps:+.0f}, promoters {prom:.0%}, detractors {detr:.0%}")
print(means.round(2)); print(theme_counts)
print("Job contact yes:", (sat.iloc[:, 8] == "Yes").mean())

plt.rcParams.update({"axes.spines.top": False, "axes.spines.right": False})
fig, ax = plt.subplots(figsize=(9, 4.5))
ax.barh(means.index, means.values, color=["#c0392b" if v < 4 else "#5b2c6f" for v in means.values])
ax.set_xlim(1, 5); ax.axvline(4, ls="--", color="grey"); ax.set_title("Guest satisfaction by element (1-5, simulated)")
fig.tight_layout(); fig.savefig(HERE / "charts" / "1_satisfaction.png", dpi=120); plt.close(fig)
fig, ax = plt.subplots(figsize=(9, 4.5))
ax.barh(theme_counts.index[::-1], theme_counts.values[::-1], color="#af7ac5"); ax.set_title("What guests said (comment themes)")
fig.tight_layout(); fig.savefig(HERE / "charts" / "2_comment_themes.png", dpi=120); plt.close(fig)
fig, ax = plt.subplots(figsize=(7, 4))
ax.bar(["Promoters\n(9-10)", "Passives\n(7-8)", "Detractors\n(0-6)"], [prom * 100, (1 - prom - detr) * 100, detr * 100],
       color=["#2e8b57", "#b0b7c3", "#c0392b"]); ax.set_ylabel("% of responses"); ax.set_title(f"Net Promoter Score: {nps:+.0f}")
fig.tight_layout(); fig.savefig(HERE / "charts" / "3_nps.png", dpi=120); plt.close(fig)
