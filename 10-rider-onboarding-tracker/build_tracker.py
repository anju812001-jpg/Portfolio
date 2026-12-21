"""Builds the Google-Sheets-ready workbook and the charts.

Steps:
1. python make_sample_data.py      -> data/applicants.csv (fictional riders)
2. node test/run_checks.js         -> runs the Apps Script rules (Logic.gs) on the data
3. python build_tracker.py         -> rider_onboarding_tracker.xlsx + charts/*.png
This script runs steps 1 and 2 itself, so one command is enough.
"""
import json
import subprocess
import sys
from collections import Counter
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
subprocess.run([sys.executable, str(HERE / "make_sample_data.py")], check=True)
subprocess.run(["node", str(HERE / "test" / "run_checks.js")], check=True)
data = json.loads((HERE / "data" / "checked_applicants.json").read_text())
apps, funnel, drafts = data["applicants"], data["funnel"], data["drafts"]

NAVY, TEAL, AMBER, RED, GREY = "#1f3b57", "#2a9d8f", "#e9a23b", "#d1495b", "#9aa5b1"
HEAD = PatternFill("solid", fgColor="1F3B57")
INPUT = PatternFill("solid", fgColor="FFF2CC")
WHITE_BOLD = Font(bold=True, color="FFFFFF")

wb = Workbook()

# --- How to use ---------------------------------------------------------------
ws = wb.active
ws.title = "How to use"
guide = [
    "Rider Onboarding Tracker – Google Sheets + Apps Script",
    "",
    "1. Import this file into Google Sheets (File > Import > Replace spreadsheet).",
    "2. Extensions > Apps Script: paste apps-script/Logic.gs and apps-script/Code.gs, save, reload the sheet.",
    "3. A new menu 'Rider onboarding' appears: Run checks, Update funnel, Create reminder drafts, Install daily trigger.",
    "4. Yellow columns on 'Applicants' are filled by recruiters. Grey columns are filled by the script.",
    "5. Change the Stage dropdown and the script stamps 'Stage since' and 'Last contact' automatically (onEdit).",
    "6. Webhook: Deploy > New deployment > Web app. A job board or form can POST new applicants as JSON (see README).",
    "",
    "Row colours: red = blocker (fix today), amber = action needed, green = on track, grey = closed.",
    "Report date of the sample data: 21 Dec 2026. All applicants are fictional.",
]
for i, line in enumerate(guide, 1):
    ws.cell(i, 1, line)
ws["A1"].font = Font(bold=True, size=14)
ws.column_dimensions["A"].width = 120

# --- Applicants ---------------------------------------------------------------
ws = wb.create_sheet("Applicants")
input_cols = list(apps[0].keys())[:23]
output_cols = ["Missing documents", "Days in stage", "Days since contact", "Priority", "Next action"]
cols = input_cols + output_cols
for j, h in enumerate(cols, 1):
    c = ws.cell(1, j, h)
    c.fill, c.font = HEAD, WHITE_BOLD
    c.alignment = Alignment(wrap_text=True, vertical="top")
for i, a in enumerate(apps, 2):
    for j, h in enumerate(cols, 1):
        v = a[h]
        if h == "Contract hours/week" and v != "":
            v = int(v)
        ws.cell(i, j, v)
        if h in input_cols[8:]:
            ws.cell(i, j).fill = INPUT
widths = {"Name": 14, "Email": 26, "Phone": 17, "City": 16, "Source": 14, "Next action": 60,
          "Missing documents": 40, "Permit type": 16, "Stage": 20, "Last stage": 18}
for j, h in enumerate(cols, 1):
    ws.column_dimensions[get_column_letter(j)].width = widths.get(h, 12)
ws.freeze_panes = "C2"
ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(apps) + 1}"
prio_col = get_column_letter(cols.index("Priority") + 1)
rng = f"A2:{get_column_letter(len(cols))}{len(apps) + 1}"
for p, color in [(1, "F4C7C3"), (2, "FCE8B2"), (3, "D9EAD3"), (4, "EEEEEE")]:
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f"${prio_col}2={p}"], fill=PatternFill("solid", fgColor=color)))

# --- Action list --------------------------------------------------------------
ws = wb.create_sheet("Action list")
todo = sorted([a for a in apps if a["Priority"] in (1, 2)], key=lambda a: (a["Priority"], -(a["Days in stage"] or 0)))
heads = ["Priority", "ID", "Name", "City", "Stage", "Next action", "All flags"]
for j, h in enumerate(heads, 1):
    c = ws.cell(1, j, h)
    c.fill, c.font = HEAD, WHITE_BOLD
for i, a in enumerate(todo, 2):
    for j, h in enumerate(heads, 1):
        ws.cell(i, j, {1: "Blocker", 2: "Action"}[a[h]] if h == "Priority" else a[h])
for j, w in enumerate([10, 8, 14, 16, 22, 70, 90], 1):
    ws.column_dimensions[get_column_letter(j)].width = w
ws.freeze_panes = "A2"

# --- Funnel -------------------------------------------------------------------
ws = wb.create_sheet("Funnel")
for j, h in enumerate(["Stage", "Reached", "Conversion from previous", "Conversion from applied", "Drop-off"], 1):
    c = ws.cell(1, j, h)
    c.fill, c.font = HEAD, WHITE_BOLD
for i, f in enumerate(funnel, 2):
    ws.cell(i, 1, f["stage"]); ws.cell(i, 2, f["reached"])
    ws.cell(i, 3, f["conversionFromPrevious"]).number_format = "0%"
    ws.cell(i, 4, f["conversionFromApplied"]).number_format = "0%"
    ws.cell(i, 5, f["dropOff"])
for j, w in enumerate([24, 10, 24, 24, 10], 1):
    ws.column_dimensions[get_column_letter(j)].width = w

# --- Settings -----------------------------------------------------------------
ws = wb.create_sheet("Settings")
settings = [("followUpDays", 3, "No contact for more than X days -> follow up"),
            ("stuckDays", 7, "More than X days in the same stage -> stuck"),
            ("partnerChaseDays", 5, "Partner app account pending more than X days -> chase partner"),
            ("permitWarningDays", 60, "Residence permit ends within X days -> ask for renewal proof"),
            ("studentMaxHours", 20, "Student permit: max hours per week during the semester (§16b AufenthG)")]
for j, h in enumerate(["Rule", "Value", "Meaning"], 1):
    c = ws.cell(1, j, h)
    c.fill, c.font = HEAD, WHITE_BOLD
for i, (k, v, m) in enumerate(settings, 2):
    ws.cell(i, 1, k); ws.cell(i, 2, v).fill = INPUT; ws.cell(i, 3, m)
ws.column_dimensions["A"].width, ws.column_dimensions["C"].width = 20, 80

# --- Reminder drafts ----------------------------------------------------------
ws = wb.create_sheet("Reminder drafts")
for j, h in enumerate(["To", "Subject", "Body"], 1):
    c = ws.cell(1, j, h)
    c.fill, c.font = HEAD, WHITE_BOLD
for i, dr in enumerate(drafts, 2):
    ws.cell(i, 1, dr["to"]); ws.cell(i, 2, dr["subject"])
    ws.cell(i, 3, dr["body"]).alignment = Alignment(wrap_text=True, vertical="top")
ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 26, 42, 90

wb.save(HERE / "rider_onboarding_tracker.xlsx")

# --- Charts -------------------------------------------------------------------
charts = HERE / "charts"
charts.mkdir(exist_ok=True)
plt.rcParams.update({"font.size": 11, "axes.spines.top": False, "axes.spines.right": False})

# 1 Funnel
fig, ax = plt.subplots(figsize=(10, 5.2))
stages = [f["stage"] for f in funnel][::-1]
reached = [f["reached"] for f in funnel][::-1]
drops = [f["dropOff"] for f in funnel][::-1]
biggest = max(range(len(drops)), key=lambda i: drops[i])
bars = ax.barh(stages, reached, color=[RED if i == biggest else NAVY for i in range(len(stages))])
for i, (b, f) in enumerate(zip(bars, funnel[::-1])):
    label = f"{f['reached']}  ({f['conversionFromApplied']:.0%} of applicants)"
    if f["dropOff"]:
        label += f"   −{f['dropOff']} at this step"
    ax.text(b.get_width() + 1.5, b.get_y() + b.get_height() / 2, label, va="center", fontsize=10)
ax.set_xlim(0, 175)
ax.set_xlabel("Applicants who reached the stage")
ax.set_title("Rider hiring funnel: biggest drop is at document collection", loc="left", fontweight="bold")
plt.tight_layout(); plt.savefig(charts / "1_funnel.png", dpi=130); plt.close()

# 2 What needs action today
def kind(flag):
    for key, name in [("expired", "Permit expired"), ("Student permit", "Student permit > 20 h"),
                      ("documents complete but", "Marked complete, document missing"),
                      ("Request documents", "Documents to request"), ("chase partner", "Partner account pending"),
                      ("Not shift ready", "Bike / gear not ready"), ("Permit ends", "Permit ends ≤ 60 days"),
                      ("follow up", "No contact > 3 days"), ("Stuck", "Stuck > 7 days in a stage")]:
        if key in flag:
            return name
    return "Other"
blocker_kinds = {"Permit expired", "Student permit > 20 h", "Marked complete, document missing"}
cnt = Counter(kind(f) for a in apps for f in a["All flags"].split(" | ") if f)
items = sorted(cnt.items(), key=lambda kv: kv[1])
fig, ax = plt.subplots(figsize=(10, 5.2))
ax.barh([k for k, _ in items], [v for _, v in items],
        color=[RED if k in blocker_kinds else AMBER for k, _ in items])
for i, (_, v) in enumerate(items):
    ax.text(v + 0.4, i, str(v), va="center")
ax.set_xlabel("Number of flags (one applicant can have several)")
ax.set_title("What the daily check flagged on 21 Dec 2026 (red = blocker)", loc="left", fontweight="bold")
plt.tight_layout(); plt.savefig(charts / "2_flags.png", dpi=130); plt.close()

# 3 Languages of applicants
lang = Counter(a["Language"] for a in apps)
items = sorted(lang.items(), key=lambda kv: kv[1])
fig, ax = plt.subplots(figsize=(10, 5))
ax.barh([k for k, _ in items], [v for _, v in items],
        color=[TEAL if k in ("Hindi", "Tamil", "Malayalam", "English") else GREY for k, _ in items])
for i, (_, v) in enumerate(items):
    ax.text(v + 0.3, i, f"{v / len(apps):.0%}", va="center")
ax.set_xlabel("Applicants by preferred language")
ax.set_title("Preferred support language (teal = languages I can support in)", loc="left", fontweight="bold")
plt.tight_layout(); plt.savefig(charts / "3_languages.png", dpi=130); plt.close()

# Summary for the README
summary = {
    "applicants": len(apps),
    "active": funnel[-1]["reached"],
    "blockers": sum(a["Priority"] == 1 for a in apps),
    "actions": sum(a["Priority"] == 2 for a in apps),
    "on_track": sum(a["Priority"] == 3 for a in apps),
    "closed": sum(a["Priority"] == 4 for a in apps),
    "drafts": len(drafts),
    "flags": dict(cnt),
    "funnel": [(f["stage"], f["reached"], round(f["conversionFromPrevious"], 3), f["dropOff"]) for f in funnel],
    "lang_share_hi_ta_ml_en": round(sum(lang[k] for k in ("Hindi", "Tamil", "Malayalam", "English")) / len(apps), 3),
}
(HERE / "results_summary.json").write_text(json.dumps(summary, indent=2))
print(json.dumps(summary, indent=2))
