"""
Budget vs. actual (Soll-Ist) variance report for a fictional Berlin bakery-café chain, FY2026.
Creates: budget_vs_actual_2026.xlsx (with live Excel formulas) + charts.
Data: SAMPLE data, generated with a fixed seed so the results are reproducible.
"""
import numpy as np, pandas as pd
import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, LineChart, Reference
from pathlib import Path

HERE = Path(__file__).parent
rng = np.random.default_rng(42)
months = pd.date_range("2026-01-01", periods=12, freq="MS").strftime("%b")
branches = ["Mitte", "Kreuzberg", "Friedrichshain"]
season = np.array([0.85, 0.85, 0.95, 1.0, 1.05, 1.05, 1.0, 0.95, 1.05, 1.05, 1.1, 1.2])
base_rev = {"Mitte": 62000, "Kreuzberg": 48000, "Friedrichshain": 41000}

rows = []
for b in branches:
    for i, m in enumerate(months):
        rev_b = base_rev[b] * season[i]
        # story: Friedrichshain underperforms from May (construction site), energy prices spike in Q4, Mitte beats plan in summer
        f = 1 + rng.normal(0, 0.03)
        if b == "Friedrichshain" and i >= 4: f -= 0.12
        if b == "Mitte" and 5 <= i <= 8: f += 0.08
        rev_a = rev_b * f
        lines = {
            "Revenue":        (rev_b, rev_a),
            "Cost of goods":  (rev_b * 0.32, rev_a * (0.32 + rng.normal(0.01, 0.01))),
            "Staff costs":    (rev_b * 0.30, rev_b * 0.30 * (1 + rng.normal(0.02, 0.02))),
            "Rent":           ({"Mitte": 9500, "Kreuzberg": 7200, "Friedrichshain": 6400}[b],) * 2,
            "Energy":         (2600, 2600 * (1.25 if i >= 9 else 1 + rng.normal(0.02, 0.04))),
            "Marketing":      (1200, 1200 * (1 + rng.normal(0, 0.15))),
        }
        for k, (bud, act) in lines.items():
            rows.append(dict(Branch=b, Month=m, MonthNo=i + 1, Line=k, Budget=round(bud), Actual=round(act)))
df = pd.DataFrame(rows)
df.to_csv(HERE / "data_budget_actual_2026.csv", index=False)

# ---------- Excel ----------
wb = Workbook()
hdr = Font(bold=True, color="FFFFFF"); fill = PatternFill("solid", fgColor="1F4E78")
red = PatternFill("solid", fgColor="F8CBAD"); green = PatternFill("solid", fgColor="C6EFCE")
eur = '#,##0 "€";[Red]-#,##0 "€"'; pct = '0.0%;[Red]-0.0%'

ws = wb.active; ws.title = "Data"
ws.append(list(df.columns))
for r in df.itertuples(index=False): ws.append(list(r))
for c in ws[1]: c.font, c.fill = hdr, fill
ws.freeze_panes = "A2"

cost_lines = ["Cost of goods", "Staff costs", "Rent", "Energy", "Marketing"]
lines = ["Revenue"] + cost_lines

def summary_sheet(title, branch_filter):
    s = wb.create_sheet(title)
    s["A1"] = f"Budget vs. actual FY2026 – {title}"; s["A1"].font = Font(bold=True, size=14)
    s.append([]); s.append(["Line", "Budget", "Actual", "Variance €", "Variance %", "Comment"])
    for c in s[3]: c.font, c.fill = hdr, fill
    for i, ln in enumerate(lines, start=4):
        crit = f',Data!$A:$A,"{branch_filter}"' if branch_filter else ""
        s.cell(i, 1, ln)
        s.cell(i, 2, f'=SUMIFS(Data!$E:$E,Data!$D:$D,"{ln}"{crit})')
        s.cell(i, 3, f'=SUMIFS(Data!$F:$F,Data!$D:$D,"{ln}"{crit})')
        # favourable = positive: revenue above plan, costs below plan
        s.cell(i, 4, f"=C{i}-B{i}" if ln == "Revenue" else f"=B{i}-C{i}")
        s.cell(i, 5, f"=D{i}/B{i}")
        s.cell(i, 6, f'=IF(ABS(E{i})>0.05,IF(E{i}<0,"Unfavourable >5%: investigate","Favourable >5%"),"Within 5% tolerance")')
    r = 4 + len(lines)
    s.cell(r, 1, "Operating profit").font = Font(bold=True)
    s.cell(r, 2, f"=B4-SUM(B5:B{r-1})"); s.cell(r, 3, f"=C4-SUM(C5:C{r-1})")
    s.cell(r, 4, f"=C{r}-B{r}"); s.cell(r, 5, f"=D{r}/B{r}")
    s.cell(r + 1, 1, "Profit margin"); s.cell(r + 1, 2, f"=B{r}/B4"); s.cell(r + 1, 3, f"=C{r}/C4")
    for row in s.iter_rows(min_row=4, max_row=r + 1, min_col=2, max_col=4):
        for c in row: c.number_format = eur
    for row in s.iter_rows(min_row=4, max_row=r, min_col=5, max_col=5):
        for c in row: c.number_format = pct
    for c in (s.cell(r + 1, 2), s.cell(r + 1, 3)): c.number_format = pct
    s.conditional_formatting.add(f"E4:E{r}", CellIsRule(operator="lessThan", formula=["-0.05"], fill=red))
    s.conditional_formatting.add(f"E4:E{r}", CellIsRule(operator="greaterThan", formula=["0.05"], fill=green))
    s.column_dimensions["A"].width = 20; s.column_dimensions["F"].width = 50
    for col in "BCDE": s.column_dimensions[col].width = 14
    s.cell(r + 3, 1, "Red = more than 5% unfavourable, green = more than 5% favourable. Positive variance = good for profit.").font = Font(italic=True)
    return s

summary_sheet("Total", None)
for b in branches: summary_sheet(b, b)

# Monthly profit trend sheet
m = wb.create_sheet("Monthly trend")
m.append(["Month", "Budget profit", "Actual profit", "Variance €"])
for c in m[1]: c.font, c.fill = hdr, fill
for i, mo in enumerate(months, start=2):
    m.cell(i, 1, mo)
    for col, src in ((2, "E"), (3, "F")):
        m.cell(i, col, f'=SUMIFS(Data!${src}:${src},Data!$C:$C,{i-1},Data!$D:$D,"Revenue")'
                       f'-SUMIFS(Data!${src}:${src},Data!$C:$C,{i-1})+SUMIFS(Data!${src}:${src},Data!$C:$C,{i-1},Data!$D:$D,"Revenue")')
    m.cell(i, 4, f"=C{i}-B{i}")
    for col in (2, 3, 4): m.cell(i, col).number_format = eur
ch = LineChart(); ch.title = "Monthly operating profit: budget vs actual"; ch.height, ch.width = 8, 18
ch.add_data(Reference(m, min_col=2, max_col=3, min_row=1, max_row=13), titles_from_data=True)
ch.set_categories(Reference(m, min_col=1, min_row=2, max_row=13)); m.add_chart(ch, "F2")

# ---------- pandas results for README + charts ----------
def profit(frame, col):
    rev = frame.loc[frame.Line == "Revenue", col].sum(); return rev - frame.loc[frame.Line != "Revenue", col].sum()
summary = []
for b in branches + ["Total"]:
    f = df if b == "Total" else df[df.Branch == b]
    rb, ra = f.loc[f.Line == "Revenue", "Budget"].sum(), f.loc[f.Line == "Revenue", "Actual"].sum()
    pb, pa = profit(f, "Budget"), profit(f, "Actual")
    summary.append([b, rb, ra, (ra - rb) / rb, pb, pa, pa - pb, pa / ra])
sm = pd.DataFrame(summary, columns=["Branch", "Rev budget", "Rev actual", "Rev var %", "Profit budget", "Profit actual", "Profit var €", "Actual margin"])
sm.to_csv(HERE / "results_summary.csv", index=False)
print(sm.round(3).to_string(index=False))

lv = df.groupby("Line")[["Budget", "Actual"]].sum()
lv["Var €"] = np.where(lv.index == "Revenue", lv.Actual - lv.Budget, lv.Budget - lv.Actual)
lv["Var %"] = lv["Var €"] / lv.Budget
print(lv.round(3))

# Commentary sheet (management summary)
c = wb.create_sheet("Management summary", 0)
c["A1"] = "Management summary – FY2026 budget vs. actual"; c["A1"].font = Font(bold=True, size=14)
t = sm[sm.Branch == "Total"].iloc[0]
notes = [
    f"Operating profit {t['Profit actual']:,.0f} € vs plan {t['Profit budget']:,.0f} € ({t['Profit var €']:+,.0f} €). Revenue {t['Rev var %']:+.1%} vs plan.",
    "Friedrichshain: revenue clearly below plan from May (sample story: road works outside the branch reduced walk-in customers). Action: delivery-app listing and local promotion.",
    "Mitte: beat plan in summer (tourist season). Action: plan higher summer staffing and stock next year.",
    "Energy: about 25% above budget in Q4 after a tariff increase. Action: renegotiate contract, check fixed-price offers.",
    "Cost of goods ran about 1 point above the 32% target. Action: review waste and supplier prices.",
    "Recommendation: move to a rolling forecast updated monthly instead of a fixed annual budget.",
]
for i, n in enumerate(notes, start=3): c.cell(i, 1, f"• {n}")
c.column_dimensions["A"].width = 120
c.cell(10, 1, "Data is fictional sample data created for this portfolio project.").font = Font(italic=True)

# ---------- Revenue drivers: volume (traffic) vs price/mix (average ticket) ----------
drv = []
rng2 = np.random.default_rng(7)
for b in branches:
    for i, mo in enumerate(months):
        r = df[(df.Branch == b) & (df.MonthNo == i + 1) & (df.Line == "Revenue")].iloc[0]
        p_b = 6.50
        p_a = round(p_b * (1 + rng2.normal(0.025, 0.01)), 2)   # price increase in 2026 passed to customers
        t_b = round(r.Budget / p_b); t_a = round(r.Actual / p_a)
        drv.append([b, mo, i + 1, t_b, t_a, p_b, p_a])
dv = pd.DataFrame(drv, columns=["Branch", "Month", "MonthNo", "Transactions budget", "Transactions actual", "Avg ticket budget", "Avg ticket actual"])
dv.to_csv(HERE / "data_revenue_drivers_2026.csv", index=False)
d = wb.create_sheet("Revenue drivers")
d["A1"] = "Revenue variance split: volume effect (customers) vs price effect (average ticket)"; d["A1"].font = Font(bold=True, size=13)
cols = ["Branch", "Transactions budget", "Transactions actual", "Avg ticket budget", "Avg ticket actual",
        "Revenue budget", "Revenue actual", "Volume effect €", "Price effect €", "Total variance €"]
for j, c in enumerate(cols, 1):
    cell = d.cell(3, j, c); cell.font, cell.fill = hdr, fill
dd_ = wb.create_sheet("Drivers data")
dd_.append(list(dv.columns))
for r in dv.itertuples(index=False): dd_.append(list(r))
for c in dd_[1]: c.font, c.fill = hdr, fill
for i, b in enumerate(branches + ["Total"], start=4):
    crit = f',\'Drivers data\'!$A:$A,"{b}"' if b != "Total" else ""
    d.cell(i, 1, b)
    if b != "Total":
        d.cell(i, 2, f"=SUMIFS('Drivers data'!$D:$D{crit})")
        d.cell(i, 3, f"=SUMIFS('Drivers data'!$E:$E{crit})")
    else:
        d.cell(i, 2, "=SUM(B4:B6)"); d.cell(i, 3, "=SUM(C4:C6)")
    d.cell(i, 6, f"=B{i}*D{i}" if b != "Total" else "=SUM(F4:F6)")
    d.cell(i, 4, 6.5 if b != "Total" else "=F7/B7")
    if b != "Total":
        d.cell(i, 5, f"=SUMPRODUCT(('Drivers data'!$A$2:$A$37=\"{b}\")*'Drivers data'!$E$2:$E$37*'Drivers data'!$G$2:$G$37)/C{i}")
    else:
        d.cell(i, 5, "=G7/C7")
    d.cell(i, 7, f"=C{i}*E{i}" if b != "Total" else "=SUM(G4:G6)")
    d.cell(i, 8, f"=(C{i}-B{i})*D{i}" if b != "Total" else "=SUM(H4:H6)")
    d.cell(i, 9, f"=(E{i}-D{i})*C{i}" if b != "Total" else "=SUM(I4:I6)")
    d.cell(i, 10, f"=H{i}+I{i}")
    for j in (2, 3): d.cell(i, j).number_format = "#,##0"
    for j in (4, 5): d.cell(i, j).number_format = '0.00 "€"'
    for j in range(6, 11): d.cell(i, j).number_format = eur
d.cell(9, 1, "Volume effect = (actual customers - budget customers) x budget ticket. Price effect = (actual ticket - budget ticket) x actual customers.").font = Font(italic=True)
d.cell(10, 1, "Reading: if price effect is positive but volume effect is negative, the price increase was passed on but fewer customers came.").font = Font(italic=True)
for j in range(1, 11): d.column_dimensions[chr(64 + j)].width = 17

vol = ((dv["Transactions actual"] - dv["Transactions budget"]) * dv["Avg ticket budget"]).groupby(dv.Branch).sum()
prc = ((dv["Avg ticket actual"] - dv["Avg ticket budget"]) * dv["Transactions actual"]).groupby(dv.Branch).sum()
print("\nVolume effect:", vol.round(0).to_dict()); print("Price effect:", prc.round(0).to_dict())
pd.DataFrame({"Volume effect €": vol.round(0), "Price effect €": prc.round(0)}).to_csv(HERE / "results_revenue_drivers.csv")

# ---------- KPI sheet ----------
k = wb.create_sheet("KPIs")
k.append(["KPI", "Budget", "Actual", "Comment"])
for c in k[1]: c.font, c.fill = hdr, fill
k.append(["Cost of goods ratio (% of revenue)", "='Total'!B5/'Total'!B4", "='Total'!C5/'Total'!C4", "Target 32%"])
k.append(["Staff cost ratio (% of revenue)", "='Total'!B6/'Total'!B4", "='Total'!C6/'Total'!C4", "Target 30%"])
k.append(["Prime cost ratio (goods + staff)", "=B2+B3", "=C2+C3", "Industry rule of thumb: keep below ~65%"])
k.append(["Operating margin", "='Total'!B11", "='Total'!C11", ""])
k.append(["Revenue per customer (avg ticket)", "='Revenue drivers'!D7", "='Revenue drivers'!E7", ""])
k.append(["Break-even revenue per year (fixed costs / contribution margin)",
          "=('Total'!B6+'Total'!B7+'Total'!B8+'Total'!B9)/(1-'Total'!B5/'Total'!B4)",
          "=('Total'!C6+'Total'!C7+'Total'!C8+'Total'!C9)/(1-'Total'!C5/'Total'!C4)",
          "Staff, rent, energy, marketing treated as fixed (simplification)"])
for r in range(2, 6):
    for c in (2, 3): k.cell(r, c).number_format = "0.0%"
for c in (2, 3): k.cell(6, c).number_format = '0.00 "€"'; k.cell(7, c).number_format = eur
k.column_dimensions["A"].width = 60; k.column_dimensions["D"].width = 50
for c in "BC": k.column_dimensions[c].width = 16

from openpyxl.workbook.properties import CalcProperties
wb.calculation = CalcProperties(fullCalcOnLoad=True)
wb.save(HERE / "budget_vs_actual_2026.xlsx")

# charts
plt.rcParams.update({"axes.spines.top": False, "axes.spines.right": False})
fig, ax = plt.subplots(figsize=(9, 4.5))
x = np.arange(len(branches)); s3 = sm[sm.Branch != "Total"]
ax.bar(x - 0.2, s3["Profit budget"], 0.4, label="Budget", color="#9fb7d9")
ax.bar(x + 0.2, s3["Profit actual"], 0.4, label="Actual", color="#1f4e78")
ax.set_xticks(x, branches); ax.set_title("Operating profit FY2026 by branch (€)"); ax.legend()
fig.tight_layout(); fig.savefig(HERE / "charts" / "profit_by_branch.png", dpi=120)

fig, ax = plt.subplots(figsize=(9, 4.5))
v = lv.drop("Revenue")["Var €"].sort_values()
v = pd.concat([lv.loc[["Revenue"], "Var €"], v])
ax.barh(v.index, v.values, color=["#2e8b57" if x >= 0 else "#c0392b" for x in v.values])
ax.axvline(0, color="black", lw=0.8); ax.set_title("Variance by line, FY2026 (€, positive = good for profit)")
fig.tight_layout(); fig.savefig(HERE / "charts" / "variance_by_line.png", dpi=120)
