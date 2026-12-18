"""
Renewable energy cost benchmark for Germany: utility-scale solar PV, onshore wind and battery storage (BESS).
Data: real public figures, typed in by hand from Fraunhofer ISE, IRENA, BloombergNEF and Destatis
(see data/cost_data_sources.csv, every row says where in the source it comes from).
Creates: energy_cost_benchmark.xlsx (with live Excel formulas), charts/ and results_summary.txt
"""
import pandas as pd
import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from pathlib import Path

HERE = Path(__file__).parent
CHARTS = HERE / "charts"; CHARTS.mkdir(exist_ok=True)
data = pd.read_csv(HERE / "data/cost_data_sources.csv")
cpi = pd.read_csv(HERE / "data/germany_cpi.csv").set_index("year")["cpi_2020_100"]
data["mid"] = (data["low"] + data["high"]) / 2

PV, WIND, BESS = "Solar PV (utility-scale)", "Onshore wind", "Battery storage (utility-scale)"
COLORS = {PV: "#257de0", WIND: "#f47230", BESS: "#00b894"}   # one fixed colour per technology
SHORT = {PV: "Solar PV", WIND: "Onshore wind", BESS: "Battery (BESS)"}
out = []                                                    # lines for results_summary.txt
def say(text=""): print(text); out.append(text)

# ---------- 1. German CAPEX trend, before and after inflation ----------
# Older studies are in the prices of their own year. I convert them to 2024 euros with the German CPI,
# so that 2018, 2021 and 2024 can be compared fairly ("real" = after inflation).
capex = data[(data.region == "Germany") & (data.metric == "CAPEX")].copy()
capex["cpi"] = capex["year"].map(cpi)
capex["mid_real_2024"] = capex["mid"] * cpi[2024] / capex["cpi"]
say("1) GERMANY CAPEX (Fraunhofer ISE midpoints), nominal vs. real 2024 euros")
for tech, g in capex.groupby("technology", sort=False):
    g = g.set_index("year")
    unit = g["unit"].iloc[0]
    for y, r in g.iterrows():
        say(f"   {SHORT[tech]:15s} {y}: {r['low']:.0f}-{r['high']:.0f} {unit}, mid {r['mid']:.0f} nominal = {r['mid_real_2024']:.0f} in 2024 EUR")
    first = g.index.min()
    nom = g.loc[2024, "mid"] / g.loc[first, "mid"] - 1
    real = g.loc[2024, "mid_real_2024"] / g.loc[first, "mid_real_2024"] - 1
    say(f"   -> {first} to 2024: {nom:+.0%} nominal, {real:+.0%} after inflation")
say(f"   German prices rose {cpi[2024]/cpi[2021]-1:.1%} from 2021 to 2024 (CPI {cpi[2021]} -> {cpi[2024]})")

# ---------- 2. Long-term global trend (IRENA, BNEF) ----------
say("\n2) GLOBAL LONG-TERM TREND")
world = data[(data.region == "World") & (data.metric == "CAPEX")].pivot(index="technology", columns="year", values="mid")
for tech, r in world.iterrows():
    say(f"   {SHORT[tech]:15s} installed cost 2010 -> 2024: {r[2010]:,.0f} -> {r[2024]:,.0f} {'USD/kWh' if tech == BESS else 'USD/kW'} ({r[2024]/r[2010]-1:+.0%})")
packs = data[data.metric == "Pack price"]
say("   Battery pack prices (BNEF): " + ", ".join(f"{int(r.year)} {r.mid:.0f}" for r in packs[packs.technology.str.contains('all')].itertuples())
    + f" USD/kWh; stationary storage packs 2025: {packs[packs.technology.str.contains('stationary')].mid.iloc[0]:.0f} USD/kWh")

# ---------- 3. My own simple LCOE model ----------
# LCOE = (yearly capital cost + yearly fixed O&M) / yearly energy + variable O&M
# yearly capital cost = CAPEX x capital recovery factor (CRF), CRF = r / (1 - (1+r)^-n)
def crf(r, n): return r / (1 - (1 + r) ** -n)
def lcoe_ct(capex_kw, opex_fix, opex_var, wacc, years, kwh_per_kw):
    return ((capex_kw * crf(wacc, years) + opex_fix) / kwh_per_kw + opex_var) * 100  # euro cent per kWh

# Inputs: Fraunhofer ISE 2024 (Table 1-3) except energy yield, which is my assumption inside Fraunhofer's range
BASE = {
    PV:   dict(capex_kw=800,  opex_fix=13.3, opex_var=0.0,   wacc=0.035, years=30, kwh_per_kw=1000),
    WIND: dict(capex_kw=1600, opex_fix=32.0, opex_var=0.007, wacc=0.039, years=25, kwh_per_kw=2500),
}
say("\n3) MY SIMPLE LCOE MODEL (Fraunhofer 2024 inputs, midpoint CAPEX)")
lcoe_base = {}
for tech, p in BASE.items():
    lcoe_base[tech] = lcoe_ct(**p)
    fr = data[(data.technology == tech) & (data.metric == "LCOE") & (data.year == 2024)].iloc[0]
    say(f"   {SHORT[tech]:15s} {lcoe_base[tech]:.2f} ct/kWh  (Fraunhofer range {fr.low}-{fr.high} ct/kWh -> {'inside' if fr.low <= lcoe_base[tech] <= fr.high else 'OUTSIDE'})")

# ---------- 4. What drove the cost change 2021 -> 2024: equipment price or interest rate? ----------
say("\n4) COST DRIVERS 2021 -> 2024 (same yield and O&M, only CAPEX and WACC change)")
wacc21 = {PV: 0.025, WIND: 0.0296}
drivers = {}
for tech, p in BASE.items():
    c21_real = capex[(capex.technology == tech) & (capex.year == 2021)]["mid_real_2024"].iloc[0]
    start = lcoe_ct(**{**p, "capex_kw": c21_real, "wacc": wacc21[tech]})
    after_capex = lcoe_ct(**{**p, "wacc": wacc21[tech]})
    end = lcoe_base[tech]
    drivers[tech] = dict(start=start, capex=after_capex - start, wacc=end - after_capex, end=end)
    say(f"   {SHORT[tech]:15s} 2021 setup {start:.2f} ct -> CAPEX effect {after_capex-start:+.2f} ct, "
        f"interest (WACC {wacc21[tech]:.1%} -> {p['wacc']:.1%}) effect {end-after_capex:+.2f} ct -> 2024 {end:.2f} ct")

# ---------- 5. Sensitivity: which input moves the cost most? ----------
say("\n5) SENSITIVITY (change in LCOE, ct/kWh)")
CASES = [("CAPEX ±20%", "capex_kw", 0.8, 1.2, "mult"), ("Energy yield ±20%", "kwh_per_kw", 1.2, 0.8, "mult"),
         ("Interest rate (WACC) ±2 pp", "wacc", -0.02, 0.02, "add"), ("Fixed O&M ±20%", "opex_fix", 0.8, 1.2, "mult")]
sens = {}
for tech, p in BASE.items():
    rows = []
    for label, key, good, bad, how in CASES:
        def run(x): return lcoe_ct(**{**p, key: p[key] * x if how == "mult" else p[key] + x})
        rows.append((label, run(good) - lcoe_base[tech], run(bad) - lcoe_base[tech]))
    sens[tech] = rows
    for label, lo, hi in rows: say(f"   {SHORT[tech]:15s} {label:28s} {lo:+.2f} / {hi:+.2f}")

# ---------- 6. Battery storage: what does it cost in practice? ----------
# Illustrative only. Life, cycles, efficiency and O&M are MY assumptions, not from the sources.
B = dict(capex_kwh=500, years=15, wacc=0.035, cycles=300, opex_pct=0.015, rte=0.85)
b_lo, b_hi = capex[(capex.technology == BESS) & (capex.year == 2024)][["low", "high"]].iloc[0]
b_year = B["capex_kwh"] * crf(B["wacc"], B["years"]) + B["capex_kwh"] * B["opex_pct"]
b_ct = b_year / B["cycles"] * 100
say("\n6) BATTERY STORAGE (BESS)")
say(f"   Fraunhofer 2024 CAPEX {b_lo:.0f}-{b_hi:.0f} EUR/kWh = EUR {b_lo/1000:.1f}-{b_hi/1000:.1f} m per MWh of storage")
say(f"   Example 10 MW / 20 MWh project (2-hour battery): EUR {20*b_lo/1000:.0f}-{20*b_hi/1000:.0f} m")
say(f"   Rough storage cost: {b_ct:.1f} ct per kWh released (EUR {b_ct*10:.0f}/MWh), excluding the cost of the charging power")

# ---------- 7. Benchmark check for supplier quotes ----------
QUOTES = [(PV, 950, "EUR/kW"), (WIND, 1750, "EUR/kW"), (BESS, 380, "EUR/kWh")]   # example quotes, invented
def status(q, lo, hi): return "Above benchmark: ask for cost breakdown" if q > hi else ("Below benchmark: check scope" if q < lo else "Within benchmark")
say("\n7) QUOTE CHECK (example quotes vs. Fraunhofer 2024 band)")
for tech, q, unit in QUOTES:
    lo, hi = capex[(capex.technology == tech) & (capex.year == 2024)][["low", "high"]].iloc[0]
    say(f"   {SHORT[tech]:15s} quote {q} {unit}: band {lo:.0f}-{hi:.0f} -> {status(q, lo, hi)}")

(HERE / "results_summary.txt").write_text("\n".join(out) + "\n")

# ---------- Charts ----------
plt.rcParams.update({"font.size": 10, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.grid": True, "grid.color": "#e6e6e6", "axes.axisbelow": True})
SRC = "Source: "

# Chart 1: German CAPEX nominal vs real, one panel per technology
fig, axes = plt.subplots(1, 3, figsize=(12, 4))
for ax, tech in zip(axes, [PV, WIND, BESS]):
    g = capex[capex.technology == tech].sort_values("year")
    x = range(len(g)); w = 0.38
    ax.bar([i - w/2 for i in x], g["mid"], w, color=COLORS[tech], alpha=0.45, label="Price of that year")
    ax.bar([i + w/2 for i in x], g["mid_real_2024"], w, color=COLORS[tech], label="In 2024 euros (after inflation)")
    for i, v in zip(x, g["mid_real_2024"]): ax.text(i + w/2, v, f"{v:,.0f}", ha="center", va="bottom", fontsize=9)
    ax.set_xticks(list(x)); ax.set_xticklabels(g["year"])
    ax.set_title(f"{SHORT[tech]} ({g['unit'].iloc[0]})", loc="left", fontsize=11)
handles = [plt.Rectangle((0, 0), 1, 1, color="#888", alpha=0.45), plt.Rectangle((0, 0), 1, 1, color="#888")]
fig.legend(handles, ["Price of that year (light)", "In 2024 euros, after inflation (dark)"], loc="upper right", ncol=2, frameon=False, fontsize=9)
fig.suptitle("Germany: CAPEX midpoint per study, before and after inflation", x=0.01, ha="left", fontweight="bold")
fig.text(0.01, 0.01, SRC + "Fraunhofer ISE LCOE studies 2018, 2021, 2024; Destatis CPI. Battery 2018 not comparable, left out.", fontsize=8, color="#666")
fig.tight_layout(rect=(0, 0.04, 1, 0.95)); fig.savefig(CHARTS / "1_germany_capex_real.png", dpi=150); plt.close(fig)

# Chart 2: global 2010 vs 2024, indexed to 2010 = 100 (one axis for all three)
fig, ax = plt.subplots(figsize=(8, 4.2))
for tech, r in world.iterrows():
    ax.plot([2010, 2024], [100, r[2024] / r[2010] * 100], marker="o", lw=2, ms=8, color=COLORS[tech])
    ax.text(2024.3, r[2024] / r[2010] * 100, f"{SHORT[tech]}: {r[2024]/r[2010]*100-100:+.0f}%", va="center", fontsize=9)
ax.set_xlim(2009, 2029); ax.set_xticks([2010, 2024]); ax.set_ylabel("Installed cost, 2010 = 100")
ax.set_title("Global installed cost fell sharply from 2010 to 2024", loc="left", fontweight="bold")
fig.text(0.01, 0.01, SRC + "IRENA, Renewable Power Generation Costs in 2024 (2025), global weighted averages.", fontsize=8, color="#666")
fig.tight_layout(rect=(0, 0.04, 1, 1)); fig.savefig(CHARTS / "2_global_cost_decline.png", dpi=150); plt.close(fig)

# Chart 3: LCOE ranges Germany 2024 (horizontal range bars)
l24 = data[(data.metric == "LCOE") & (data.year == 2024) & (data.region == "Germany")].sort_values("mid", ascending=False)
fig, ax = plt.subplots(figsize=(9, 4.6))
for i, r in enumerate(l24.itertuples()):
    renew = any(k in r.technology for k in ["PV", "wind"])
    ax.plot([r.low, r.high], [i, i], lw=9, solid_capstyle="round", color="#257de0" if renew else "#9a9a9a")
    ax.text(r.high + 0.8, i, f"{r.low}-{r.high}", va="center", fontsize=8)
for tech in [PV, WIND]:
    ax.plot(lcoe_base[tech], list(l24.technology).index(tech), "D", color="white", mec="black", ms=7)
ax.set_yticks(range(len(l24))); ax.set_yticklabels(l24.technology); ax.set_xlabel("Euro cent per kWh")
ax.set_title("Germany 2024: cost per kWh of new power plants (blue = renewables)", loc="left", fontweight="bold")
fig.text(0.01, 0.01, SRC + "Fraunhofer ISE (2024). White diamond = my own simple LCOE calculation.", fontsize=8, color="#666")
fig.tight_layout(rect=(0, 0.04, 1, 1)); fig.savefig(CHARTS / "3_lcoe_germany_2024.png", dpi=150); plt.close(fig)

# Chart 4: sensitivity tornado, PV and wind
fig, axes = plt.subplots(1, 2, figsize=(11, 3.8), sharex=True)
for ax, tech in zip(axes, [PV, WIND]):
    rows = sorted(sens[tech], key=lambda r: abs(r[2] - r[1]))
    for i, (label, lo, hi) in enumerate(rows):
        ax.barh(i, lo, color=COLORS[tech], alpha=0.4); ax.barh(i, hi, color=COLORS[tech])
        ax.text(hi + (0.05 if hi > 0 else -0.05), i, f"{hi:+.2f}", va="center", ha="left" if hi > 0 else "right", fontsize=8)
        ax.text(lo + (0.05 if lo > 0 else -0.05), i, f"{lo:+.2f}", va="center", ha="left" if lo > 0 else "right", fontsize=8)
    ax.axvline(0, color="black", lw=0.8); ax.set_xlim(-1.5, 1.8)
    ax.set_yticks(range(len(rows))); ax.set_yticklabels([r[0] for r in rows])
    ax.set_title(f"{SHORT[tech]} (base {lcoe_base[tech]:.2f} ct/kWh)", loc="left", fontsize=11)
    ax.set_xlabel("Change in cost per kWh (ct)")
fig.suptitle("What moves the cost per kWh most? (dark = worse case, light = better case)", x=0.01, ha="left", fontweight="bold")
fig.tight_layout(rect=(0, 0, 1, 0.93)); fig.savefig(CHARTS / "4_sensitivity.png", dpi=150); plt.close(fig)

# Chart 5: battery pack prices (BNEF)
pk = packs[packs.technology.str.contains("all")]
fig, ax = plt.subplots(figsize=(8, 4))
ax.bar(pk.year.astype(str), pk.mid, color=COLORS[BESS], width=0.6)
for x, v in zip(pk.year.astype(str), pk.mid): ax.text(x, v, f"${v:,.0f}", ha="center", va="bottom", fontsize=9)
st = packs[packs.technology.str.contains("stationary")].iloc[0]
ax.bar("2025\nstationary", st.mid, color=COLORS[BESS], alpha=0.5, width=0.6, hatch="//", edgecolor="white")
ax.text("2025\nstationary", st.mid, f"${st.mid:.0f}", ha="center", va="bottom", fontsize=9)
ax.set_ylabel("USD per kWh (battery pack)")
ax.set_title("Battery pack prices: down 93% since 2010", loc="left", fontweight="bold")
fig.text(0.01, 0.01, SRC + "BloombergNEF battery price survey, Dec 2025 (via Energy-Storage.news). 2010 in real 2025 USD.", fontsize=8, color="#666")
fig.tight_layout(rect=(0, 0.04, 1, 1)); fig.savefig(CHARTS / "5_battery_pack_prices.png", dpi=150); plt.close(fig)

# ---------- Excel workbook (live formulas) ----------
wb = Workbook()
H = Font(bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor="1F4E78")
INP = PatternFill("solid", fgColor="FFF2CC"); T = Font(bold=True, size=14); B_ = Font(bold=True)
def header(ws, row, values):
    for j, v in enumerate(values, 1):
        c = ws.cell(row=row, column=j, value=v); c.font, c.fill = H, HF
def widths(ws, w):
    for col, x in w.items(): ws.column_dimensions[col].width = x

# Summary
ws = wb.active; ws.title = "Summary"
ws["A1"] = "Renewable energy cost benchmark – Germany (solar PV, onshore wind, battery storage)"; ws["A1"].font = T
ws["A2"] = "Real public data (Fraunhofer ISE, IRENA, BloombergNEF, Destatis). Yellow cells are inputs you can change."
pv_c = capex[(capex.technology == PV)].set_index("year"); wi_c = capex[(capex.technology == WIND)].set_index("year"); bs_c = capex[(capex.technology == BESS)].set_index("year")
findings = [
    "Key findings",
    f"1. Benchmark bands 2024 (Germany): solar PV 700–900 €/kW, onshore wind 1,300–1,900 €/kW, battery 400–600 €/kWh.",
    f"2. After inflation, onshore wind got {1-wi_c.loc[2024,'mid_real_2024']/wi_c.loc[2021,'mid_real_2024']:.0%} cheaper and batteries {1-bs_c.loc[2024,'mid_real_2024']/bs_c.loc[2021,'mid_real_2024']:.0%} cheaper from 2021 to 2024; solar PV CAPEX rose {pv_c.loc[2024,'mid_real_2024']/pv_c.loc[2021,'mid_real_2024']-1:.0%}.",
    f"3. Higher interest rates added {drivers[PV]['wacc']:.2f} ct/kWh to solar and {drivers[WIND]['wacc']:.2f} ct/kWh to wind: for wind this outweighed the lower CAPEX.",
    f"4. My simple model gives {lcoe_base[PV]:.2f} ct/kWh for solar and {lcoe_base[WIND]:.2f} ct/kWh for wind, inside the Fraunhofer ranges.",
    "5. New solar and wind (4–9 ct/kWh) are far cheaper than new gas, coal or nuclear plants (11–49 ct/kWh).",
    "6. Interest rate and energy yield (site quality) move the cost most: a 2 pp higher interest rate hurts more than 20% higher CAPEX.",
    "",
    "Recommendations for cost control",
    "• Use the 2024 bands as a first check for supplier quotes (sheet 'Quote checker'); ask for a cost breakdown when a quote is above the band.",
    "• Always compare costs from different years in the same year's euros (sheet 'Germany CAPEX').",
    "• Track financing cost as closely as equipment cost: it is a major driver of cost per kWh.",
    "• Battery prices are falling fast: re-check BESS budgets every quarter instead of once a year.",
    "• Choose sites with high yield first: yield moves the cost per kWh more than any equipment price.",
]
for i, t in enumerate(findings, 4):
    ws.cell(row=i, column=1, value=t).font = B_ if t in ("Key findings", "Recommendations for cost control") else Font()
widths(ws, {"A": 130})

# Sources (raw data)
ws = wb.create_sheet("Source data")
cols = ["source", "year", "region", "technology", "metric", "low", "high", "unit", "where_in_source"]
header(ws, 1, cols)
for r in data[cols].itertuples(index=False): ws.append(list(r))
ws.freeze_panes = "A2"; widths(ws, {"A": 20, "C": 10, "D": 34, "E": 15, "H": 12, "I": 45})

# CPI
ws = wb.create_sheet("CPI")
header(ws, 1, ["Year", "German CPI (2020=100)"])
for y, v in cpi.items(): ws.append([int(y), float(v)])
ws.append([]); ws.append(["Source: Destatis, table 61111-0001 (annual averages)"])
widths(ws, {"A": 10, "B": 22})
cpi_last = len(cpi) + 1

# Germany CAPEX with formulas
ws = wb.create_sheet("Germany CAPEX")
ws["A1"] = "Germany CAPEX benchmark (Fraunhofer ISE), converted to 2024 euros"; ws["A1"].font = T
header(ws, 3, ["Technology", "Year", "Unit", "Low", "High", "Midpoint", "CPI that year", "Midpoint in 2024 €", "Change vs. previous study (real)", "Per MW / MWh (2024 €, million)"])
row = 4; first_row = {}
for tech in [PV, WIND, BESS]:
    g = capex[capex.technology == tech].sort_values("year")
    first_row[tech] = row
    for k, r in enumerate(g.itertuples()):
        ws.append([SHORT[tech], int(r.year), r.unit, r.low, r.high, f"=AVERAGE(D{row}:E{row})",
                   f"=VLOOKUP(B{row},CPI!$A$2:$B${cpi_last},2,FALSE)",
                   f"=F{row}*VLOOKUP(2024,CPI!$A$2:$B${cpi_last},2,FALSE)/G{row}",
                   "" if k == 0 else f"=H{row}/H{row-1}-1", f"=H{row}/1000"])
        ws[f"I{row}"].number_format = "+0%;-0%"; ws[f"H{row}"].number_format = "#,##0"; ws[f"F{row}"].number_format = "#,##0"
        ws[f"J{row}"].number_format = "0.00"; row += 1
ws.cell(row=row + 1, column=1, value="Battery 2018 is left out: the 2018 study's battery figure covers a different system type, so it is not comparable.")
ws.cell(row=row + 2, column=1, value="1 €/kW = 1,000 €/MW, so 800 €/kW = €0.8 million per MW.")
widths(ws, {"A": 16, "B": 7, "C": 10, "G": 13, "H": 18, "I": 28, "J": 30})
capex_rows = {tech: first_row[tech] + len(capex[capex.technology == tech]) - 1 for tech in first_row}  # 2024 row per tech

# Global trend
ws = wb.create_sheet("Global trend")
ws["A1"] = "Global installed cost and battery pack prices"; ws["A1"].font = T
header(ws, 3, ["Technology", "2010", "2024", "Unit", "Change", "Source"])
for i, (tech, r) in enumerate(world.iterrows(), 4):
    ws.append([SHORT[tech], r[2010], r[2024], "USD/kWh" if tech == BESS else "USD/kW", f"=C{i}/B{i}-1", "IRENA (2025)"])
    ws[f"E{i}"].number_format = "+0%;-0%"
ws.append([]); n = ws.max_row + 1
header(ws, n, ["Battery pack price (BNEF)", "Year", "USD/kWh", "Change vs. year before"])
for k, r in enumerate(packs.itertuples()):
    rr = n + 1 + k
    ws.append([r.technology, int(r.year), r.mid, f"=C{rr}/C{rr-1}-1" if k in (2, 3) else ""])
    ws[f"D{rr}"].number_format = "+0%;-0%"
widths(ws, {"A": 38, "D": 22, "F": 16})

# LCOE calculator
ws = wb.create_sheet("LCOE calculator")
ws["A1"] = "Simple LCOE calculator (levelised cost of electricity)"; ws["A1"].font = T
ws["A2"] = "LCOE = (CAPEX × CRF + fixed O&M) / energy per kW per year + variable O&M.  CRF = r / (1 − (1 + r)^−n)"
header(ws, 4, ["Input", "Solar PV", "Onshore wind", "Unit", "Source"])
inputs = [("CAPEX", "capex_kw", "€/kW", "Fraunhofer 2024, midpoint of band"),
          ("Fixed O&M", "opex_fix", "€/kW/year", "Fraunhofer 2024, Table 2"),
          ("Variable O&M", "opex_var", "€/kWh", "Fraunhofer 2024, Table 2"),
          ("Real WACC (interest rate)", "wacc", "%", "Fraunhofer 2024, Table 3"),
          ("Lifetime", "years", "years", "Fraunhofer 2024, Table 2"),
          ("Energy per kW per year (yield / full-load hours)", "kwh_per_kw", "kWh/kW", "My assumption, inside Fraunhofer range (PV 935–1,280; wind 1,800–3,200)")]
for i, (label, key, unit, src) in enumerate(inputs, 5):
    ws.append([label, BASE[PV][key], BASE[WIND][key], unit, src])
    for c in ("B", "C"):
        ws[f"{c}{i}"].fill = INP
        if key == "wacc": ws[f"{c}{i}"].number_format = "0.0%"
ws.append([])
ws.append(["Capital recovery factor (CRF)", "=B8/(1-(1+B8)^-B9)", "=C8/(1-(1+C8)^-C9)", "", "formula"])
ws.append(["LCOE", "=((B5*B12+B6)/B10+B7)*100", "=((C5*C12+C6)/C10+C7)*100", "ct/kWh", "formula"])
ws.append(["Fraunhofer 2024 range, low", 4.1, 4.3, "ct/kWh", "Fraunhofer 2024"])
ws.append(["Fraunhofer 2024 range, high", 6.9, 9.2, "ct/kWh", "Fraunhofer 2024"])
ws.append(["Check", '=IF(AND(B13>=B14,B13<=B15),"Inside range","Outside range")', '=IF(AND(C13>=C14,C13<=C15),"Inside range","Outside range")'])
for c in ("B", "C"):
    ws[f"{c}12"].number_format = "0.0000"; ws[f"{c}13"].number_format = "0.00"; ws[f"{c}13"].font = B_
ws["A18"] = "Simplified: no degradation, taxes or decommissioning cost, so it is a little lower than Fraunhofer's full model."
widths(ws, {"A": 46, "B": 13, "C": 14, "D": 11, "E": 70})

# Sensitivity (formulas pointing at the calculator)
ws = wb.create_sheet("Sensitivity")
ws["A1"] = "Sensitivity: change in LCOE (ct/kWh) when one input changes"; ws["A1"].font = T
header(ws, 3, ["Change", "Solar PV better", "Solar PV worse", "Wind better", "Wind worse"])
def f_lcoe(col, capex="{c}5", fix="{c}6", var="{c}7", r="{c}8", n="{c}9", y="{c}10"):
    s = "(({capex}*({r}/(1-(1+{r})^-{n}))+{fix})/({y})+{var})*100".format(capex=capex, fix=fix, var=var, r=r, n=n, y=y)
    return s.replace("{c}", "'LCOE calculator'!" + col)
cases_x = [("CAPEX −20% / +20%", dict(capex="{c}5*0.8"), dict(capex="{c}5*1.2")),
           ("Energy yield +20% / −20%", dict(y="{c}10*1.2"), dict(y="{c}10*0.8")),
           ("WACC −2 pp / +2 pp", dict(r="({c}8-0.02)"), dict(r="({c}8+0.02)")),
           ("Fixed O&M −20% / +20%", dict(fix="{c}6*0.8"), dict(fix="{c}6*1.2"))]
for i, (label, good, bad) in enumerate(cases_x, 4):
    vals = [label]
    for col in ("B", "C"):
        base = f"'LCOE calculator'!{col}13"
        vals += [f"={f_lcoe(col, **good)}-{base}", f"={f_lcoe(col, **bad)}-{base}"]
    ws.append(vals)
    for c in "BCDE": ws[f"{c}{i}"].number_format = "+0.00;-0.00"
ws["A9"] = "Reading: a 2 pp higher interest rate raises the cost more than 20% higher CAPEX does."
widths(ws, {"A": 30, "B": 16, "C": 16, "D": 14, "E": 14})

# Cost drivers 2021 -> 2024
ws = wb.create_sheet("Cost drivers 21-24")
ws["A1"] = "What changed the cost per kWh from 2021 to 2024? (CAPEX in 2024 €)"; ws["A1"].font = T
header(ws, 3, ["Step", "Solar PV (ct/kWh)", "Onshore wind (ct/kWh)"])
for lab, k in [("2021: 2021 CAPEX (in 2024 €) and 2021 interest rate", "start"), ("Plus: CAPEX change", "capex"),
               ("Plus: interest rate change (WACC 2.5%→3.5% PV, 2.96%→3.9% wind)", "wacc"), ("Result 2024 (my model)", "end")]:
    ws.append([lab, round(drivers[PV][k], 2), round(drivers[WIND][k], 2)])
ws["A9"] = "Calculated in benchmark.py with the same yield and O&M for both years, so only CAPEX and WACC change."
widths(ws, {"A": 62, "B": 18, "C": 22})

# Battery
ws = wb.create_sheet("Battery storage")
ws["A1"] = "Battery storage (BESS): project cost and rough cost per kWh released"; ws["A1"].font = T
rows_b = [("CAPEX low (Fraunhofer 2024)", b_lo, "€/kWh"), ("CAPEX high (Fraunhofer 2024)", b_hi, "€/kWh"),
          ("Project size: power", 10, "MW"), ("Project size: storage duration", 2, "hours"),
          ("Storage capacity", "=B6*B7", "MWh"), ("Project cost low", "=B4*B8/1000", "€ million"),
          ("Project cost high", "=B5*B8/1000", "€ million"), ("", None, ""),
          ("CAPEX used for cost per kWh", B["capex_kwh"], "€/kWh"), ("Lifetime (my assumption)", B["years"], "years"),
          ("Real WACC", B["wacc"], "%"), ("Full cycles per year (my assumption)", B["cycles"], "cycles"),
          ("O&M per year (my assumption)", B["opex_pct"], "% of CAPEX"),
          ("Yearly cost per kWh of capacity", "=B12*(B14/(1-(1+B14)^-B13))+B12*B16", "€/kWh/year"),
          ("Storage cost per kWh released", "=B17/B15*100", "ct/kWh"),
          ("Note: excludes the cost of the electricity used for charging and ~15% efficiency losses.", None, "")]
header(ws, 3, ["Item", "Value", "Unit"])
for i, (a, b, c) in enumerate(rows_b, 4):
    ws.append([a, b, c])
    if a and ("my assumption" in a or a.startswith(("Project size", "CAPEX used"))): ws[f"B{i}"].fill = INP
ws["B14"].number_format = "0.0%"; ws["B16"].number_format = "0.0%"; ws["B17"].number_format = "0.0"; ws["B18"].number_format = "0.0"
widths(ws, {"A": 46, "B": 12, "C": 14})

# Quote checker
ws = wb.create_sheet("Quote checker")
ws["A1"] = "Quote checker: is a supplier price inside the 2024 benchmark band?"; ws["A1"].font = T
ws["A2"] = "Type a quote in the yellow cell. Example quotes are invented."
header(ws, 4, ["Technology", "Quote", "Unit", "Benchmark low", "Benchmark high", "Benchmark midpoint", "Deviation from midpoint", "Status"])
for i, (tech, q, unit) in enumerate(QUOTES, 5):
    r = capex_rows[tech]
    ws.append([SHORT[tech], q, unit, f"='Germany CAPEX'!D{r}", f"='Germany CAPEX'!E{r}", f"='Germany CAPEX'!F{r}", f"=B{i}/F{i}-1",
               f'=IF(B{i}>E{i},"Above benchmark: ask for cost breakdown",IF(B{i}<D{i},"Below benchmark: check scope","Within benchmark"))'])
    ws[f"B{i}"].fill = INP; ws[f"G{i}"].number_format = "+0%;-0%"
widths(ws, {"A": 16, "B": 10, "C": 10, "D": 15, "E": 15, "F": 18, "G": 22, "H": 40})

# Sources list
ws = wb.create_sheet("Sources")
srcs = [("Fraunhofer ISE (2024): Levelized Cost of Electricity – Renewable Energy Technologies", "https://www.ise.fraunhofer.de/content/dam/ise/en/documents/publications/studies/EN2024_ISE_Study_Levelized_Cost_of_Electricity_Renewable_Energy_Technologies.pdf"),
        ("Fraunhofer ISE (2021): Levelized Cost of Electricity – Renewable Energy Technologies", "https://www.ise.fraunhofer.de/content/dam/ise/en/documents/publications/studies/EN2021_Fraunhofer-ISE_LCOE_Renewable_Energy_Technologies.pdf"),
        ("Fraunhofer ISE (2018): Levelized Cost of Electricity – Renewable Energy Technologies", "https://www.ise.fraunhofer.de/content/dam/ise/en/documents/publications/studies/EN2018_Fraunhofer-ISE_LCOE_Renewable_Energy_Technologies.pdf"),
        ("IRENA (2025): Renewable Power Generation Costs in 2024 – Summary", "https://www.irena.org/-/media/Files/IRENA/Agency/Publication/2025/Jul/IRENA_TEC_RPGC_in_2024_Summary_2025.pdf"),
        ("BloombergNEF battery price survey, Dec 2025, reported by Energy-Storage.news", "https://www.energy-storage.news/li-ion-battery-pack-prices-fell-8-since-last-year-despite-metals-prices-rising-bloombergnef-says/"),
        ("Destatis consumer price index (table 61111-0001); press release 16 Jan 2026", "https://www.destatis.de/DE/Presse/Pressemitteilungen/2026/01/PD26_019_611.html")]
header(ws, 1, ["Source", "Link"])
for s in srcs: ws.append(list(s))
widths(ws, {"A": 85, "B": 120})

for s in wb.worksheets:
    for row_ in s.iter_rows():
        for c in row_: c.alignment = Alignment(vertical="center")
wb.save(HERE / "energy_cost_benchmark.xlsx")
print("\nSaved energy_cost_benchmark.xlsx, charts/ and results_summary.txt")
