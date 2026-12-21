"""GPU cloud unit economics: what does one NVIDIA B200 server earn and cost for a European GPU cloud?

Real 2026 inputs (prices, server cost, power, German electricity price) are listed with sources
on the Sources sheet. Everything else is a clearly marked assumption (yellow cells).
Creates: gpu_cloud_unit_economics.xlsx (live formulas), charts/*.png, results_summary.txt
"""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.formatting.rule import ColorScaleRule

HERE = Path(__file__).parent
CHARTS = HERE / "charts"
CHARTS.mkdir(exist_ok=True)

# ---------------------------------------------------------------- inputs
# (key, label, value, number format, source or "Assumption")
INPUTS = [
    ("gpus", "GPUs per server (HGX B200)", 8, "0", "NVIDIA HGX B200 = 8 GPUs per server"),
    ("server", "Server price per 8-GPU B200 server (USD)", 415_000, "#,##0", "Mid of USD 360k-470k, VRLA Tech, Dec 2026"),
    ("extras", "Networking, storage and installation (% of server)", 0.15, "0%", "Assumption"),
    ("life", "Useful life / depreciation (years)", 4, "0", "Assumption (GPU generations change every ~2 years)"),
    ("kw", "IT power per server (kW)", 14, "0.0", "About 14 kW for 8-GPU HGX B200, VRLA Tech, Dec 2026"),
    ("pue", "PUE (total data-centre power / IT power)", 1.2, "0.00", "Assumption (modern European data centre)"),
    ("elec", "Electricity price (EUR per kWh)", 0.179, "0.000", "German industry average 2026: 17.9 ct/kWh, BDEW Strompreisanalyse Oct 2026"),
    ("colo", "Colocation fee (EUR per kW IT per month)", 150, "#,##0", "Assumption (space, cooling, security; power billed separately)"),
    ("fx", "EUR per USD", 0.86, "0.00", "Assumption (exchange rate)"),
    ("p_od", "On-demand price (USD per GPU-hour)", 10.89, "0.00", "Lyceum B200 on-demand list price, getdeploying.com, 21 Dec 2026"),
    ("p_res", "Reserved price (USD per GPU-hour)", 8.87, "0.00", "Lambda B200 reserved cluster 256+ GPUs, computingforgeeks, 14 Dec 2026"),
    ("od_share", "Share of hours sold on-demand", 0.40, "0%", "Assumption"),
    ("util", "Utilisation (billed hours / all hours)", 0.70, "0%", "Assumption"),
    ("decline", "Price decline per year", 0.20, "0%", "Assumption (new GPU generations push prices down)"),
    ("ops", "Operations, support and software (% of revenue)", 0.10, "0%", "Assumption"),
    ("wacc", "Discount rate (WACC)", 0.12, "0%", "Assumption (young company, debt + equity)"),
    ("nodes", "Cluster size (servers)", 64, "0", "Assumption: 64 servers = 512 GPUs"),
]
P = {k: v for k, _, v, _, _ in INPUTS}
HOURS = 8760
YEARS = 4

# ---------------------------------------------------------------- python model (used for charts + check)
def model(p, util=None, price=None, decline=None):
    u = p["util"] if util is None else util
    price1 = p["od_share"] * p["p_od"] + (1 - p["od_share"]) * p["p_res"] if price is None else price
    d = p["decline"] if decline is None else decline
    capex = p["server"] * (1 + p["extras"])
    billed = p["gpus"] * HOURS * u
    power = p["kw"] * p["pue"] * HOURS * p["elec"] / p["fx"]
    colo = p["kw"] * p["colo"] * 12 / p["fx"]
    depr = capex / p["life"]
    years = []
    for t in range(1, YEARS + 1):
        price_t = price1 * (1 - d) ** (t - 1)
        rev = billed * price_t
        opsc = p["ops"] * rev
        ebitda = rev - power - colo - opsc
        years.append(dict(price=price_t, rev=rev, power=power, colo=colo, ops=opsc, ebitda=ebitda,
                          depr=depr, ebit=ebitda - depr))
    cfs = [-capex] + [y["ebitda"] for y in years]
    npv = sum(cf / (1 + p["wacc"]) ** t for t, cf in enumerate(cfs))
    cum = np.cumsum(cfs)
    # break-even utilisation in year 1 (EBIT = 0) and cash break-even (EBITDA = 0)
    per_util_margin = p["gpus"] * HOURS * price1 * (1 - p["ops"])
    be_util = (depr + power + colo) / per_util_margin
    be_cash = (power + colo) / per_util_margin
    cost_per_hr = dict(depr=depr / billed, power=power / billed, colo=colo / billed, ops=p["ops"] * price1)
    return dict(capex=capex, billed=billed, price1=price1, years=years, cfs=cfs, cum=cum, npv=npv,
                be_util=be_util, be_cash=be_cash, cost_per_hr=cost_per_hr, power=power, colo=colo, depr=depr)


def irr(cfs):
    lo, hi = -0.99, 10.0
    f = lambda r: sum(cf / (1 + r) ** t for t, cf in enumerate(cfs))
    if f(lo) * f(hi) > 0:
        return float("nan")
    for _ in range(200):
        mid = (lo + hi) / 2
        if f(lo) * f(mid) <= 0:
            hi = mid
        else:
            lo = mid
    return (lo + hi) / 2


base = model(P)
base_irr = irr(base["cfs"])
payback = next((t for t, c in enumerate(base["cum"]) if c >= 0), None)

# ---------------------------------------------------------------- workbook
HEAD = PatternFill("solid", fgColor="1F3B57")
INPUT = PatternFill("solid", fgColor="FFF2CC")
WB = Font(bold=True, color="FFFFFF")
B = Font(bold=True)
wb = Workbook()

ws = wb.active
ws.title = "Inputs"
ws["A1"] = "GPU cloud unit economics – inputs (yellow = change me)"
ws["A1"].font = Font(bold=True, size=14)
for j, h in enumerate(["Input", "Value", "Source / note"], 1):
    c = ws.cell(3, j, h)
    c.fill, c.font = HEAD, WB
REF = {}
for i, (k, label, v, fmt, src) in enumerate(INPUTS, 4):
    ws.cell(i, 1, label)
    c = ws.cell(i, 2, v)
    c.fill, c.number_format = INPUT, fmt
    ws.cell(i, 3, src)
    REF[k] = f"Inputs!$B${i}"
ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 50, 14, 80
R = REF

# --- Unit economics (year 1, one server)
ws = wb.create_sheet("Unit economics")
ws["A1"] = "One B200 server, year 1"
ws["A1"].font = Font(bold=True, size=14)
rows = [
    ("Hours per year", "=8760", "#,##0"),
    ("Total investment per server (USD)", f"={R['server']}*(1+{R['extras']})", "#,##0"),
    ("Billed GPU-hours per year", f"={R['gpus']}*B3*{R['util']}", "#,##0"),
    ("Blended price (USD per GPU-hour)", f"={R['od_share']}*{R['p_od']}+(1-{R['od_share']})*{R['p_res']}", "0.00"),
    ("Revenue (USD)", "=B5*B6", "#,##0"),
    ("Electricity incl. cooling (USD)", f"={R['kw']}*{R['pue']}*B3*{R['elec']}/{R['fx']}", "#,##0"),
    ("Colocation (USD)", f"={R['kw']}*{R['colo']}*12/{R['fx']}", "#,##0"),
    ("Operations, support, software (USD)", f"={R['ops']}*B7", "#,##0"),
    ("EBITDA (USD)", "=B7-B8-B9-B10", "#,##0"),
    ("EBITDA margin", "=B11/B7", "0%"),
    ("Depreciation (USD)", f"=B4/{R['life']}", "#,##0"),
    ("EBIT (USD)", "=B11-B13", "#,##0"),
    ("", None, None),
    ("Cost per billed GPU-hour: hardware (USD)", "=B13/B5", "0.00"),
    ("Cost per billed GPU-hour: electricity (USD)", "=B8/B5", "0.00"),
    ("Cost per billed GPU-hour: colocation (USD)", "=B9/B5", "0.00"),
    ("Cost per billed GPU-hour: operations (USD)", "=B10/B5", "0.00"),
    ("Full cost per billed GPU-hour (USD)", "=SUM(B16:B19)", "0.00"),
    ("", None, None),
    ("Break-even utilisation (EBIT = 0)", f"=(B13+B8+B9)/({R['gpus']}*B3*B6*(1-{R['ops']}))", "0%"),
    ("Cash break-even utilisation (EBITDA = 0)", f"=(B8+B9)/({R['gpus']}*B3*B6*(1-{R['ops']}))", "0%"),
]
for i, (label, f, fmt) in enumerate(rows, 3):
    ws.cell(i, 1, label)
    if f:
        c = ws.cell(i, 2, f)
        c.number_format = fmt
    if label.startswith(("EBITDA (", "EBIT (", "Full cost", "Break-even")):
        ws.cell(i, 1).font = B
        ws.cell(i, 2).font = B
ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 46, 16

# --- 4-year plan (one server and the cluster)
ws = wb.create_sheet("4-year plan")
ws["A1"] = "4-year cash flow – one server (USD)"
ws["A1"].font = Font(bold=True, size=14)
cols = ["B", "C", "D", "E", "F"]
for j, h in enumerate(["", "Year 0", "Year 1", "Year 2", "Year 3", "Year 4"], 1):
    c = ws.cell(3, j, h)
    c.fill, c.font = HEAD, WB
labels = ["Price per GPU-hour", "Revenue", "Electricity", "Colocation", "Operations", "EBITDA",
          "Investment", "Cash flow", "Cumulative cash flow"]
for i, lab in enumerate(labels, 4):
    ws.cell(i, 1, lab)
UE = "'Unit economics'!"
for j, col in enumerate(cols):
    t = j  # year index
    if t == 0:
        ws[f"{col}10"] = f"=-{UE}$B$4"
        ws[f"{col}11"] = f"={col}10"
        ws[f"{col}12"] = f"={col}11"
        continue
    ws[f"{col}4"] = f"={UE}$B$6*(1-{R['decline']})^({t}-1)"
    ws[f"{col}5"] = f"={UE}$B$5*{col}4"
    ws[f"{col}6"] = f"=-{UE}$B$8"
    ws[f"{col}7"] = f"=-{UE}$B$9"
    ws[f"{col}8"] = f"=-{R['ops']}*{col}5"
    ws[f"{col}9"] = f"=SUM({col}5:{col}8)"
    ws[f"{col}10"] = 0
    ws[f"{col}11"] = f"={col}9+{col}10"
    ws[f"{col}12"] = f"={cols[j-1]}12+{col}11"
for r in range(4, 13):
    for col in cols:
        ws[f"{col}{r}"].number_format = "0.00" if r == 4 else "#,##0"
for r in (9, 11, 12):
    ws.cell(r, 1).font = B
ws["A14"], ws["B14"] = "NPV at WACC (USD)", f"=B11+NPV({R['wacc']},C11:F11)"
ws["A15"], ws["B15"] = "IRR", "=IRR(B11:F11)"
ws["A16"], ws["B16"] = "Payback (first year with cumulative cash ≥ 0)", '=IFERROR(INDEX(C3:F3,MATCH(TRUE,INDEX(C12:F12>=0,0),0)),"not in 4 years")'
ws["A18"], ws["B18"] = "Cluster investment (USD)", f"=B10*-1*{R['nodes']}"
ws["A19"], ws["B19"] = "Cluster revenue year 1 (USD)", f"=C5*{R['nodes']}"
ws["A20"], ws["B20"] = "Cluster EBITDA year 1 (USD)", f"=C9*{R['nodes']}"
ws["A21"], ws["B21"] = "Cluster NPV (USD)", f"=B14*{R['nodes']}"
for cell, fmt in [("B14", "#,##0"), ("B15", "0%"), ("B18", "#,##0"), ("B19", "#,##0"), ("B20", "#,##0"), ("B21", "#,##0")]:
    ws[cell].number_format = fmt
for r in (14, 15, 16, 21):
    ws.cell(r, 1).font = B
ws.column_dimensions["A"].width = 46
for col in cols:
    ws.column_dimensions[col].width = 14

# --- Sensitivity: NPV per server for utilisation x blended price
ws = wb.create_sheet("Sensitivity")
ws["A1"] = "4-year NPV per server (USD) by utilisation (rows) and year-1 blended price per GPU-hour (columns)"
ws["A1"].font = Font(bold=True, size=12)
UTILS = [0.40, 0.50, 0.60, 0.70, 0.80, 0.90]
PRICES = [5, 6, 7, 8, 9, 10, 11]
ws["A3"] = "Utilisation \\ USD/GPU-h"
ws["A3"].font = B
for j, pr in enumerate(PRICES, 2):
    c = ws.cell(3, j, pr)
    c.fill, c.font = HEAD, WB
for i, u in enumerate(UTILS, 4):
    c = ws.cell(i, 1, u)
    c.number_format, c.font = "0%", B
    for j, _ in enumerate(PRICES, 2):
        colL = ws.cell(3, j).column_letter
        terms = []
        for t in range(1, YEARS + 1):
            terms.append(
                f"(({R['gpus']}*8760*$A{i}*{colL}$3*(1-{R['decline']})^{t-1})*(1-{R['ops']})"
                f"-{UE}$B$8-{UE}$B$9)/(1+{R['wacc']})^{t}")
        ws.cell(i, j, f"=-{UE}$B$4+" + "+".join(terms)).number_format = "#,##0"
rng = f"B4:{ws.cell(3, len(PRICES) + 1).column_letter}{3 + len(UTILS)}"
ws.conditional_formatting.add(rng, ColorScaleRule(start_type="num", start_value=-300000, start_color="F4C7C3",
                                                  mid_type="num", mid_value=0, mid_color="FFFFFF",
                                                  end_type="num", end_value=600000, end_color="B7E1CD"))
ws.column_dimensions["A"].width = 24

# --- Sources
ws = wb.create_sheet("Sources")
src = [
    ("Lyceum on-demand GPU prices (B200 USD 10.89, H100 6.19 per GPU-hour)", "https://getdeploying.com/lyceum", "page updated 21 Dec 2026"),
    ("B200 and H100 on-demand and reserved prices by provider", "https://computingforgeeks.com/gpu-cloud-pricing-explained-h100-b200/", "retrieved 14 Dec 2026"),
    ("H100 price ranges hyperscalers vs neoclouds", "https://www.spheron.network/blog/h100-price-per-hour-2026/", "updated 16 Dec 2026 (vendor page)"),
    ("8-GPU HGX B200 server USD 360k-470k, ~14 kW", "https://vrlatech.com/how-much-does-an-ai-server-cost-2026/", "Dec 2026"),
    ("German industrial electricity price 2026: 17.9 ct/kWh", "https://www.bdew.de/media/documents/BDEW_Strompreisanalyse_102026_1.pdf", "BDEW, Oct 2026"),
    ("Lyceum business model (on-demand per second, reserved clusters, API per token; data centres in Paris and Finland)", "https://lyceum.technology/magazine/europe-gpu-cloud-startup/", "updated 26 Oct 2026"),
]
for j, h in enumerate(["What", "Link", "Date"], 1):
    c = ws.cell(1, j, h)
    c.fill, c.font = HEAD, WB
for i, row in enumerate(src, 2):
    for j, v in enumerate(row, 1):
        ws.cell(i, j, v)
ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 70, 70, 28

wb.calculation.fullCalcOnLoad = True
wb.save(HERE / "gpu_cloud_unit_economics.xlsx")

# ---------------------------------------------------------------- charts
NAVY, TEAL, AMBER, RED, GREY, LIGHT = "#1f3b57", "#2a9d8f", "#e9a23b", "#d1495b", "#9aa5b1", "#c9d6e3"
plt.rcParams.update({"font.size": 11, "axes.spines.top": False, "axes.spines.right": False})

# 1 cost stack vs prices
c = base["cost_per_hr"]
parts = [("Hardware (depreciation)", c["depr"], NAVY), ("Electricity", c["power"], AMBER),
         ("Colocation", c["colo"], GREY), ("Operations (10% of price)", c["ops"], TEAL)]
fig, ax = plt.subplots(figsize=(10, 5.4))
left = 0
for name, v, col in parts:
    ax.barh(["Full cost per\nbilled GPU-hour"], [v], left=left, color=col, label=f"{name}: ${v:.2f}")
    left += v
ax.text(left + 0.1, 0, f"${left:.2f}", va="center", fontweight="bold")
for x, lab, col in [(P["p_res"], "Reserved\n$8.87", TEAL), (P["p_od"], "Lyceum on-demand\n$10.89", RED),
                    (7.00, "Cheapest B200\non-demand $7.00", GREY)]:
    ax.axvline(x, color=col, ls="--", lw=1.5)
    ax.text(x, 0.48, lab, ha="center", va="bottom", fontsize=9, color=col, bbox=dict(facecolor="white", edgecolor="none", pad=1))
ax.set_xlim(0, 12.5)
ax.set_ylim(-0.5, 0.9)
ax.set_xlabel("USD per billed GPU-hour (B200, 70% utilisation, year 1)")
ax.set_title(f"A billed B200 hour costs about ${left:.2f}; hardware is {c['depr']/left:.0%} of it", loc="left", fontweight="bold")
ax.legend(loc="lower right", fontsize=9, frameon=False)
plt.tight_layout(); plt.savefig(CHARTS / "1_cost_per_gpu_hour.png", dpi=130); plt.close()

# 2 break-even utilisation vs price
prices = np.linspace(4, 12, 81)
be = [model(P, price=p)["be_util"] for p in prices]
fig, ax = plt.subplots(figsize=(10, 5.2))
ax.plot(prices, [min(b, 1.2) for b in be], color=NAVY, lw=2.5)
ax.fill_between(prices, [min(b, 1.2) for b in be], 1.2, color=TEAL, alpha=0.12)
ax.scatter([base["price1"]], [base["be_util"]], color=RED, zorder=5)
ax.annotate(f"Base case: ${base['price1']:.2f}/h → break-even at {base['be_util']:.0%} utilisation",
            (base["price1"], base["be_util"]), xytext=(base["price1"] - 3.6, base["be_util"] + 0.35),
            arrowprops=dict(arrowstyle="->", color=RED), color=RED)
ax.axhline(P["util"], color=GREY, ls=":", lw=1.2)
ax.text(4.05, P["util"] + 0.02, "assumed utilisation 70%", color=GREY, fontsize=9)
ax.set_ylim(0, 1.2)
ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0))
ax.set_xlabel("Year-1 blended price (USD per GPU-hour)")
ax.set_ylabel("Utilisation needed to cover all costs")
ax.text(9.5, 0.9, "profitable", color=TEAL, fontsize=11)
ax.set_title("Lower prices need much higher utilisation to break even", loc="left", fontweight="bold")
plt.tight_layout(); plt.savefig(CHARTS / "2_break_even_utilisation.png", dpi=130); plt.close()

# 3 cumulative cash flow scenarios
scen = [("Prices fall 10% a year", 0.10, TEAL), ("Base: 20% a year", 0.20, NAVY), ("Prices fall 35% a year", 0.35, RED)]
fig, ax = plt.subplots(figsize=(10, 5.2))
scen_out = {}
for name, d, col in scen:
    m = model(P, decline=d)
    scen_out[name] = m
    ax.plot(range(YEARS + 1), m["cum"] / 1000, marker="o", color=col, lw=2.5,
            label=f"{name}: NPV ${m['npv']/1000:,.0f}k")
ax.axhline(0, color="black", lw=0.8)
ax.set_xticks(range(YEARS + 1))
ax.set_xticklabels([f"Year {t}" for t in range(YEARS + 1)])
ax.set_ylabel("Cumulative cash flow per server (USD thousand)")
ax.set_title("One B200 server pays back in year 2, even if prices fall 35% a year", loc="left", fontweight="bold")
ax.legend(frameon=False, loc="upper left")
plt.tight_layout(); plt.savefig(CHARTS / "3_cash_flow_scenarios.png", dpi=130); plt.close()

# 4 NPV heatmap
grid = np.array([[model(P, util=u, price=p)["npv"] for p in PRICES] for u in UTILS])
fig, ax = plt.subplots(figsize=(10, 5.2))
vmax = np.abs(grid).max()
im = ax.imshow(grid / 1000, cmap="RdYlGn", vmin=-vmax / 1000, vmax=vmax / 1000, aspect="auto")
for i in range(len(UTILS)):
    for j in range(len(PRICES)):
        ax.text(j, i, f"{grid[i, j]/1000:,.0f}k", ha="center", va="center", fontsize=9)
ax.set_xticks(range(len(PRICES)))
ax.set_xticklabels([f"${p}" for p in PRICES])
ax.set_yticks(range(len(UTILS)))
ax.set_yticklabels([f"{u:.0%}" for u in UTILS])
ax.set_xlabel("Year-1 blended price per GPU-hour")
ax.set_ylabel("Utilisation")
ax.set_title("4-year NPV per server (USD): utilisation matters as much as price", loc="left", fontweight="bold")
plt.colorbar(im, ax=ax, label="NPV (USD thousand)")
plt.tight_layout(); plt.savefig(CHARTS / "4_npv_sensitivity.png", dpi=130); plt.close()

# ---------------------------------------------------------------- summary
y1 = base["years"][0]
lines = [
    "GPU CLOUD UNIT ECONOMICS – one NVIDIA B200 server (8 GPUs), base case",
    f"Investment per server: USD {base['capex']:,.0f}",
    f"Year-1 blended price: USD {base['price1']:.2f} per GPU-hour, billed GPU-hours {base['billed']:,.0f}",
    f"Year-1 revenue USD {y1['rev']:,.0f}, EBITDA USD {y1['ebitda']:,.0f} ({y1['ebitda']/y1['rev']:.0%}), EBIT USD {y1['ebit']:,.0f}",
    "Cost per billed GPU-hour: " + ", ".join(f"{k} {v:.2f}" for k, v in base["cost_per_hr"].items())
    + f" = {sum(base['cost_per_hr'].values()):.2f} USD",
    f"Break-even utilisation (EBIT=0): {base['be_util']:.1%}; cash break-even: {base['be_cash']:.1%}",
    f"4-year NPV per server at {P['wacc']:.0%}: USD {base['npv']:,.0f}; IRR {base_irr:.0%}; payback in year {payback}",
    f"Cluster of {P['nodes']} servers ({P['nodes']*P['gpus']} GPUs): investment USD {base['capex']*P['nodes']:,.0f}, "
    f"year-1 revenue USD {y1['rev']*P['nodes']:,.0f}, NPV USD {base['npv']*P['nodes']:,.0f}",
    "Scenarios (price decline per year): " + "; ".join(f"{n}: NPV {m['npv']:,.0f}, IRR {irr(m['cfs']):.0%}" for n, m in scen_out.items()),
    f"At USD 7.00 (cheapest B200 on-demand) and 70% utilisation: NPV {model(P, price=7.0)['npv']:,.0f}, break-even utilisation {model(P, price=7.0)['be_util']:.0%}",
    f"At 50% utilisation and base price: NPV {model(P, util=0.5)['npv']:,.0f}",
]
(HERE / "results_summary.txt").write_text("\n".join(lines) + "\n")
print("\n".join(lines))
