"""
SME credit check for a fictional Berlin lender ("Kiezkapital"), which offers revenue-based financing
to small businesses. 20 made-up businesses apply in December 2026 and share 6 months of bank statements
(June to November 2026).

Creates sme_credit_check.xlsx (applications, KYC checks, beneficial owners, bank transactions,
monthly cash flow, risk score and decision, one-page credit memo, dashboard) and the PNG charts in charts/.
All businesses, people and numbers are SIMULATED for practice. KYC rules follow the German
Money Laundering Act (GwG) in simplified form, see the "Settings & rules" sheet.
"""
from datetime import date, timedelta
from pathlib import Path
import numpy as np, pandas as pd
import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.properties import CalcProperties

HERE = Path(__file__).parent
(HERE / "charts").mkdir(exist_ok=True)
rng = np.random.default_rng(7)
DECISION_DATE = date(2026, 12, 15)
MONTHS = [date(2026, m, 1) for m in range(6, 12)]          # June .. November 2026
def mend(d): return (date(d.year, d.month + 1, 1) if d.month < 12 else date(d.year + 1, 1, 1)) - timedelta(1)

# ---------------------------------------------------------------- styles (same look as project 08)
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
    ws.row_dimensions[row].height = 45
    ws.freeze_panes = ws.cell(row + 1, 3)

def title(ws, text, sub=None):
    ws["A1"] = text; ws["A1"].font = Font(bold=True, size=14, color=TEAL)
    if sub: ws["A2"] = sub; ws["A2"].font = Font(italic=True, color="666666")

def colour_words(ws, rng_, good, mid, bad):
    first = rng_.split(":")[0]
    for words, fill in ((good, green_fill), (mid, amber_fill), (bad, red_fill)):
        for w in words:
            ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'ISNUMBER(SEARCH("{w}",{first}))'], fill=fill))

# ---------------------------------------------------------------- the 20 applicants
# R = monthly sales in June, g = monthly growth, sd = noise, season = factor per month Jun..Nov,
# m = operating cash margin, debt = monthly repayment of an existing loan, miss = months with a returned
# direct debit, inj = owner deposits {month index: €}, open = balance on 1 June
FLAT = [1] * 6
B = [
 dict(name="Café Lindenblüte UG", form="UG (haftungsbeschränkt)", ind="Café", dist="Friedrichshain", founded=date(2021, 4, 1),
      dir="Lena Hoffmann", ch="Card terminal", req=25000, purp="New espresso machine and terrace", R=27000, g=.025, sd=.04, season=FLAT, m=.13, debt=0, miss=[], open=21000),
 dict(name="Spätkauf Am Ufer", form="Einzelunternehmen", ind="Convenience store", dist="Kreuzberg", founded=date(2017, 9, 1),
      dir="Emre Kaya", ch="Cash + card", req=10000, purp="Stock for Christmas", R=17500, g=.0, sd=.06, season=FLAT, m=.05, debt=0, miss=[], open=6200),
 dict(name="Fahrradwerk Kreuzberg GmbH", form="GmbH", ind="Bike shop and repair", dist="Kreuzberg", founded=date(2015, 3, 1),
      dir="Jonas Weber", ch="Card terminal", req=30000, purp="Spring stock 2027", R=44000, g=0, sd=.05, season=[1.15, 1.2, 1.05, .9, .75, .6], m=.08, debt=900, miss=[], open=38000),
 dict(name="Nordlicht Naturkosmetik GmbH", form="GmbH", ind="Online shop (cosmetics)", dist="Neukölln", founded=date(2020, 1, 1),
      dir="Sofia Rossi", ch="Online marketplace", req=60000, purp="Inventory and ads for Q1", R=52000, g=.05, sd=.06, season=FLAT, m=.11, debt=0, miss=[], open=48000),
 dict(name="Pixelbrot Studio GbR", form="GbR", ind="Design agency", dist="Wedding", founded=date(2019, 6, 1),
      dir="Mei Chen", ch="Customer invoices", req=20000, purp="Bridge late client payments", R=21000, g=0, sd=.40, season=FLAT, m=.0, debt=0, miss=[4], open=4000),
 dict(name="Bäckerei Aydın", form="Einzelunternehmen", ind="Bakery", dist="Moabit", founded=date(2012, 2, 1),
      dir="Mustafa Aydın", ch="Cash + card", req=15000, purp="New oven", R=31000, g=.005, sd=.04, season=FLAT, m=.09, debt=0, miss=[], open=17000),
 dict(name="Lotus Thai Imbiss UG", form="UG (haftungsbeschränkt)", ind="Takeaway restaurant", dist="Schöneberg", founded=date(2022, 5, 1),
      dir="Niran Saetang", ch="Delivery platforms", req=15000, purp="Pay overdue supplier bills", R=19000, g=-.06, sd=.07, season=FLAT, m=-.06, debt=650, miss=[2, 3, 4, 5], open=2500),
 dict(name="Kiez Kids Spielwaren GmbH", form="GmbH", ind="Toy shop", dist="Prenzlauer Berg", founded=date(2018, 10, 1),
      dir="Hannah Becker", ch="Card terminal + online", req=35000, purp="Christmas stock", R=26000, g=.03, sd=.05, season=[.9, .85, .95, 1.0, 1.15, 1.35], m=.09, debt=0, miss=[], open=22000),
 dict(name="Sauber & Co Gebäudereinigung GmbH", form="GmbH", ind="Office cleaning", dist="Lichtenberg", founded=date(2016, 7, 1),
      dir="Tobias Schulz", ch="Customer invoices", req=40000, purp="Two new vans", R=61000, g=.01, sd=.05, season=FLAT, m=.08, debt=4500, miss=[], open=30000),
 dict(name="Vinyl Vault Records", form="Einzelunternehmen", ind="Record shop", dist="Friedrichshain", founded=date(2019, 3, 1),
      dir="Paul Krüger", ch="Card terminal + online", req=8000, purp="Stock", R=9800, g=-.03, sd=.12, season=FLAT, m=-.04, debt=0, miss=[2, 4], open=2600),
 dict(name="Urban Roots Gartenbau GmbH", form="GmbH", ind="Gardening services", dist="Pankow", founded=date(2014, 4, 1),
      dir="Clara Wolf", ch="Customer invoices", req=25000, purp="Winter salaries", R=48000, g=0, sd=.06, season=[1.25, 1.2, 1.1, 1.0, .8, .55], m=.07, debt=1500, miss=[], open=26000),
 dict(name="Blitz Kurier UG", form="UG (haftungsbeschränkt)", ind="Bike courier", dist="Mitte", founded=date(2021, 8, 1),
      dir="Omar Haddad", ch="Customer invoices", req=20000, purp="Cargo bikes", R=33000, g=.02, sd=.06, season=FLAT, m=.08, debt=0, miss=[], open=15000),
 dict(name="Atelier Lindqvist Mode GmbH", form="GmbH", ind="Fashion boutique", dist="Charlottenburg", founded=date(2019, 11, 1),
      dir="Ida Lindqvist", ch="Card terminal", req=30000, purp="Spring collection", R=23000, g=-.015, sd=.07, season=FLAT, m=.02, debt=0, miss=[5], open=7000),
 dict(name="TechFix Repair Hub GmbH", form="GmbH", ind="Phone and laptop repair", dist="Neukölln", founded=date(2020, 9, 1),
      dir="Ivan Petrov", ch="Card terminal", req=20000, purp="Spare parts stock", R=29000, g=.015, sd=.05, season=FLAT, m=.10, debt=0, miss=[], open=18000),
 dict(name="Glow Beauty Lounge UG", form="UG (haftungsbeschränkt)", ind="Beauty salon", dist="Steglitz", founded=date(2021, 2, 1),
      dir="Aylin Demir", ch="Card terminal", req=12000, purp="Renovation", R=14000, g=-.03, sd=.08, season=FLAT, m=.0, debt=400, miss=[4], open=3500),
 dict(name="Brauerei Wolkenbruch GmbH", form="GmbH", ind="Craft brewery and taproom", dist="Wedding", founded=date(2016, 5, 1),
      dir="Felix Hartmann", ch="Card terminal + invoices", req=120000, purp="New brewing tank", R=58000, g=.01, sd=.05, season=[1.15, 1.2, 1.05, .95, .9, 1.0], m=.12, debt=0, miss=[], open=55000),
 dict(name="Yoga Raum Prenzlberg", form="Einzelunternehmen", ind="Yoga studio", dist="Prenzlauer Berg", founded=date(2018, 1, 1),
      dir="Ananya Iyer", ch="Online subscriptions", req=10000, purp="Second room", R=16000, g=.02, sd=.04, season=FLAT, m=.10, debt=0, miss=[], open=11000),
 dict(name="FreshBox Meal Prep GmbH", form="GmbH", ind="Meal delivery", dist="Tempelhof", founded=date(2022, 3, 1),
      dir="David Klein", ch="Online subscriptions", req=45000, purp="Marketing push", R=36000, g=-.08, sd=.06, season=FLAT, m=-.04, debt=2500, miss=[2, 3, 5], open=9000,
      inj={1: 15000, 3: 18000, 5: 12000}),
 dict(name="Haus & Hof Handwerk GmbH", form="GmbH", ind="Building repairs", dist="Spandau", founded=date(2011, 8, 1),
      dir="Erik Lange", ch="Customer invoices", req=30000, purp="Tools and materials", R=41000, g=.01, sd=.14, season=FLAT, m=.09, debt=1100, miss=[], open=24000),
 dict(name="Nomad Coffee Roasters GmbH", form="GmbH", ind="Coffee roaster (online)", dist="Kreuzberg", founded=date(2026, 3, 1),
      dir="Diego Morales", ch="Online shop", req=25000, purp="Roasting machine", R=12000, g=.12, sd=.06, season=FLAT, m=.04, debt=0, miss=[], open=30000),
]
for i, b in enumerate(B, 1): b["id"] = f"B{i:02d}"

# ---------------------------------------------------------------- KYC case file (what the onboarding team collected)
reg = {"GmbH": "HRB", "UG (haftungsbeschränkt)": "HRB", "Einzelunternehmen": "Trade licence", "GbR": "Trade licence"}
for i, b in enumerate(B):
    b.update(id_doc=["Personalausweis", "Passport", "Residence permit + passport"][i % 3],
             id_exp=date(2028 + i % 6, 1 + (i * 5) % 12, 10), name_match="Yes",
             reg_type=reg[b["form"]], reg_no=(f"HRB {200000 + i * 7919 % 90000} B" if reg[b["form"]] == "HRB" else f"Gewerbe {b['dist'][:3].upper()}-{4100 + i * 37}"),
             reg_status="Active", addr="Yes", tr=("Yes" if reg[b["form"]] == "HRB" else "n/a"),
             holder=b["name"], stated_rev=None, close_adj=0)
# owners: (name, role, share, ID verified, screening)
OWN = {b["id"]: [(b["dir"], "Owner" if b["form"] == "Einzelunternehmen" else "Managing director + shareholder", 1.0, "Yes", "Clear")] for b in B}
OWN["B01"] = [("Lena Hoffmann", "Managing director + shareholder", .6, "Yes", "Clear"), ("Jan Hoffmann", "Shareholder", .4, "Yes", "Clear")]
OWN["B03"] = [("Jonas Weber", "Managing director + shareholder", .5, "Yes", "Clear"), ("Kwame Mensah", "Shareholder", .5, "Yes", "Clear")]
OWN["B04"] = [("Sofia Rossi", "Managing director + shareholder", .55, "Yes", "Clear"), ("Greta Werner", "Shareholder", .3, "Yes", "Clear"), ("Angel investors (12 people)", "Shareholders", .15, "n/a", "Clear")]
OWN["B05"] = [("Mei Chen", "Managing partner", .25, "Yes", "Clear"), ("Noah Wagner", "Partner", .25, "Yes", "Clear"),
              ("Zeynep Aksoy", "Partner", .25, "Yes", "Clear"), ("Luca Bianchi", "Partner", .25, "Yes", "Clear")]
OWN["B09"] = [("Tobias Schulz", "Managing director", .0, "Yes", "Clear"), ("Schulz Familien Holding GmbH (via Tobias and Maja Schulz)", "Shareholder (company)", 1.0, "n/a", "Clear"),
              ("Tobias Schulz (indirect, via holding)", "Indirect shareholder", .5, "Yes", "Clear"), ("Maja Schulz (indirect, via holding)", "Indirect shareholder", .5, "Yes", "Clear")]
OWN["B12"] = [("Omar Haddad", "Managing director + shareholder", .45, "Yes", "Clear"), ("Karim Saleh", "Shareholder", .45, "No", "Clear"), ("Fatima Rahman", "Shareholder", .10, "No", "Clear")]
OWN["B14"] = [("Ivan Petrov", "Managing director + shareholder", .7, "Yes", "Potential match"), ("Marta Nowak", "Shareholder", .3, "Yes", "Clear")]
OWN["B16"] = [("Felix Hartmann", "Managing director + shareholder", .4, "Yes", "Clear"), ("Simon Keller", "Shareholder", .35, "Yes", "Clear"), ("Rosa Ortega", "Shareholder", .25, "Yes", "Clear")]
OWN["B18"] = [("David Klein", "Managing director + shareholder", .8, "Yes", "Clear"), ("Leon Schmitt", "Shareholder", .2, "Yes", "Clear")]
OWN["B19"] = [("Erik Lange", "Managing director + shareholder", .5, "Yes", "Clear"), ("Frida Jensen", "Shareholder", .4, "Yes", "Clear")]   # shares only add up to 90%
OWN["B20"] = [("Diego Morales", "Managing director + shareholder", .7, "Yes", "Clear"), ("Chiara Romano", "Shareholder", .3, "Yes", "Clear")]
# deliberate KYC findings the checks should catch
k = {b["id"]: b for b in B}
k["B12"]["tr"] = "No"                                     # co-owner ID not verified, no transparency register entry
k["B13"]["close_adj"] = 18400                             # statement closing balance edited upwards (PDF does not reconcile)
k["B15"]["reg_status"] = "In liquidation"                 # company is being wound up -> fail
k["B17"]["id_exp"] = date(2026, 10, 31)                   # ID expired before decision date
k["B10"]["holder"] = "Paul Krüger privat"                 # private account used for the business
k["B06"]["addr"] = "No"                                   # moved bakery, register address not updated
k["B18"]["stated_rev"] = 52000                            # counts owner deposits as revenue

# ---------------------------------------------------------------- bank statement transactions
TX = []
def add(bid, d, desc, cat, amt): TX.append(dict(ID=bid, Date=d, Description=desc, Category=cat, Amount=round(float(amt), 2)))
def day(m0, dd): return date(m0.year, m0.month, min(dd, mend(m0).day))
for b in B:
    bid = b["id"]; inj = b.get("inj", {})
    for t, m0 in enumerate(MONTHS):
        rev = b["R"] * (1 + b["g"]) ** t * b["season"][t] * (1 + rng.normal(0, b["sd"]))
        rev = max(rev, 1500)
        b.setdefault("rev", []).append(rev)
        # sales inflows, split by channel
        ch = b["ch"]
        if "invoice" in ch.lower():
            n = int(rng.integers(3, 7)); parts = rng.dirichlet(np.ones(n) * 2) * rev
            for p in parts: add(bid, day(m0, int(rng.integers(2, 29))), f"Customer payment invoice {int(rng.integers(1000, 9999))}", "Sales", p)
        elif "marketplace" in ch.lower() or "online" in ch.lower() or "platform" in ch.lower():
            src = {"Online marketplace": "Marketplace payout", "Delivery platforms": "Delivery platform payout",
                   "Online subscriptions": "Subscription payout (payment provider)", "Online shop": "Online shop payout (payment provider)"}.get(ch, "Payment provider payout")
            for dd, p in zip([7, 14, 21, 28], rng.dirichlet(np.ones(4) * 8) * rev): add(bid, day(m0, dd), src, "Sales", p)
        else:
            cash = "Cash" in ch
            parts = rng.dirichlet(np.ones(4) * 8) * rev * (0.65 if cash else 1)
            for dd, p in zip([3, 10, 17, 24], parts): add(bid, day(m0, dd), "Card terminal payout", "Sales", p)
            if cash:
                for dd, p in zip([6, 20], rng.dirichlet(np.ones(2) * 6) * rev * .35): add(bid, day(m0, dd), "Cash deposit at branch", "Sales", p)
        # costs so that operating cash flow ≈ margin × revenue (part fixed, part variable)
        base = b["R"] * np.mean(b["season"])
        costs = (1 - b["m"]) * (0.55 * base + 0.45 * rev) * (1 + rng.normal(0, .02))
        shares = dict(Rent=.13, Salaries=.36, Suppliers=.33, Utilities=.04, Insurance=.02, Tax=.09, Fees=.03)
        add(bid, day(m0, 1), "Rent business premises", "Rent", -costs * shares["Rent"])
        add(bid, day(m0, 28), "Salaries", "Salaries", -costs * shares["Salaries"])
        for dd, p in zip([5, 12, 19], rng.dirichlet(np.ones(3) * 5) * costs * shares["Suppliers"]):
            add(bid, day(m0, dd), f"Supplier invoice {int(rng.integers(100, 999))}", "Suppliers", -p)
        add(bid, day(m0, 15), "Electricity and internet", "Utilities", -costs * shares["Utilities"])
        ins_amt = -costs * shares["Insurance"]
        add(bid, day(m0, 2), "Business insurance (direct debit)", "Insurance", ins_amt)
        add(bid, day(m0, 10), "Finanzamt – VAT advance payment", "Tax", -costs * shares["Tax"])
        add(bid, day(m0, 30), "Account and card fees", "Bank fees", -costs * shares["Fees"])
        if b["debt"]: add(bid, day(m0, 3), "Repayment existing bank loan", "Loan repayment", -b["debt"])
        if t in b["miss"]:   # direct debit for leasing bounces: debit, return 2 days later, fee; paid again later
            lease = round(base * .04, 2)
            add(bid, day(m0, 8), "Leasing equipment (direct debit)", "Leasing", -lease)
            add(bid, day(m0, 10), "Returned direct debit – leasing – insufficient funds", "Returned direct debit", lease)
            add(bid, day(m0, 10), "Fee for returned direct debit", "Bank fees", -8.5)
            add(bid, day(m0, 25), "Leasing equipment (paid again by transfer)", "Leasing", -lease)
        else:
            if b["miss"] or b["debt"] > 0 or bid in ("B04", "B16", "B19"):
                add(bid, day(m0, 8), "Leasing equipment (direct debit)", "Leasing", -round(base * .04, 2))
        if b["form"] in ("Einzelunternehmen", "GbR") or t % 2 == 0:
            add(bid, day(m0, 29), "Owner withdrawal" if b["form"] in ("Einzelunternehmen", "GbR") else "Dividend / owner withdrawal",
                "Owner withdrawal", -max(rev * b["m"] * .6, 400) if b["form"] in ("Einzelunternehmen", "GbR") else -max(rev * b["m"] * .3, 0) - 1)
        if t in inj: add(bid, day(m0, 16), "Deposit from owner's private account", "Owner deposit", inj[t])
    if bid == "B11": add(bid, date(2026, 8, 20), "Finanzamt – tax refund", "Tax refund", 4200)
tx = pd.DataFrame(TX)
tx = tx[tx.Amount != 0].sort_values(["ID", "Date", "Amount"], ascending=[True, True, False]).reset_index(drop=True)
opening = {b["id"]: b["open"] for b in B}
tx["Balance"] = tx.groupby("ID").Amount.cumsum() + tx.ID.map(opening)
for b in B:
    b["close_true"] = round(opening[b["id"]] + tx[tx.ID == b["id"]].Amount.sum(), 2)
    b["close_stated"] = round(b["close_true"] + b["close_adj"], 2)
    if b["stated_rev"] is None: b["stated_rev"] = int(round(np.mean(b["rev"]) * rng.uniform(.95, 1.1) / 500) * 500)

# ================================================================ workbook
wb = Workbook(); dash = wb.active; dash.title = "Dashboard"
wb.calculation = CalcProperties(fullCalcOnLoad=True)

# ---------------- Settings & rules
st = wb.create_sheet("Settings & rules")
title(st, "Settings, scoring rules and credit policy", "Yellow cells are inputs. Change a threshold and every score and decision updates.")
st.column_dimensions["A"].width = 52; st.column_dimensions["B"].width = 14
for c in "CDEFGHI": st.column_dimensions[c].width = 12
S = {}
def setting(r, key, label, val, fmt=None, note=None):
    st.cell(r, 1, label); c = st.cell(r, 2, val); c.fill = inp_fill
    if fmt: c.number_format = fmt
    if note: st.cell(r, 3, note).font = Font(italic=True, color="666666")
    S[key] = f"'Settings & rules'!$B${r}"
st.cell(4, 1, "Dates").font = Font(bold=True, color=TEAL)
setting(5, "dec", "Decision date", DECISION_DATE, DATE)
setting(6, "s0", "Bank statements from", MONTHS[0], DATE)
setting(7, "s1", "Bank statements to", mend(MONTHS[-1]), DATE)
setting(8, "split", "Trend: last 3 months start on", MONTHS[3], DATE, "Trend = average sales of the last 3 months ÷ first 3 months − 1")

st.cell(10, 1, "Risk score: 7 factors, 100 points").font = Font(bold=True, color=TEAL)
for j, h in enumerate(["Factor", "Better when", "Limit 1", "Points", "Limit 2", "Points", "Limit 3", "Points", "Max"], 1):
    c = st.cell(11, j, h); c.font, c.fill = hdr_font, hdr_fill
FACT = [  # key, label, direction, (limit, points) x3, max, fmt
    ("size", "Average monthly sales (€)", "higher", [(40000, 15), (20000, 10), (8000, 5)], 15, EUR),
    ("trend", "Sales trend (last 3 vs. first 3 months)", "higher", [(.05, 15), (-.05, 10), (-.15, 5)], 15, PCT),
    ("cv", "Sales volatility (std. dev. ÷ average)", "lower", [(.15, 15), (.30, 10), (.45, 5)], 15, "0.00"),
    ("margin", "Operating cash margin (sales − business costs) ÷ sales", "higher", [(.10, 15), (.03, 10), (0, 5)], 15, PCT),
    ("neg", "Months ending with a negative balance", "lower", [(0, 10), (1, 5), (2, 2)], 10, "0"),
    ("miss", "Missed payments (returned direct debits)", "lower", [(0, 20), (1, 10), (2, 5)], 20, "0"),
    ("debt", "Existing loan repayments ÷ sales", "lower", [(.05, 10), (.10, 5), (.15, 2)], 10, PCT),
]
FR = {}
for i, (key, lab, dirn, tiers, mx, fmt) in enumerate(FACT, 12):
    st.cell(i, 1, lab); st.cell(i, 2, dirn)
    for t, (lim, pts) in enumerate(tiers):
        a = st.cell(i, 3 + 2 * t, lim); a.number_format = fmt; a.fill = inp_fill
        p = st.cell(i, 4 + 2 * t, pts); p.fill = inp_fill
    st.cell(i, 9, f"=D{i}"); FR[key] = i
st.cell(19, 1, "Total").font = Font(bold=True); st.cell(19, 9, "=SUM(I12:I18)").font = Font(bold=True)

st.cell(21, 1, "Risk bands and offer terms").font = Font(bold=True, color=TEAL)
for j, h in enumerate(["Band", "Min. score", "Offer up to × avg. monthly sales", "Fee factor (repay × advance)", "Share of daily sales collected", "Policy"], 1):
    c = st.cell(22, j, h); c.font, c.fill = hdr_font, hdr_fill; c.alignment = Alignment(wrap_text=True)
st.row_dimensions[22].height = 45
BANDS = [("A", 80, 1.0, 1.08, .10, "Approve"), ("B", 65, .8, 1.12, .12, "Approve"), ("C", 55, .6, 1.16, .15, "Approve"),
         ("D", 45, 0, 0, 0, "Refer to credit analyst"), ("E", 0, 0, 0, 0, "Decline")]
for i, row in enumerate(BANDS, 23):
    for j, v in enumerate(row, 1):
        c = st.cell(i, j, v)
        if 2 <= j <= 5: c.fill = inp_fill
        if j in (3, 4): c.number_format = "0.00"
        if j == 5: c.number_format = "0%"
BAND_RNG = "'Settings & rules'!$A$23:$A$27"
def band_col(col): return f"'Settings & rules'!${col}$23:${col}$27"

st.cell(29, 1, "Knock-out rules (automatic decline) and limits").font = Font(bold=True, color=TEAL)
setting(30, "ko_months", "Minimum months trading", 12, "0")
setting(31, "ko_miss", "Decline at this many missed payments or more", 4, "0")
setting(32, "ko_rev", "Minimum average monthly sales (€)", 5000, EUR)
setting(33, "max_months", "Advance must be repaid within (months)", 12, "0", "Affordability: fee × advance ≤ share of sales × avg. sales × months")
setting(34, "min_offer", "Smallest advance we pay out (€)", 5000, EUR)
setting(35, "round", "Round offers down to (€)", 500, EUR)

st.cell(37, 1, "KYC rules (simplified from the German Money Laundering Act, GwG)").font = Font(bold=True, color=TEAL)
setting(38, "ubo", "Beneficial owner = person holding more than this share", .25, "0%", "§3 GwG: more than 25% of capital or votes, directly or indirectly")
setting(39, "rev_tol", "Flag if revenue stated on application is above bank data by more than", .30, "0%")
setting(40, "bal_tol", "Statement must reconcile within (€)", 1, EUR2)
kyc_rules = ["FAIL (decline): company not found or in liquidation · name on ID does not match the register · confirmed sanctions match",
             "REFER (manual review): ID expired · address differs from register · no transparency register entry (GmbH/UG) · beneficial owner ID not verified",
             "                       owner shares do not add up to 100% · possible PEP/sanctions match · account holder ≠ business · statement does not reconcile",
             "                       revenue on application much higher than bank statements",
             "No owner above 25%? Then the managing director(s) count as 'fictitious' beneficial owner (§3 (2) GwG) and must be verified.",
             "Sources: Geldwäschegesetz §3, §10, §11, §20 (gesetze-im-internet.de); Transparenzregister (transparenzregister.de); Handelsregister (handelsregister.de)."]
for i, s in enumerate(kyc_rules, 41): st.cell(i, 1, s)

st.cell(48, 1, "Transaction categories").font = Font(bold=True, color=TEAL)
CATS = [("Sales", "Revenue"), ("Owner deposit", "Other inflow – not revenue"), ("Tax refund", "Other inflow – not revenue"),
        ("Returned direct debit", "Missed payment (money comes back because the account was empty)"),
        ("Rent", "Business cost"), ("Salaries", "Business cost"), ("Suppliers", "Business cost"), ("Utilities", "Business cost"),
        ("Insurance", "Business cost"), ("Leasing", "Business cost"), ("Tax", "Business cost"), ("Bank fees", "Business cost"),
        ("Loan repayment", "Existing debt"), ("Owner withdrawal", "Paid to owner – not a business cost")]
for i, (c, m) in enumerate(CATS, 49): st.cell(i, 1, c); st.cell(i, 2, m)
CAT_RNG = f"'Settings & rules'!$A$49:$A${48 + len(CATS)}"

# ---------------- Applications
ap = wb.create_sheet("Applications")
title(ap, "Applications – December 2026", "One row per business. Yellow = taken from the application form and the bank statement header.")
header(ap, 4, ["ID", "Business", "Legal form", "Industry", "District (Berlin)", "Founded", "Managing director / owner", "How sales come in",
               "Amount requested (€)", "Purpose", "Monthly revenue stated by applicant (€)", "Account holder on statement",
               "Opening balance 01.06.2026 (€)", "Closing balance on statement 30.11.2026 (€)", "Months trading"],
       [6, 32, 20, 24, 15, 11, 20, 20, 12, 28, 14, 30, 13, 14, 9])
A0 = 5; AN = A0 + len(B) - 1
for i, b in enumerate(B, A0):
    vals = [b["id"], b["name"], b["form"], b["ind"], b["dist"], b["founded"], b["dir"], b["ch"], b["req"], b["purp"],
            b["stated_rev"], b["holder"], b["open"], b["close_stated"]]
    for j, v in enumerate(vals, 1):
        c = ap.cell(i, j, v)
        if j >= 3: c.fill = inp_fill
    ap.cell(i, 6).number_format = DATE
    for j in (9, 11, 13, 14): ap.cell(i, j).number_format = EUR
    ap.cell(i, 15, f"=DATEDIF(F{i},{S['dec']},\"m\")")
def APC(col): return f"Applications!${col}${A0}:${col}${AN}"
def ap_lookup(col, idcell): return f"INDEX({APC(col)},MATCH({idcell},{APC('A')},0))"

# ---------------- Beneficial owners
ow = wb.create_sheet("Owners")
title(ow, "Owners and beneficial owners (UBO)", "From the shareholder list, register extract and transparency register. One row per person or company.")
header(ow, 4, ["Business ID", "Business", "Owner", "Role", "Share of capital / votes", "ID verified", "Sanctions / PEP screening", "Beneficial owner (> 25%)?"],
       [10, 30, 42, 30, 12, 10, 16, 14])
O0 = 5; r = O0
for b in B:
    for (nm, role, sh, ver, scr) in OWN[b["id"]]:
        ow.cell(r, 1, b["id"]).fill = inp_fill; ow.cell(r, 2, f"={ap_lookup('B', f'A{r}')}")
        for j, v in enumerate([nm, role, sh, ver, scr], 3): ow.cell(r, j, v).fill = inp_fill
        ow.cell(r, 5).number_format = "0%"
        ow.cell(r, 8, f'=IF(AND(E{r}>{S["ubo"]},NOT(ISNUMBER(SEARCH("company",D{r})))),"Yes","No")')
        r += 1
ON = r - 1
def OWC(col): return f"Owners!${col}${O0}:${col}${ON}"
colour_words(ow, f"F{O0}:G{ON}", ["Yes", "Clear"], ["Potential"], ["No", "Confirmed"])
ow.cell(ON + 2, 1, "Note: B09 is owned by a family holding company. KYC looks through the holding to the people behind it (indirect owners). "
        "The holding row is not counted as a beneficial owner and not added to the 100% check twice.").font = Font(italic=True, color="666666")

# ---------------- Bank transactions
bt = wb.create_sheet("Bank transactions")
title(bt, "Bank statement transactions, 01.06.–30.11.2026", "Read from the statements (open banking export). Balance is a live running total per business.")
header(bt, 4, ["Business ID", "Date", "Description", "Category", "Amount (€)", "Balance (€)", "Month"], [10, 11, 52, 20, 13, 13, 10])
T0 = 5; TN = T0 + len(tx) - 1
for i, rw in enumerate(tx.itertuples(), T0):
    bt.cell(i, 1, rw.ID); bt.cell(i, 2, rw.Date).number_format = DATE
    bt.cell(i, 3, rw.Description); bt.cell(i, 4, rw.Category); bt.cell(i, 5, rw.Amount).number_format = EUR2
    bt.cell(i, 6, f"=IF(A{i}<>A{i-1},{ap_lookup('M', f'A{i}')},F{i-1})+E{i}").number_format = EUR2
    bt.cell(i, 7, f"=DATE(YEAR(B{i}),MONTH(B{i}),1)").number_format = "MMM YY"
dv = DataValidation(type="list", formula1=CAT_RNG, allow_blank=False); bt.add_data_validation(dv); dv.add(f"D{T0}:D{TN}")
bt.conditional_formatting.add(f"F{T0}:F{TN}", CellIsRule(operator="lessThan", formula=["0"], fill=red_fill))
bt.conditional_formatting.add(f"D{T0}:D{TN}", CellIsRule(operator="equal", formula=['"Returned direct debit"'], fill=red_fill))
bt.auto_filter.ref = f"A4:G{TN}"
def TC(col): return f"'Bank transactions'!${col}${T0}:${col}${TN}"

# ---------------- Monthly cash flow
mo = wb.create_sheet("Monthly cash flow")
title(mo, "Monthly cash flow per business, from the bank transactions",
      "Sales = money from customers only. Owner deposits, tax refunds and returned direct debits are NOT revenue.")
header(mo, 4, ["Business ID", "Month", "Sales (€)", "Other inflows, not revenue (€)", "Business costs (€)", "Operating cash flow (€)",
               "Existing loan repayments (€)", "Owner withdrawals (€)", "Net change in balance (€)", "Closing balance (€)",
               "Lowest balance in month (€)", "Missed payments"], [10, 10, 12, 14, 13, 13, 13, 13, 13, 13, 13, 10])
M0 = 5; r = M0
for b in B:
    for m0 in MONTHS:
        mo.cell(r, 1, b["id"]); mo.cell(r, 2, m0).number_format = "MMM YY"
        crit = f'{TC("A")},$A{r},{TC("G")},$B{r}'
        mo.cell(r, 3, f'=SUMIFS({TC("E")},{crit},{TC("D")},"Sales")')
        mo.cell(r, 4, f'=SUMIFS({TC("E")},{crit},{TC("E")},">0")-C{r}')
        mo.cell(r, 5, (f'=-SUMIFS({TC("E")},{crit},{TC("E")},"<0")-G{r}-H{r}'
                       f'-SUMIFS({TC("E")},{crit},{TC("D")},"Returned direct debit")'))
        mo.cell(r, 6, f"=C{r}-E{r}")
        mo.cell(r, 7, f'=-SUMIFS({TC("E")},{crit},{TC("D")},"Loan repayment")')
        mo.cell(r, 8, f'=-SUMIFS({TC("E")},{crit},{TC("D")},"Owner withdrawal")')
        mo.cell(r, 9, f'=SUMIFS({TC("E")},{crit})')
        mo.cell(r, 10, f'={ap_lookup("M", f"$A{r}")}+SUMIFS({TC("E")},{TC("A")},$A{r},{TC("G")},"<="&$B{r})')
        mo.cell(r, 11, f'=_xlfn.MINIFS({TC("F")},{crit})')
        mo.cell(r, 12, f'=COUNTIFS({crit},{TC("D")},"Returned direct debit")')
        for j in range(3, 12): mo.cell(r, j).number_format = EUR
        r += 1
MN = r - 1
mo.conditional_formatting.add(f"J{M0}:K{MN}", CellIsRule(operator="lessThan", formula=["0"], fill=red_fill))
mo.conditional_formatting.add(f"L{M0}:L{MN}", CellIsRule(operator="greaterThan", formula=["0"], fill=red_fill))
mo.auto_filter.ref = f"A4:L{MN}"
def MC(col): return f"'Monthly cash flow'!${col}${M0}:${col}${MN}"

# ---------------- KYC
ky = wb.create_sheet("KYC checks")
title(ky, "KYC checks – Know Your Customer", "Yellow = what the onboarding team found. White = automatic check. Result: Pass / Refer / Fail.")
header(ky, 4, ["ID", "Business", "ID document", "ID valid until", "ID valid on decision date?", "Name on ID matches register?",
               "Register", "Register / licence no.", "Register status", "Address matches register?", "Transparency register entry (GmbH/UG)",
               "Beneficial owners > 25%", "Beneficial owners not verified", "Owner shares add up to 100%?", "Sanctions / PEP screening",
               "Account holder = business?", "Statement reconciles?", "Revenue on application ÷ bank data", "KYC result", "Issues found"],
       [6, 30, 22, 11, 11, 11, 13, 18, 12, 11, 13, 10, 10, 11, 14, 11, 11, 12, 9, 60])
K0 = 5; KN = K0 + len(B) - 1
for i, b in enumerate(B, K0):
    ky.cell(i, 1, b["id"]); ky.cell(i, 2, f"={ap_lookup('B', f'A{i}')}")
    for j, v in [(3, b["id_doc"]), (4, b["id_exp"]), (6, b["name_match"]), (7, b["reg_type"]), (8, b["reg_no"]),
                 (9, b["reg_status"]), (10, b["addr"]), (11, b["tr"])]:
        c = ky.cell(i, j, v); c.fill = inp_fill
    ky.cell(i, 4).number_format = DATE
    ky.cell(i, 5, f'=IF(D{i}>={S["dec"]},"Yes","No")')
    own = f'{OWC("A")},A{i}'
    ky.cell(i, 12, f'=COUNTIFS({own},{OWC("H")},"Yes")')
    # if nobody is above 25%, the managing director(s) are the "fictitious" beneficial owner and must be verified
    ky.cell(i, 13, f'=IF(L{i}>0,COUNTIFS({own},{OWC("H")},"Yes",{OWC("F")},"No"),COUNTIFS({own},{OWC("D")},"Managing*",{OWC("F")},"No"))')
    ky.cell(i, 14, (f'=IF(ABS(SUMIFS({OWC("E")},{own},{OWC("D")},"<>*company*",{OWC("D")},"<>Indirect*")'
                    f'+SUMIFS({OWC("E")},{own},{OWC("D")},"*company*")-1)<0.001,"Yes","No")'))
    ky.cell(i, 15, f'=IF(COUNTIFS({own},{OWC("G")},"Confirmed*")>0,"Confirmed match",IF(COUNTIFS({own},{OWC("G")},"Potential*")>0,"Potential match","Clear"))')
    ky.cell(i, 16, f'=IF({ap_lookup("L", f"A{i}")}={ap_lookup("B", f"A{i}")},"Yes","No")')
    ky.cell(i, 17, (f'=IF(ABS({ap_lookup("N", f"A{i}")}-INDEX({MC("J")},MATCH(A{i},{MC("A")},0)+5))<={S["bal_tol"]},"Yes","No")'))
    ky.cell(i, 18, f'={ap_lookup("K", f"A{i}")}/AVERAGEIFS({MC("C")},{MC("A")},A{i})').number_format = "0.00"
    fail = f'OR(I{i}<>"Active",F{i}="No",O{i}="Confirmed match")'
    refer = (f'OR(E{i}="No",J{i}="No",K{i}="No",M{i}>0,N{i}="No",O{i}="Potential match",P{i}="No",Q{i}="No",R{i}>1+{S["rev_tol"]})')
    ky.cell(i, 19, f'=IF({fail},"Fail",IF({refer},"Refer","Pass"))')
    ky.cell(i, 20, ('=IF(I{i}<>"Active","Company "&LOWER(I{i})&"; ","")&IF(F{i}="No","Name on ID ≠ register; ","")'
                    '&IF(O{i}<>"Clear",O{i}&" in sanctions/PEP screening; ","")&IF(E{i}="No","ID expired; ","")'
                    '&IF(J{i}="No","Address differs from register; ","")&IF(K{i}="No","No transparency register entry; ","")'
                    '&IF(M{i}>0,M{i}&" beneficial owner(s) not verified; ","")&IF(N{i}="No","Owner shares ≠ 100%; ","")'
                    '&IF(P{i}="No","Account holder ≠ business (private account?); ","")'
                    '&IF(Q{i}="No","Statement closing balance does not match transactions (edited PDF?); ","")'
                    '&IF(R{i}>1+' + S["rev_tol"] + ',"Stated revenue "&TEXT(R{i}-1,"0%")&" above bank data; ","")').format(i=i))
colour_words(ky, f"E{K0}:F{KN}", ["Yes"], [], ["No"])
colour_words(ky, f"I{K0}:K{KN}", ["Yes", "Active"], [], ["No", "liquidation", "Not found"])
colour_words(ky, f"N{K0}:Q{KN}", ["Yes", "Clear"], ["Potential"], ["No", "Confirmed"])
colour_words(ky, f"S{K0}:S{KN}", ["Pass"], ["Refer"], ["Fail"])
ky.conditional_formatting.add(f"M{K0}:M{KN}", CellIsRule(operator="greaterThan", formula=["0"], fill=amber_fill))
ky.conditional_formatting.add(f"R{K0}:R{KN}", CellIsRule(operator="greaterThan", formula=[f"1+{S['rev_tol']}"], fill=amber_fill))
for col, opts in [("F", '"Yes,No"'), ("I", '"Active,In liquidation,Not found"'), ("J", '"Yes,No"'), ("K", '"Yes,No,n/a"')]:
    d = DataValidation(type="list", formula1=opts); ky.add_data_validation(d); d.add(f"{col}{K0}:{col}{KN}")
def KC(col): return f"'KYC checks'!${col}${K0}:${col}${KN}"

# ---------------- Risk score & decision
sc = wb.create_sheet("Risk score & decision")
title(sc, "Risk score, decision and offer", "Score 0–100 from 7 bank-statement factors (rules on Settings & rules). Knock-outs and KYC come first.")
cols = ["ID", "Business", "Avg. monthly sales (€)", "Sales trend", "Sales volatility", "Operating cash margin", "Months negative balance",
        "Missed payments", "Loan repayments ÷ sales", "Months trading",
        "Pts sales", "Pts trend", "Pts volatility", "Pts margin", "Pts negative balance", "Pts missed payments", "Pts debt",
        "Risk score", "Band", "KYC result", "Knock-out", "Decision", "Reason",
        "Requested (€)", "Max by sales (€)", "Max by affordability (€)", "Offer (€)", "Fee factor", "Total to repay (€)", "Share of daily sales", "Est. months to repay"]
header(sc, 4, cols, [6, 28, 12, 9, 10, 10, 10, 9, 10, 9] + [8] * 7 + [9, 7, 9, 22, 10, 42, 12, 12, 13, 12, 8, 12, 9, 9])
R0 = 5; RN = R0 + len(B) - 1
def pts(key, cell):
    i = FR[key]; s = "'Settings & rules'!"
    op = ">=" if FACT[[f[0] for f in FACT].index(key)][2] == "higher" else "<="
    return (f"=IF({cell}{op}{s}$C${i},{s}$D${i},IF({cell}{op}{s}$E${i},{s}$F${i},IF({cell}{op}{s}$G${i},{s}$H${i},0)))")
for i, b in enumerate(B, R0):
    m = f'{MC("A")},$A{i}'
    sc.cell(i, 1, b["id"]); sc.cell(i, 2, f"={ap_lookup('B', f'A{i}')}")
    sc.cell(i, 3, f'=AVERAGEIFS({MC("C")},{m})').number_format = EUR
    sc.cell(i, 4, f'=AVERAGEIFS({MC("C")},{m},{MC("B")},">="&{S["split"]})/AVERAGEIFS({MC("C")},{m},{MC("B")},"<"&{S["split"]})-1').number_format = PCT
    sc.cell(i, 5, f'=SQRT(SUMPRODUCT(({MC("A")}=$A{i})*({MC("C")}-C{i})^2)/(COUNTIF({MC("A")},$A{i})-1))/C{i}').number_format = "0.00"
    sc.cell(i, 6, f'=SUMIFS({MC("F")},{m})/SUMIFS({MC("C")},{m})').number_format = PCT
    sc.cell(i, 7, f'=COUNTIFS({m},{MC("J")},"<0")')
    sc.cell(i, 8, f'=SUMIFS({MC("L")},{m})')
    sc.cell(i, 9, f'=SUMIFS({MC("G")},{m})/SUMIFS({MC("C")},{m})').number_format = PCT
    sc.cell(i, 10, f"={ap_lookup('O', f'A{i}')}")
    for j, (key, cell) in enumerate([("size", "C"), ("trend", "D"), ("cv", "E"), ("margin", "F"), ("neg", "G"), ("miss", "H"), ("debt", "I")], 11):
        sc.cell(i, j, pts(key, f"{cell}{i}"))
    sc.cell(i, 18, f"=SUM(K{i}:Q{i})").font = Font(bold=True)
    sc.cell(i, 19, f'=INDEX({BAND_RNG},COUNTIF({band_col("B")},">"&R{i})+1)')   # bands sorted from highest min. score
    sc.cell(i, 20, f"=INDEX({KC('S')},MATCH(A{i},{KC('A')},0))")
    sc.cell(i, 21, (f'=IF(J{i}<{S["ko_months"]},"Trading < "&{S["ko_months"]}&" months; ","")'
                    f'&IF(H{i}>={S["ko_miss"]},H{i}&" missed payments; ","")&IF(C{i}<{S["ko_rev"]},"Sales below minimum; ","")'))
    pol = f"INDEX({band_col('F')},MATCH(S{i},{BAND_RNG},0))"
    sc.cell(i, 22, (f'=IF(T{i}="Fail","Decline",IF(U{i}<>"","Decline",IF(S{i}="E","Decline",IF(T{i}="Refer","Refer",'
                    f'IF({pol}="Approve",IF(AA{i}>={S["min_offer"]},"Approve","Decline"),IF(S{i}="D","Refer","Decline"))))))')).font = Font(bold=True)
    sc.cell(i, 23, (f'=IF(T{i}="Fail","KYC failed: "&INDEX({KC("T")},MATCH(A{i},{KC("A")},0)),IF(U{i}<>"","Knock-out: "&U{i},'
                    f'IF(S{i}="E","Score "&R{i}&" (band E) too low",IF(T{i}="Refer","KYC review: "&INDEX({KC("T")},MATCH(A{i},{KC("A")},0)),'
                    f'IF(V{i}="Refer","Band D: analyst to review cash flow",IF(V{i}="Decline","Score "&R{i}&" (band "&S{i}&") too low",'
                    f'"Band "&S{i}&IF(AA{i}<X{i},", offer capped below request",""))))))'))
    sc.cell(i, 24, f"={ap_lookup('I', f'A{i}')}").number_format = EUR
    sc.cell(i, 25, f"=C{i}*INDEX({band_col('C')},MATCH(S{i},{BAND_RNG},0))").number_format = EUR
    sc.cell(i, 26, f"=IFERROR(AD{i}*C{i}*{S['max_months']}/AB{i},0)").number_format = EUR
    raw = f"FLOOR(MIN(X{i},Y{i},Z{i}),{S['round']})"
    sc.cell(i, 27, f'=IF(AND(T{i}="Pass",U{i}="",{pol}="Approve"),IF({raw}>={S["min_offer"]},{raw},0),0)').number_format = EUR
    sc.cell(i, 28, f"=INDEX({band_col('D')},MATCH(S{i},{BAND_RNG},0))").number_format = "0.00"
    sc.cell(i, 29, f"=AA{i}*AB{i}").number_format = EUR
    sc.cell(i, 30, f"=INDEX({band_col('E')},MATCH(S{i},{BAND_RNG},0))").number_format = "0%"
    sc.cell(i, 31, f'=IF(AA{i}>0,ROUND(AC{i}/(AD{i}*C{i}),1),"-")')
sc.freeze_panes = "C5"
colour_words(sc, f"V{R0}:V{RN}", ["Approve"], ["Refer"], ["Decline"])
colour_words(sc, f"T{R0}:T{RN}", ["Pass"], ["Refer"], ["Fail"])
sc.conditional_formatting.add(f"U{R0}:U{RN}", FormulaRule(formula=[f'LEN(U{R0})>0'], fill=red_fill))
from openpyxl.formatting.rule import ColorScaleRule
sc.conditional_formatting.add(f"R{R0}:R{RN}", ColorScaleRule(start_type="num", start_value=20, start_color="F8D7DA",
                                                             mid_type="num", mid_value=60, mid_color="FFF4C2", end_type="num", end_value=95, end_color="B7E1C1"))
def SCC(col): return f"'Risk score & decision'!${col}${R0}:${col}${RN}"

# ---------------- Credit memo (pick a business)
cm = wb.create_sheet("Credit memo")
title(cm, "One-page credit memo", "Choose a business ID in the yellow cell. Everything on this page and the chart update.")
cm.column_dimensions["A"].width = 34; cm.column_dimensions["B"].width = 40; cm.column_dimensions["C"].width = 4
cm.column_dimensions["D"].width = 30; cm.column_dimensions["E"].width = 14
cm["A4"] = "Business ID"; cm["A4"].font = Font(bold=True); cm["B4"] = "B13"; cm["B4"].fill = inp_fill; cm["B4"].font = Font(bold=True, size=12)
d = DataValidation(type="list", formula1=f"=Applications!$A${A0}:$A${AN}"); cm.add_data_validation(d); d.add("B4")
def look(rng_, col): return f"=INDEX({rng_(col)},MATCH($B$4,{rng_('A')},0))"
memo = [("Business", look(APC, "B"), None), ("Legal form", look(APC, "C"), None), ("Industry", look(APC, "D"), None),
        ("Founded", look(APC, "F"), DATE), ("Managing director / owner", look(APC, "G"), None), ("Purpose", look(APC, "J"), None),
        ("Amount requested", look(APC, "I"), EUR), ("", None, None),
        ("KYC result", look(KC, "S"), None), ("KYC issues", look(KC, "T"), None), ("", None, None),
        ("Risk score (0–100)", look(SCC, "R"), "0"), ("Band", look(SCC, "S"), None), ("Knock-out", look(SCC, "U"), None),
        ("DECISION", look(SCC, "V"), None), ("Reason", look(SCC, "W"), None), ("Offer", look(SCC, "AA"), EUR),
        ("Total to repay", look(SCC, "AC"), EUR), ("Collected from daily sales", look(SCC, "AD"), "0%"),
        ("Estimated months to repay", look(SCC, "AE"), None)]
for i, (k_, f, fmt) in enumerate(memo, 6):
    cm.cell(i, 1, k_).font = Font(bold=k_ in ("DECISION", "KYC result"))
    if f:
        c = cm.cell(i, 2, f); c.alignment = Alignment(wrap_text=True, vertical="top")
        if fmt: c.number_format = fmt
        cm.cell(i, 1).border = c.border = thin
cm.cell(20, 2).font = Font(bold=True, size=13)
colour_words(cm, "B20", ["Approve"], ["Refer"], ["Decline"])
colour_words(cm, "B14", ["Pass"], ["Refer"], ["Fail"])
cm.cell(5, 4, "Bank-statement factors").font = Font(bold=True, color=TEAL)
fac = [("Avg. monthly sales", "C", EUR, "K"), ("Sales trend", "D", PCT, "L"), ("Sales volatility", "E", "0.00", "M"),
       ("Operating cash margin", "F", PCT, "N"), ("Months negative balance", "G", "0", "O"), ("Missed payments", "H", "0", "P"),
       ("Loan repayments ÷ sales", "I", PCT, "Q")]
cm.cell(5, 5, "Value").font = Font(bold=True); cm.cell(5, 6, "Points").font = Font(bold=True)
for i, (lab, col, fmt, pc) in enumerate(fac, 6):
    cm.cell(i, 4, lab); c = cm.cell(i, 5, look(SCC, col)); c.number_format = fmt
    cm.cell(i, 6, look(SCC, pc))
cm.cell(14, 4, "Month").font = Font(bold=True); cm.cell(14, 5, "Sales (€)").font = Font(bold=True); cm.cell(14, 6, "Closing balance (€)").font = Font(bold=True)
for i, m0 in enumerate(MONTHS, 15):
    cm.cell(i, 4, m0).number_format = "MMM YY"
    cm.cell(i, 5, f'=SUMIFS({MC("C")},{MC("A")},$B$4,{MC("B")},D{i})').number_format = EUR
    cm.cell(i, 6, f'=SUMIFS({MC("J")},{MC("A")},$B$4,{MC("B")},D{i})').number_format = EUR
chm = BarChart(); chm.title = "Sales and closing balance by month"; chm.height, chm.width = 7.5, 14
chm.add_data(Reference(cm, min_col=5, max_col=6, min_row=14, max_row=20), titles_from_data=True)
chm.set_categories(Reference(cm, min_col=4, min_row=15, max_row=20)); chm.y_axis.numFmt = '#,##0'
cm.add_chart(chm, "D23")

# ---------------- Dashboard
title(dash, "Kiezkapital – SME Credit Check, December 2026",
      "Fictional lender, 20 made-up Berlin small businesses, 6 months of simulated bank statements. All numbers are live formulas.")
for c, w in zip("ABCDEFGH", [36, 14, 4, 8, 32, 10, 12, 12]): dash.column_dimensions[c].width = w
dash.cell(4, 1, "Key figures").font = Font(bold=True, color=TEAL, size=12)
kp = [("Applications", f"=COUNTA({SCC('A')})", "0"),
      ("Approved", f'=COUNTIF({SCC("V")},"Approve")', "0"),
      ("Referred to a person (KYC or credit)", f'=COUNTIF({SCC("V")},"Refer")', "0"),
      ("Declined", f'=COUNTIF({SCC("V")},"Decline")', "0"),
      ("Approval rate", "=B6/B5", PCT),
      ("Amount requested (€)", f"=SUM({SCC('X')})", EUR),
      ("Amount offered (€)", f"=SUM({SCC('AA')})", EUR),
      ("Offered ÷ requested by approved businesses", f'=B11/SUMIFS({SCC("X")},{SCC("V")},"Approve")', PCT),
      ("Average risk score", f"=ROUND(AVERAGE({SCC('R')}),1)", "0.0"),
      ("KYC: pass / refer / fail", f'=COUNTIF({KC("S")},"Pass")&" / "&COUNTIF({KC("S")},"Refer")&" / "&COUNTIF({KC("S")},"Fail")', None),
      ("Businesses with missed payments", f'=COUNTIF({SCC("H")},">0")', "0"),
      ("Businesses with a negative month-end balance", f'=COUNTIF({SCC("G")},">0")', "0")]
for i, (k_, f, fmt) in enumerate(kp, 5):
    dash.cell(i, 1, k_); c = dash.cell(i, 2, f); c.font = Font(bold=True, size=12)
    if fmt: c.number_format = fmt
    dash.cell(i, 1).border = c.border = thin
dash.cell(4, 4, "Decision list").font = Font(bold=True, color=TEAL, size=12)
for j, h in enumerate(["ID", "Business", "Score", "Decision", "Offer (€)"], 4):
    c = dash.cell(5, j, h); c.font, c.fill = hdr_font, hdr_fill
for i in range(len(B)):
    rr = 6 + i; src = R0 + i
    dash.cell(rr, 4, f"='Risk score & decision'!A{src}"); dash.cell(rr, 5, f"='Risk score & decision'!B{src}")
    dash.cell(rr, 6, f"='Risk score & decision'!R{src}"); dash.cell(rr, 7, f"='Risk score & decision'!V{src}")
    dash.cell(rr, 8, f"='Risk score & decision'!AA{src}").number_format = EUR
DL = 5 + len(B)
colour_words(dash, f"G6:G{DL}", ["Approve"], ["Refer"], ["Decline"])
dash.cell(19, 1, "Decisions").font = Font(bold=True, color=TEAL)
for i, dcs in enumerate(["Approve", "Refer", "Decline"], 20):
    dash.cell(i, 1, dcs); dash.cell(i, 2, f'=COUNTIF({SCC("V")},A{i})')
pie = PieChart(); pie.title = "Decisions"; pie.height, pie.width = 7, 9
pie.add_data(Reference(dash, min_col=2, min_row=20, max_row=22)); pie.set_categories(Reference(dash, min_col=1, min_row=20, max_row=22))
dash.add_chart(pie, "A24")
bar = BarChart(); bar.title = "Risk score by business"; bar.height, bar.width = 8, 18
bar.add_data(Reference(dash, min_col=6, min_row=5, max_row=DL), titles_from_data=True)
bar.set_categories(Reference(dash, min_col=4, min_row=6, max_row=DL)); bar.legend = None; bar.y_axis.scaling.min = 0; bar.y_axis.scaling.max = 100
dash.add_chart(bar, "D28")

# ---------------- How to use
hw = wb.create_sheet("How to use")
title(hw, "How to use this workbook")
steps = ["1. Applications: one row per business from the application form, with the opening and closing balance printed on the bank statement.",
         "2. Owners: list every owner with their share. People with more than 25% are beneficial owners and need a verified ID.",
         "3. KYC checks: type what you found in the ID, company register and transparency register (yellow). The sheet gives Pass / Refer / Fail and lists the issues.",
         "4. Bank transactions: paste the open-banking export and pick a category for each line. Sales are only payments from customers.",
         "5. Monthly cash flow: sales, costs, balance and missed payments per month are calculated from the transactions.",
         "6. Risk score & decision: 7 factors give up to 100 points. KYC fail or a knock-out means decline, KYC refer means a person checks it.",
         "7. Credit memo: pick a business ID to see a one-page summary for the credit committee.",
         "8. Settings & rules: change thresholds, points or offer terms and every decision updates.",
         "",
         "Colour code: yellow = input, green = OK, amber = check, red = problem.",
         "How the product works: the business gets an advance now and pays back advance × fee factor as a fixed share of its daily card or online sales.",
         "All businesses and people are fictional and all data is simulated. KYC rules are a simplified version of the German Money Laundering Act (GwG)."]
for i, s in enumerate(steps, 3): hw.cell(i, 1, s)
hw.column_dimensions["A"].width = 140
wb.move_sheet("How to use", offset=-(len(wb.sheetnames) - 2))
wb.move_sheet("Settings & rules", offset=-(wb.sheetnames.index("Settings & rules") - 2))
wb.save(HERE / "sme_credit_check.xlsx")

# ================================================================ Python cross-check (same rules) + charts
tx["Month"] = tx.Date.apply(lambda d: date(d.year, d.month, 1))
g = tx.groupby(["ID", "Month"])
mon = pd.DataFrame({"Sales": tx[tx.Category == "Sales"].groupby(["ID", "Month"]).Amount.sum()}).reindex(g.size().index, fill_value=0)
neg = lambda c: -tx[tx.Category == c].groupby(["ID", "Month"]).Amount.sum().reindex(mon.index, fill_value=0)
mon["Out"] = -tx[tx.Amount < 0].groupby(["ID", "Month"]).Amount.sum().reindex(mon.index, fill_value=0)
mon["Loan"] = neg("Loan repayment"); mon["Owner"] = neg("Owner withdrawal"); mon["Ret"] = -neg("Returned direct debit")
mon["Costs"] = mon.Out - mon.Loan - mon.Owner - mon.Ret
mon["OpCF"] = mon.Sales - mon.Costs
mon["Missed"] = tx[tx.Category == "Returned direct debit"].groupby(["ID", "Month"]).size().reindex(mon.index, fill_value=0)
mon["Close"] = tx.groupby(["ID", "Month"]).Balance.last()
mon = mon.reset_index()
SET = {f[0]: f for f in FACT}
def points(key, v):
    _, _, dirn, tiers, _, _ = SET[key]
    for lim, p in tiers:
        if (v >= lim - 1e-12 if dirn == "higher" else v <= lim + 1e-12): return p
    return 0
res = []
for b in B:
    mm = mon[mon.ID == b["id"]]; s = mm.Sales.values
    f = dict(size=s.mean(), trend=s[3:].mean() / s[:3].mean() - 1, cv=s.std(ddof=1) / s.mean(), margin=mm.OpCF.sum() / s.sum(),
             neg=int((mm.Close < 0).sum()), miss=int(mm.Missed.sum()), debt=mm.Loan.sum() / s.sum())
    score = sum(points(kk, v) for kk, v in f.items())
    band = next(bb[0] for bb in BANDS if score >= bb[1])
    months = (DECISION_DATE.year - b["founded"].year) * 12 + DECISION_DATE.month - b["founded"].month - (DECISION_DATE.day < b["founded"].day)
    # KYC (same rules as the sheet)
    owners = OWN[b["id"]]
    ubo = [o for o in owners if o[2] > .25 and "company" not in o[1]]
    unver = sum(o[3] == "No" for o in ubo) if ubo else sum(o[3] == "No" for o in owners if o[1].startswith("Managing"))
    shares = sum(o[2] for o in owners if "company" not in o[1] and not o[1].startswith("Indirect")) + sum(o[2] for o in owners if "company" in o[1])
    scr = "Potential match" if any(o[4].startswith("Potential") for o in owners) else "Clear"
    issues = []
    if b["reg_status"] != "Active": issues.append(f"Company {b['reg_status'].lower()}")
    if scr != "Clear": issues.append(f"{scr} in sanctions/PEP screening")
    if b["id_exp"] < DECISION_DATE: issues.append("ID expired")
    if b["addr"] == "No": issues.append("Address differs from register")
    if b["tr"] == "No": issues.append("No transparency register entry")
    if unver: issues.append(f"{unver} beneficial owner(s) not verified")
    if abs(shares - 1) > .001: issues.append("Owner shares ≠ 100%")
    if b["holder"] != b["name"]: issues.append("Account holder ≠ business")
    if abs(b["close_stated"] - mm.Close.iloc[-1]) > 1: issues.append("Statement does not reconcile")
    if b["stated_rev"] / s.mean() > 1.3: issues.append(f"Stated revenue {b['stated_rev'] / s.mean() - 1:.0%} above bank data")
    kyc = "Fail" if b["reg_status"] != "Active" else ("Refer" if issues else "Pass")
    ko = [x for x, c in [("Trading < 12 months", months < 12), (f"{f['miss']} missed payments", f["miss"] >= 4), ("Sales below minimum", f["size"] < 5000)] if c]
    bt_ = {bb[0]: bb for bb in BANDS}[band]
    offer = 0
    if kyc == "Pass" and not ko and bt_[5] == "Approve":
        raw = np.floor(min(b["req"], f["size"] * bt_[2], bt_[4] * f["size"] * 12 / bt_[3]) / 500) * 500
        offer = raw if raw >= 5000 else 0
    dec = ("Decline" if kyc == "Fail" or ko or band == "E" else "Refer" if kyc == "Refer" else
           ("Approve" if offer >= 5000 else "Decline") if bt_[5] == "Approve" else "Refer" if band == "D" else "Decline")
    res.append(dict(ID=b["id"], Business=b["name"], **{k_: round(v, 4) for k_, v in f.items()}, Score=score, Band=band,
                    KYC=kyc, KnockOut="; ".join(ko), Decision=dec, Requested=b["req"], Offer=offer, Issues="; ".join(issues)))
res = pd.DataFrame(res)
res.to_csv(HERE / "results_decisions.csv", index=False)
print(res[["ID", "Business", "size", "trend", "cv", "margin", "neg", "miss", "debt", "Score", "Band", "KYC", "KnockOut", "Decision", "Offer"]].to_string())

# ---------------- charts
plt.rcParams.update({"font.size": 10, "axes.spines.top": False, "axes.spines.right": False})
DC = {"Approve": "#1F6F78", "Refer": "#E8B04B", "Decline": "#D98C5F"}
r_ = res.sort_values("Score")
fig, ax = plt.subplots(figsize=(9, 6))
ax.barh([f"{a}  {n[:34]}" for a, n in zip(r_.ID, r_.Business)], r_.Score, color=[DC[d] for d in r_.Decision])
def why(r):
    if r.KYC == "Fail": return "Decline – KYC fail"
    if r.KnockOut: return "Decline – knock-out"
    if r.Band == "E": return "Decline – score too low"
    if r.KYC == "Refer": return "Refer – KYC check"
    if r.Decision == "Refer": return "Refer – analyst review"
    return "Approve"
for y, r in enumerate(r_.itertuples()):
    ax.text(r.Score + 1, y, f"{r.Score}  {why(r)}", va="center", fontsize=8)
for x, lab in [(80, "A"), (65, "B"), (55, "C"), (45, "D")]:
    ax.axvline(x, color="#999", lw=.8, ls=":"); ax.text(x, len(r_) - .3, lab, ha="center", fontsize=8, color="#666")
ax.set_xlim(0, 125); ax.set_xlabel("Risk score (0–100)")
n_ = res.Decision.value_counts()
ax.set_title(f"{n_.get('Approve', 0)} approved, {n_.get('Refer', 0)} referred, {n_.get('Decline', 0)} declined – a high score is not enough without clean KYC",
             loc="left", fontweight="bold", fontsize=10)
fig.tight_layout(); fig.savefig(HERE / "charts/1_scores_and_decisions.png", dpi=150); plt.close(fig)

fig, axes = plt.subplots(4, 5, figsize=(12, 8.5), sharex=True)
lab = [m.strftime("%b") for m in MONTHS]
for ax, b in zip(axes.flat, B):
    mm = mon[mon.ID == b["id"]]; dcs = res.set_index("ID").at[b["id"], "Decision"]
    ax.bar(lab, mm.Sales / 1000, color=DC[dcs], alpha=.85)
    ax.plot(lab, mm.Close / 1000, color="#333", lw=1.4, marker="o", ms=2.5)
    ax.axhline(0, color="#999", lw=.6)
    for x_ in np.where(mm.Missed.values > 0)[0]: ax.text(x_, (mm.Sales.values[x_] / 1000) * 1.02, "✕", ha="center", color="#B03A2E", fontsize=10, fontweight="bold")
    ax.set_title(f"{b['id']} {b['name'][:22]}", fontsize=8, loc="left"); ax.tick_params(labelsize=7)
fig.suptitle("Bank statements in one view: monthly sales (bars, €k, colour = decision), closing balance (line), ✕ = missed payment",
             x=.01, ha="left", fontweight="bold", fontsize=11)
fig.tight_layout(); fig.savefig(HERE / "charts/2_bank_statements_overview.png", dpi=150); plt.close(fig)

CHECKS = [("ID valid", "ID expired"), ("Company active", "Company"), ("Address = register", "Address"),
          ("Transparency register", "transparency"), ("Owners verified", "beneficial owner"), ("Shares = 100%", "Owner shares"),
          ("Sanctions / PEP", "sanctions"), ("Account holder", "Account holder"), ("Statement reconciles", "reconcile"),
          ("Revenue matches", "Stated revenue")]
grid = np.array([[(2 if (c == "Company" and kyc == "Fail") else 1) if any(c in x for x in iss_.split("; ")) else 0 for _, c in CHECKS]
                 for iss_, kyc in zip(res.Issues, res.KYC)])
from matplotlib.colors import ListedColormap
fig, ax = plt.subplots(figsize=(9, 6.2))
ax.imshow(grid, cmap=ListedColormap(["#D4EDDA", "#E8B04B", "#D98C5F"]), vmin=0, vmax=2, aspect="auto")
ax.set_xticks(range(len(CHECKS)), [c for c, _ in CHECKS], rotation=35, ha="right", fontsize=8.5)
ax.set_yticks(range(len(res)), [f"{a}  {n[:30]}" for a, n in zip(res.ID, res.Business)], fontsize=8.5)
ax.set_xticks(np.arange(-.5, len(CHECKS)), minor=True); ax.set_yticks(np.arange(-.5, len(res)), minor=True)
ax.grid(which="minor", color="white", lw=1.5); ax.tick_params(which="both", length=0)
for sp in ax.spines.values(): sp.set_visible(False)
for y_, x_ in zip(*np.where(grid > 0)): ax.text(x_, y_, "FAIL" if grid[y_, x_] == 2 else "check", ha="center", va="center", fontsize=7.5, fontweight="bold")
ax.set_title(f"KYC: {int((res.KYC == 'Pass').sum())} pass, {int((res.KYC == 'Refer').sum())} need a manual check, "
             f"{int((res.KYC == 'Fail').sum())} fails (company in liquidation)", loc="left", fontweight="bold", fontsize=10)
fig.tight_layout(); fig.savefig(HERE / "charts/3_kyc_checks.png", dpi=150); plt.close(fig)

ap_ = res[res.Decision == "Approve"].sort_values("Requested")
fig, ax = plt.subplots(figsize=(9, 4)); y = np.arange(len(ap_))
ax.barh(y + .2, ap_.Requested / 1000, .4, color="#BBBBBB", label="Requested")
ax.barh(y - .2, ap_.Offer / 1000, .4, color="#1F6F78", label="Offered")
ax.set_yticks(y, [f"{a} {n[:34]}" for a, n in zip(ap_.ID, ap_.Business)]); ax.set_xlabel("€ thousand")
ax.legend(frameon=False, loc="lower right")
ax.set_title(f"Approved: €{ap_.Offer.sum() / 1000:.0f}k offered vs. €{ap_.Requested.sum() / 1000:.0f}k requested – offers are capped by sales and affordability",
             loc="left", fontweight="bold", fontsize=10)
fig.tight_layout(); fig.savefig(HERE / "charts/4_offer_vs_request.png", dpi=150); plt.close(fig)
