"""
"Back to the Kiez" – 8-week local social media campaign for the Friedrichshain branch of the
fictional bakery-café chain "Korn & Krume" (see project 02, where controlling found a -10% footfall problem).

Creates: content_calendar.xlsx, campaign_results.xlsx and charts.
Campaign results are SIMULATED (seeded) to practise measurement and reporting.
"""
import numpy as np, pandas as pd
import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
from scipy.stats import norm
from pathlib import Path
HERE = Path(__file__).parent
rng = np.random.default_rng(2027)

# ---------------- Content calendar ----------------
start = pd.Timestamp("2027-02-01")
pillars = {
    "Behind the oven": "Reel: 5 a.m. baking routine, real staff, no voice-over, text overlays",
    "Kiez stories": "Carousel: regular customers / neighbouring shops from Boxhagener Platz",
    "Student deal": "Story + post: 20% with student ID 2-5 pm, code KIEZ20",
    "Product of the week": "Photo post: seasonal product, price visible",
    "Community": "Post/Story: event, poll or user-generated content repost",
}
plan = [
    # (weekday offset, channel, pillar)
    (0, "Instagram", "Behind the oven"), (1, "TikTok", "Behind the oven"), (2, "Instagram", "Product of the week"),
    (3, "Instagram Stories", "Student deal"), (4, "Instagram", "Kiez stories"), (5, "Google Business Profile", "Product of the week"),
]
themes = ["Launch: we are still here (road works)", "Meet the bakers", "Student week", "Neighbours of Boxhagener Platz",
          "Valentine's & sweet things", "UGC challenge #MeinKiezFrühstück", "Exam season fuel", "Thank-you week & results"]
captions = {
    "Behind the oven": "It's 5 a.m. on Boxhagener Straße and the first trays are out. Road works outside, same bread inside. Come say hi 👋 #Friedrichshain",
    "Kiez stories": "Meet {name}, who has picked up a Dinkelbrötchen here every morning for six years. What's your Kiez routine?",
    "Student deal": "Studying near Ostkreuz? Show your student ID 2–5 pm and get 20% off. Code KIEZ20. Wi-Fi included.",
    "Product of the week": "This week: {product}. Baked fresh every morning, €{price}.",
    "Community": "Share your Kiez breakfast with #MeinKiezFrühstück. Best photo each week wins a breakfast for two.",
}
names = ["Ingrid", "Mehmet", "Jonas", "Ana", "Paul", "Lea", "Tomasz", "Mira"]
products = [("Franzbrötchen", "2.20"), ("Rye sourdough", "4.90"), ("Cheese pretzel", "2.60"), ("Berliner (jam)", "1.90"),
            ("Raspberry tart", "3.40"), ("Spelt roll", "0.95"), ("Apple strudel", "3.20"), ("Seed bread", "4.50")]
rows = []
for w in range(8):
    for off, ch, pil in plan:
        if w in (5, 7) and pil == "Kiez stories": pil = "Community"
        d = start + pd.Timedelta(weeks=w, days=off)
        cap = captions[pil].format(name=names[w], product=products[w][0], price=products[w][1])
        rows.append([d.date(), d.strftime("%a"), w + 1, themes[w], ch, pil, pillars[pil], cap,
                     "7:30" if pil != "Student deal" else "13:00", "Planned"])
cal = pd.DataFrame(rows, columns=["Date", "Day", "Week", "Weekly theme", "Channel", "Content pillar", "Format",
                                  "Draft caption", "Post time", "Status"])
with pd.ExcelWriter(HERE / "content_calendar.xlsx", engine="openpyxl") as xw:
    cal.to_excel(xw, sheet_name="Calendar", index=False)
    ws = xw.sheets["Calendar"]
    for col, wdt in zip("ABCDEFGHIJ", [12, 6, 6, 34, 22, 20, 55, 90, 9, 10]): ws.column_dimensions[col].width = wdt
    ws.freeze_panes = "A2"
    budget = pd.DataFrame([
        ["Instagram & TikTok paid boosts (geo: 2 km radius)", 1200, "Meta Ads / TikTok Ads, 18-35, students and young professionals"],
        ["Micro-influencers (3 local food accounts, 5-20k followers)", 750, "1 Reel each + story, paid in cash + vouchers"],
        ["Wolt / Lieferando listing promotion", 400, "Free delivery weekend during road works"],
        ["Flyers at Ostkreuz, HTW / university dorms", 250, "2,000 A6 flyers with QR code and code KIEZ20"],
        ["Student deal discount cost (expected)", 300, "20% on avg €6.50, est. 230 redemptions"],
        ["Photo/video equipment & Canva Pro", 100, "Phone gimbal, ring light"],
        ["Total", 3000, ""],
    ], columns=["Item", "Budget €", "Notes"])
    budget.to_excel(xw, sheet_name="Budget", index=False)
    xw.sheets["Budget"].column_dimensions["A"].width = 58; xw.sheets["Budget"].column_dimensions["C"].width = 70
    kpis = pd.DataFrame([
        ["Awareness", "Local reach (unique accounts within 2 km)", "60,000", "Meta / TikTok insights"],
        ["Engagement", "Engagement rate on organic posts", "≥ 4%", "(likes+comments+saves+shares)/reach"],
        ["Engagement", "New Instagram followers", "+800", "Instagram insights"],
        ["Conversion", "Coupon redemptions (KIEZ20 + influencer codes)", "1,200", "POS discount codes"],
        ["Conversion", "Google Business Profile direction requests", "+30% vs Jan", "GBP insights"],
        ["Business", "Weekly transactions Friedrichshain", "back to budget (≈1,470/wk)", "POS data (see project 02)"],
        ["Business", "Return on ad spend (incremental gross profit / campaign cost)", "≥ 1.5", "Controlling"],
    ], columns=["Funnel stage", "KPI", "Target (8 weeks)", "Source / formula"])
    kpis.to_excel(xw, sheet_name="KPIs", index=False)
    for c, wdt in zip("ABCD", [14, 60, 26, 45]): xw.sheets["KPIs"].column_dimensions[c].width = wdt
print(f"Calendar: {len(cal)} posts")

# ---------------- Simulated results ----------------
weeks = np.arange(1, 9)
paid = np.array([0.6, 1, 1, 1, 1, 1, 0.8, 0.5])
reach = (4000 + 9000 * paid + np.cumsum(rng.normal(900, 200, 8))).round()
eng_rate = np.clip(rng.normal(0.047, 0.006, 8) + np.linspace(0, 0.01, 8), 0.02, 0.09)
followers = np.cumsum(rng.normal(120, 30, 8)).round()
red_student = (np.array([20, 35, 70, 45, 40, 38, 65, 30]) * rng.normal(1, 0.1, 8)).round()
red_infl = (np.array([0, 0, 25, 80, 60, 40, 20, 10]) * rng.normal(1, 0.1, 8)).round()
red_flyer = (np.array([15, 25, 20, 15, 12, 10, 8, 6]) * rng.normal(1, 0.1, 8)).round()
base_tx, budget_tx = 1320, 1470          # weekly transactions before campaign vs plan
tx = (base_tx + np.array([20, 60, 110, 150, 160, 150, 165, 140]) + rng.normal(0, 15, 8)).round()
res = pd.DataFrame({"Week": weeks, "Reach": reach, "Engagement rate": eng_rate.round(4), "New followers (cum.)": followers,
                    "Redemptions student code": red_student, "Redemptions influencer codes": red_infl,
                    "Redemptions flyer QR": red_flyer, "Weekly transactions": tx})
res["Redemptions total"] = res[["Redemptions student code", "Redemptions influencer codes", "Redemptions flyer QR"]].sum(axis=1)
res["Incremental transactions vs pre-campaign"] = res["Weekly transactions"] - base_tx

# A/B test: two ad creatives in week 2-3 (same budget, same audience)
A = dict(name="A: product photo (Franzbrötchen close-up)", impressions=21400, clicks=246)
B = dict(name="B: 5 a.m. baker Reel (real staff)", impressions=21100, clicks=338)
pA, pB = A["clicks"] / A["impressions"], B["clicks"] / B["impressions"]
pp = (A["clicks"] + B["clicks"]) / (A["impressions"] + B["impressions"])
se = np.sqrt(pp * (1 - pp) * (1 / A["impressions"] + 1 / B["impressions"]))
z = (pB - pA) / se; pval = 2 * (1 - norm.cdf(abs(z)))
ab = pd.DataFrame([[A["name"], A["impressions"], A["clicks"], pA], [B["name"], B["impressions"], B["clicks"], pB]],
                  columns=["Creative", "Impressions", "Link clicks", "CTR"])

# ROI
cost = 3000
avg_ticket, gross_margin = 6.60, 0.67      # gross margin after cost of goods (~33%, project 02)
incr_tx = res["Incremental transactions vs pre-campaign"].sum()
discount_cost_actual = res["Redemptions student code"].sum() * avg_ticket * 0.20
incr_gp = incr_tx * avg_ticket * gross_margin
roas = incr_gp / cost
summary = pd.DataFrame([
    ["Total reach (sum of weekly reach)", f"{reach.sum():,.0f}"],
    ["Average engagement rate", f"{eng_rate.mean():.1%}"],
    ["New followers", f"{followers[-1]:,.0f}"],
    ["Coupon redemptions", f"{res['Redemptions total'].sum():,.0f}"],
    ["Incremental transactions (8 weeks)", f"{incr_tx:,.0f}"],
    ["Incremental gross profit", f"€{incr_gp:,.0f}"],
    ["Campaign cost", f"€{cost:,.0f}"],
    ["Return (incremental gross profit / cost)", f"{roas:.2f}"],
    ["Cost per redemption", f"€{cost / res['Redemptions total'].sum():.2f}"],
    ["Week 8 transactions vs budget", f"{tx[-1]:,.0f} vs {budget_tx:,} ({tx[-1] / budget_tx - 1:+.1%})"],
    ["A/B test: CTR A vs B", f"{pA:.2%} vs {pB:.2%} (+{pB / pA - 1:.0%}), z = {z:.2f}, p = {pval:.4f}"],
], columns=["Metric", "Value"])
with pd.ExcelWriter(HERE / "campaign_results.xlsx", engine="openpyxl") as xw:
    summary.to_excel(xw, sheet_name="Summary", index=False)
    res.to_excel(xw, sheet_name="Weekly results", index=False)
    ab.to_excel(xw, sheet_name="A-B test", index=False)
    xw.sheets["Summary"].column_dimensions["A"].width = 45; xw.sheets["Summary"].column_dimensions["B"].width = 60
    pd.DataFrame([["All results are simulated for practice."]]).to_excel(xw, sheet_name="Summary", startrow=14, index=False, header=False)
print(summary.to_string(index=False)); print(res.to_string(index=False))

plt.rcParams.update({"axes.spines.top": False, "axes.spines.right": False, "figure.figsize": (9, 4.5)})
fig, ax = plt.subplots()
ax.plot(weeks, tx, marker="o", color="#1f4e78", label="Weekly transactions")
ax.axhline(budget_tx, ls="--", color="#2e8b57", label="Budget level"); ax.axhline(base_tx, ls=":", color="#c0392b", label="Before campaign")
ax.set_ylim(1200, 1520); ax.set_xlabel("Campaign week"); ax.set_title("Friedrichshain footfall during the campaign (simulated)"); ax.legend()
fig.tight_layout(); fig.savefig(HERE / "charts" / "1_transactions.png", dpi=120); plt.close(fig)
fig, ax = plt.subplots()
bottom = np.zeros(8)
for col, c in zip(["Redemptions student code", "Redemptions influencer codes", "Redemptions flyer QR"], ["#1f4e78", "#e07b39", "#b0b7c3"]):
    ax.bar(weeks, res[col], bottom=bottom, label=col.replace("Redemptions ", ""), color=c); bottom += res[col]
ax.set_xlabel("Campaign week"); ax.set_title("Coupon redemptions by channel (simulated)"); ax.legend()
fig.tight_layout(); fig.savefig(HERE / "charts" / "2_redemptions.png", dpi=120); plt.close(fig)
fig, ax = plt.subplots(figsize=(7, 4))
ax.bar(["A: product photo", "B: baker Reel"], [pA * 100, pB * 100], color=["#b0b7c3", "#1f4e78"])
ax.set_ylabel("Click-through rate (%)"); ax.set_title(f"A/B test: Reel beats photo (p = {pval:.4f})")
fig.tight_layout(); fig.savefig(HERE / "charts" / "3_ab_test.png", dpi=120); plt.close(fig)
