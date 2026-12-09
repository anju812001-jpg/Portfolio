"""
Marketing campaign analytics: who responds to a direct-marketing campaign, and how to target better?

Data: "Bank Marketing" dataset (Moro, Cortez & Rita, 2014), UCI Machine Learning Repository.
41,188 phone contacts by a Portuguese bank (2008-2010) offering a term deposit. Target: y = subscribed yes/no.
"""
import pandas as pd, numpy as np
import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
from pathlib import Path
from scipy.stats import chi2_contingency
from sklearn.model_selection import train_test_split
from sklearn.linear_model import LogisticRegression
from sklearn.preprocessing import OneHotEncoder, StandardScaler
from sklearn.compose import ColumnTransformer
from sklearn.pipeline import Pipeline
from sklearn.metrics import roc_auc_score

HERE = Path(__file__).parent
df = pd.read_csv(HERE / "data" / "bank-additional-full.csv", sep=";")
df["converted"] = (df["y"] == "yes").astype(int)
plt.rcParams.update({"axes.spines.top": False, "axes.spines.right": False, "figure.figsize": (9, 4.5)})
BLUE, GREY = "#1f4e78", "#b0b7c3"
out = []
base = df.converted.mean()
out.append(f"Contacts: {len(df):,} | Conversions {df.converted.sum():,} | Conversion rate {base:.1%}")

def seg(col, order=None, min_n=200):
    g = df.groupby(col, observed=True).converted.agg(["count", "mean"]).rename(columns={"count": "contacts", "mean": "conv_rate"})
    g = g[g.contacts >= min_n]
    if order is not None: g = g.reindex([o for o in order if o in g.index])
    g["lift_vs_avg"] = g.conv_rate / base
    return g

# Segments
df["age_group"] = pd.cut(df.age, [16, 24, 34, 44, 54, 64, 100], labels=["17-24", "25-34", "35-44", "45-54", "55-64", "65+"])
segments = {
    "age_group": seg("age_group", ["17-24", "25-34", "35-44", "45-54", "55-64", "65+"]),
    "job": seg("job").sort_values("conv_rate", ascending=False),
    "contact": seg("contact"),
    "poutcome": seg("poutcome").sort_values("conv_rate", ascending=False),
    "month": seg("month", ["mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], min_n=100),
}
with pd.ExcelWriter(HERE / "results_segments.xlsx") as xw:
    for k, v in segments.items():
        v.round(4).to_excel(xw, sheet_name=k)
for k, v in segments.items():
    p = chi2_contingency(pd.crosstab(df[k], df.converted))[1]
    out.append(f"\n{k} (chi-square p = {p:.1e}):\n" + v.round(3).to_string())

# Contact frequency: diminishing returns
df["calls"] = df.campaign.clip(upper=10)
calls = df.groupby("calls").converted.agg(["count", "mean"])
out.append("\nConversion by number of calls in this campaign (10 = 10+):\n" + calls.round(3).to_string())
share_wasted = (df.campaign > 5).mean()
conv_after5 = df.loc[df.campaign > 5, "converted"].mean()
out.append(f"Contacts with more than 5 calls: {share_wasted:.1%} of contacts, converting at {conv_after5:.1%}")

# Economic context
df["euribor_band"] = pd.cut(df.euribor3m, [0, 1.5, 4.5, 6], labels=["low (<1.5%)", "mid", "high (>4.5%)"])
eco = df.groupby("euribor_band", observed=True).converted.agg(["count", "mean"])
out.append("\nConversion by 3-month Euribor level:\n" + eco.round(3).to_string())

# Targeting model (call duration excluded: it is only known after the call, so it would leak the answer)
features_cat = ["job", "marital", "education", "default", "housing", "loan", "contact", "month", "day_of_week", "poutcome"]
features_num = ["age", "campaign", "previous", "emp.var.rate", "cons.price.idx", "cons.conf.idx", "euribor3m", "nr.employed"]
X = df[features_cat + features_num].copy()
X["was_contacted_before"] = (df.pdays != 999).astype(int)
features_num2 = features_num + ["was_contacted_before"]
Xtr, Xte, ytr, yte = train_test_split(X, df.converted, test_size=0.3, random_state=42, stratify=df.converted)
model = Pipeline([("prep", ColumnTransformer([("cat", OneHotEncoder(handle_unknown="ignore"), features_cat),
                                              ("num", StandardScaler(), features_num2)])),
                  ("lr", LogisticRegression(max_iter=2000, class_weight=None))])
model.fit(Xtr, ytr)
p = model.predict_proba(Xte)[:, 1]
auc = roc_auc_score(yte, p)
res = pd.DataFrame({"y": yte.values, "p": p}).sort_values("p", ascending=False).reset_index(drop=True)
res["decile"] = pd.qcut(res.index, 10, labels=range(1, 11))
dec = res.groupby("decile", observed=True).y.agg(["count", "sum", "mean"])
dec["cum_share_of_conversions"] = dec["sum"].cumsum() / dec["sum"].sum()
dec["lift"] = dec["mean"] / res.y.mean()
dec.round(3).to_csv(HERE / "results_targeting_deciles.csv")
top3 = dec["cum_share_of_conversions"].iloc[2]
out.append(f"\nTargeting model (logistic regression, no call duration): test AUC = {auc:.3f}")
out.append("Lift by decile (1 = customers the model ranks highest):\n" + dec.round(3).to_string())
out.append(f"Calling only the top 30% would reach {top3:.0%} of all subscribers.")

# Business case: cost per acquisition with and without targeting
COST_PER_CALL, VALUE_PER_SALE = 5.0, 120.0  # assumptions, EUR
n = len(res); conv_all = res.y.sum()
top = res.iloc[: int(n * 0.3)]
def econ(contacts, conv):
    cost = contacts * COST_PER_CALL; return cost, cost / conv, conv * VALUE_PER_SALE - cost
c1, cpa1, pr1 = econ(n, conv_all); c2, cpa2, pr2 = econ(len(top), top.y.sum())
out.append(f"\nBusiness case on test set (assumed {COST_PER_CALL:.0f} EUR per call, {VALUE_PER_SALE:.0f} EUR value per sale):")
out.append(f"  Call everyone : {n:,} calls, {conv_all} sales, cost per sale {cpa1:.0f} EUR, net {pr1:,.0f} EUR")
out.append(f"  Call top 30%  : {len(top):,} calls, {top.y.sum()} sales, cost per sale {cpa2:.0f} EUR, net {pr2:,.0f} EUR")
# best cut-off: keep calling deciles while their conversion rate is above break-even (cost / value)
be = COST_PER_CALL / VALUE_PER_SALE
cut = []
for k in range(1, 11):
    sub = res[res.decile.astype(int) <= k]; c, cpa, pr = econ(len(sub), sub.y.sum())
    cut.append([k * 10, len(sub), sub.y.sum(), round(cpa, 1), round(pr)])
cut = pd.DataFrame(cut, columns=["pct_called", "calls", "sales", "cost_per_sale", "net_value"])
cut.to_csv(HERE / "results_cutoff.csv", index=False)
best = cut.loc[cut.net_value.idxmax()]
out.append(f"  Break-even conversion rate = {be:.1%}. Best cut-off: call top {best.pct_called:.0f}% -> "
           f"{best.calls:,.0f} calls, {best.sales:.0f} sales, cost per sale {best.cost_per_sale:.0f} EUR, net {best.net_value:,.0f} EUR "
           f"({best.net_value - pr1:+,.0f} EUR vs calling everyone, {1 - best.calls / n:.0%} fewer calls)")

text = "\n".join(out); print(text); (HERE / "results_summary.txt").write_text(text + "\n")

# Charts
def barplot(g, title, fname, rotate=0):
    fig, ax = plt.subplots()
    ax.bar(g.index.astype(str), g.conv_rate * 100, color=[BLUE if v > base else GREY for v in g.conv_rate])
    ax.axhline(base * 100, ls="--", color="black", lw=0.8, label=f"Average {base:.1%}")
    ax.set_ylabel("Conversion rate (%)"); ax.set_title(title); ax.legend()
    plt.xticks(rotation=rotate, ha="right" if rotate else "center")
    fig.tight_layout(); fig.savefig(HERE / "charts" / fname, dpi=120); plt.close(fig)
barplot(segments["age_group"], "Conversion rate by age group", "1_age.png")
barplot(segments["job"], "Conversion rate by job", "2_job.png", rotate=35)
barplot(segments["poutcome"], "Conversion by result of previous campaign", "3_previous_outcome.png")
barplot(segments["month"], "Conversion rate by month of contact", "4_month.png")
fig, ax = plt.subplots()
ax.plot(calls.index, calls["mean"] * 100, marker="o", color=BLUE)
ax.set_xlabel("Number of calls to the same customer (10 = 10+)"); ax.set_ylabel("Conversion rate (%)")
ax.set_title("Diminishing returns: more calls, fewer conversions"); fig.tight_layout()
fig.savefig(HERE / "charts" / "5_call_frequency.png", dpi=120); plt.close(fig)
fig, ax = plt.subplots()
ax.plot([0] + list(np.arange(10, 101, 10)), [0] + list(dec.cum_share_of_conversions * 100), marker="o", color=BLUE, label="With targeting model")
ax.plot([0, 100], [0, 100], ls="--", color=GREY, label="Random calling")
ax.set_xlabel("% of customers called"); ax.set_ylabel("% of all subscribers reached"); ax.set_title(f"Gain chart: targeting model (AUC {auc:.2f})"); ax.legend()
fig.tight_layout(); fig.savefig(HERE / "charts" / "6_gain_chart.png", dpi=120); plt.close(fig)
