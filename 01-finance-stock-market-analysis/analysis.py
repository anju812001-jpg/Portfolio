"""
Stock market, inflation and valuation analysis (S&P 500, 1990-2026)

Questions:
1. What return did a long-term investor actually earn after inflation?
2. How bad were the big crashes, and how long did recovery take?
3. Is the market expensive today compared with history (CAPE / PE10)?
4. How do stocks compare with long-term government bond yields?

Data: Robert Shiller's monthly S&P 500 dataset, via github.com/datasets/s-and-p-500
"""
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from pathlib import Path

HERE = Path(__file__).parent
df = pd.read_csv(HERE / "data" / "sp500_monthly.csv", parse_dates=["Date"]).set_index("Date")
df = df.loc["1990-01-01":]

out = []

# 1. Nominal vs real annualised return (price only)
years = (df.index[-1] - df.index[0]).days / 365.25
nominal_cagr = (df["SP500"].iloc[-1] / df["SP500"].iloc[0]) ** (1 / years) - 1
real_cagr = (df["Real Price"].iloc[-1] / df["Real Price"].iloc[0]) ** (1 / years) - 1
inflation = (df["Consumer Price Index"].iloc[-1] / df["Consumer Price Index"].iloc[0]) ** (1 / years) - 1
out.append(f"Period: {df.index[0]:%m/%Y} to {df.index[-1]:%m/%Y} ({years:.1f} years)")
out.append(f"Nominal price return (CAGR): {nominal_cagr:.1%}")
out.append(f"Average inflation (CPI):      {inflation:.1%}")
out.append(f"Real price return (CAGR):     {real_cagr:.1%}")
out.append(f"1,000 USD invested in 01/1990 grew to {1000*df['SP500'].iloc[-1]/df['SP500'].iloc[0]:,.0f} USD "
           f"(worth {1000*df['Real Price'].iloc[-1]/df['Real Price'].iloc[0]:,.0f} USD in today's money)")

# 2. Drawdowns
peak = df["SP500"].cummax()
dd = df["SP500"] / peak - 1
crashes = {"Dot-com crash": ("2000-01", "2006-12"),
           "Financial crisis": ("2007-06", "2013-12"),
           "COVID crash": ("2020-01", "2020-12"),
           "2022 rate-hike sell-off": ("2022-01", "2024-03")}
out.append("\nBiggest crashes (monthly data):")
rows = []
for name, (a, b) in crashes.items():
    w = dd.loc[a:b]
    trough = w.idxmin()
    pre_peak = df["SP500"].loc[:trough].idxmax()
    rec = df.loc[trough:][df["SP500"].loc[trough:] >= df["SP500"].loc[pre_peak]]
    rec_date = rec.index[0] if len(rec) else None
    months = (rec_date.year - pre_peak.year) * 12 + rec_date.month - pre_peak.month if rec_date is not None else None
    rows.append((name, f"{w.min():.0%}", f"{pre_peak:%m/%Y}", f"{trough:%m/%Y}",
                 f"{rec_date:%m/%Y}" if rec_date is not None else "not yet", months))
    out.append(f"  {name}: {w.min():.0%} fall, peak {pre_peak:%m/%Y}, low {trough:%m/%Y}, "
               f"back to old high {rec_date:%m/%Y} ({months} months)" if rec_date is not None else f"  {name}: {w.min():.0%}")
pd.DataFrame(rows, columns=["Event", "Max fall", "Peak", "Low", "Recovered", "Months peak to recovery"]) \
  .to_csv(HERE / "results_crashes.csv", index=False)

# 3. Valuation
pe = df["PE10"].dropna()
out.append(f"\nCAPE (PE10) now: {pe.iloc[-1]:.1f} | average since 1990: {pe.mean():.1f} | "
           f"higher than {(pe < pe.iloc[-1]).mean():.0%} of months since 1990")

# 4. Earnings yield vs bond yield
ey = 100 / pe
gap = ey - df["Long Interest Rate"].reindex(pe.index)
out.append(f"CAPE earnings yield now: {ey.iloc[-1]:.1f}% vs 10-year US bond yield {df['Long Interest Rate'].iloc[-1]:.1f}% "
           f"(gap {gap.iloc[-1]:+.1f} points; average gap since 1990 {gap.mean():+.1f})")

text = "\n".join(out)
print(text)
(HERE / "results_summary.txt").write_text(text + "\n")

# Charts
plt.rcParams.update({"figure.figsize": (10, 5), "axes.spines.top": False, "axes.spines.right": False})

fig, ax = plt.subplots()
(df["SP500"] / df["SP500"].iloc[0] * 1000).plot(ax=ax, label="Nominal", color="#2a6fdb")
(df["Real Price"] / df["Real Price"].iloc[0] * 1000).plot(ax=ax, label="After inflation", color="#e07b39")
ax.set_title("Growth of 1,000 USD in the S&P 500 (price only), 1990-2026"); ax.set_ylabel("USD"); ax.legend()
fig.tight_layout(); fig.savefig(HERE / "charts" / "1_growth_nominal_vs_real.png", dpi=120)

fig, ax = plt.subplots()
ax.fill_between(dd.index, dd * 100, 0, color="#c0392b", alpha=0.6)
ax.set_title("Drawdown: % below previous all-time high"); ax.set_ylabel("%")
fig.tight_layout(); fig.savefig(HERE / "charts" / "2_drawdowns.png", dpi=120)

fig, ax = plt.subplots()
pe.plot(ax=ax, color="#6c3483"); ax.axhline(pe.mean(), ls="--", color="grey", label=f"Average {pe.mean():.1f}")
ax.set_title("Shiller CAPE (PE10): how expensive is the market?"); ax.legend()
fig.tight_layout(); fig.savefig(HERE / "charts" / "3_cape_valuation.png", dpi=120)

fig, ax = plt.subplots()
ey.plot(ax=ax, label="CAPE earnings yield (%)", color="#2a6fdb")
df["Long Interest Rate"].plot(ax=ax, label="10-year US bond yield (%)", color="#7f8c8d")
ax.set_title("Stocks vs bonds: earnings yield vs bond yield"); ax.legend()
fig.tight_layout(); fig.savefig(HERE / "charts" / "4_stocks_vs_bonds.png", dpi=120)
