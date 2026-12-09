# Stock Market, Inflation & Valuation Analysis (S&P 500, 1990–2026)

**Area:** Finance · **Tools:** Python (pandas, matplotlib) · **Data:** real, public

## Question
What did a long-term stock investor really earn after inflation, how painful were the big crashes, and is the market expensive today?

## Data
Robert Shiller's monthly S&P 500 dataset (price, earnings, dividends, CPI, 10-year bond yield, CAPE), from [github.com/datasets/s-and-p-500](https://github.com/datasets/s-and-p-500). Saved in [`data/sp500_monthly.csv`](data/sp500_monthly.csv). I used 01/1990 to 12/2026 (December 2026 is the newest month and not complete yet).

## What I did
1. Calculated nominal and inflation-adjusted annual growth (CAGR).
2. Measured drawdowns (how far the index fell below its last high) and how long each crash took to recover.
3. Compared today's Shiller CAPE (price ÷ 10-year average real earnings) with its history.
4. Compared the stock earnings yield (1 ÷ CAPE) with the 10-year US government bond yield.

Run it: `pip install pandas matplotlib` then `python analysis.py`

## Key findings
| Metric | Result |
|---|---|
| Nominal price growth per year | **8.7%** |
| Average inflation per year | 2.7% |
| Real price growth per year | **5.9%** |
| 1,000 USD invested in 1990 | 21,784 USD (8,212 USD in today's money) |

| Crash | Max fall | Months from peak back to old high |
|---|---|---|
| Dot-com (2000–03) | −44% | 81 |
| Financial crisis (2007–09) | −51% | 65 |
| COVID (2020) | −19% | 7 |
| Rate-hike sell-off (2022) | −20% | 24 |

- **Inflation matters:** almost a third of the nominal return was eaten by inflation.
- **Crashes are long:** after 2000 and 2007, investors waited 5–7 years to get back to break-even.
- **The market looks expensive:** CAPE is about 38, above 91% of all months since 1990 (average 27).
- **Bonds look relatively attractive:** the CAPE earnings yield (2.6%) is well below the 10-year bond yield (5.1%), a much bigger gap than the long-term average.

## Charts
![Growth](charts/1_growth_nominal_vs_real.png)
![Drawdowns](charts/2_drawdowns.png)
![CAPE](charts/3_cape_valuation.png)
![Stocks vs bonds](charts/4_stocks_vs_bonds.png)

## Limits
Monthly average prices hide intra-month lows (e.g. the daily COVID fall was about −34%). Returns are price only, without dividends. This is an analysis exercise, not investment advice.

## What I learned
In the Yale Financial Markets course, taught by Robert Shiller, I learned about risk, inflation, bubbles and his CAPE valuation ratio. In this project I tested those ideas on his own S&P 500 dataset, using the data-handling and descriptive analysis skills from my Data Analysis course at Viadrina. The biggest lesson was how much inflation matters: almost a third of the nominal return disappeared, and crashes can take five to seven years to recover from.

I also learned to be careful with conclusions. A high CAPE says US stocks are expensive and points to more modest long-term returns, but it is not a timing tool: the market stayed "expensive" for most of 2017–2021 and kept rising. So I would not say "don't invest now". I would say: expect lower future returns, diversify beyond US stocks, and invest regularly over time instead of all at once.

Built with help from Claude (AI assistant) for code and structure; analysis reviewed and explained by me.
