# GPU Cloud Unit Economics – What One NVIDIA B200 Server Earns and Costs

**Area:** Finance · FP&A · business model analysis · **Tools:** Excel (live formulas, NPV, IRR, INDEX/MATCH, sensitivity table), Python (matplotlib) · **Data:** real 2026 GPU prices, server price, power draw and German electricity price, plus clearly marked assumptions

## Business case
A European GPU cloud buys NVIDIA B200 servers, puts them in data centres and rents GPU time to AI teams: **on-demand** (billed per second) or **reserved** (contracts for a cluster). Before buying the next cluster, the CFO needs to know:
1. What does one billed GPU-hour really cost?
2. How busy must the GPUs be to break even?
3. When does a server pay back, and what if GPU prices keep falling?
4. What does a 512-GPU cluster mean for the P&L and cash flow?

## Deliverable
[`gpu_cloud_unit_economics.xlsx`](gpu_cloud_unit_economics.xlsx), built by [`build_model.py`](build_model.py). Yellow cells are inputs; everything else is a live formula, so the CFO can change a price or the utilisation and every sheet updates.

| Sheet | What it does |
|---|---|
| Inputs | 17 inputs, each with its source or marked as an assumption |
| Unit economics | Year-1 P&L for one server, cost per billed GPU-hour, break-even utilisation |
| 4-year plan | Price decline, revenue, costs, EBITDA, investment, cash flow, cumulative cash, NPV, IRR, payback, cluster totals |
| Sensitivity | 4-year NPV per server for 6 utilisation levels × 7 prices (42 live formulas) |
| Sources | Links and dates for every real number |

## Key inputs
| Input | Value | Source |
|---|---|---|
| B200 on-demand price | USD 10.89 per GPU-hour | Lyceum list price, [getdeploying.com](https://getdeploying.com/lyceum), 21 Dec 2026 |
| B200 reserved price | USD 8.87 per GPU-hour | Lambda 256+ GPU cluster, [computingforgeeks](https://computingforgeeks.com/gpu-cloud-pricing-explained-h100-b200/), 14 Dec 2026 |
| Cheapest B200 on-demand seen | USD 7.00 | Hyperstack, same source |
| 8-GPU HGX B200 server | USD 360k–470k (mid 415k), ~14 kW | [VRLA Tech](https://vrlatech.com/how-much-does-an-ai-server-cost-2026/), Dec 2026 |
| Electricity | 17.9 ct/kWh | German industry average 2026, [BDEW](https://www.bdew.de/media/documents/BDEW_Strompreisanalyse_102026_1.pdf) |
| Assumptions | 70% utilisation, 40% on-demand / 60% reserved, prices −20% a year, 4-year life, +15% for network/storage, PUE 1.2, colocation €150/kW/month, ops 10% of revenue, WACC 12% | my assumptions, all changeable |

## Key results (base case, one server)
| KPI | Value |
|---|---|
| Investment per server | USD 477,250 |
| Year-1 revenue | USD 474,764 |
| Year-1 EBITDA | USD 367,354 (77% margin) |
| Full cost per billed GPU-hour | **USD 4.62** (hardware 2.43, electricity 0.62, colocation 0.60, operations 0.97) |
| Break-even utilisation | **29%** (cash break-even 10%) |
| 4-year NPV at 12% | USD 328,401 |
| IRR | 48% |
| Payback | Year 2 |
| 512-GPU cluster (64 servers) | USD 30.5m investment, USD 30.4m year-1 revenue, NPV USD 21.0m |

![Cost per GPU-hour](charts/1_cost_per_gpu_hour.png)

**Hardware is more than half of the cost.** Electricity is only about 13%, even at German prices, so the real risk is not power but **paying for GPUs that sit idle**.

![Break-even](charts/2_break_even_utilisation.png)

![Cash flow scenarios](charts/3_cash_flow_scenarios.png)

Even if prices fall 35% a year, a server still pays back in year 2 (NPV USD 147k). The model is much more sensitive to **utilisation**:

![NPV sensitivity](charts/4_npv_sensitivity.png)

- At the cheapest market price (USD 7.00) the server still makes money at 70% utilisation (NPV USD 55k), but break-even rises to 41%.
- At 50% utilisation the base case barely beats the cost of capital (NPV USD 46k).
- At 40% utilisation the server loses money at every price in the table.

## Recommendations for the CFO
1. **Sell reserved capacity first.** Reserved contracts lock in utilisation, and utilisation drives value more than the last dollar of price.
2. **Track utilisation weekly per cluster** as the main KPI, with an alert below 50%.
3. **Buy in steps:** add servers when existing clusters run above ~70%, instead of buying a big cluster ahead of demand.
4. **Plan for price falls:** the business case should still work at −35% a year, which this one does.
5. **Use the on-demand premium** (USD 10.89 vs 8.87 reserved) for short, flexible workloads, not as the base plan.

## Method notes
- Billed GPU-hours = 8 GPUs × 8,760 hours × utilisation. Blended price = on-demand share × on-demand price + reserved share × reserved price.
- Electricity = 14 kW × PUE × 8,760 h × price per kWh, converted to USD. Colocation is charged on IT power.
- Depreciation is straight-line over 4 years with no resale value (conservative: used B200s may still sell for a lot).
- Break-even utilisation is where year-1 EBIT = 0. NPV uses EBITDA as cash flow (before tax, no working capital or financing).
- Left out on purpose: staff and sales costs above the server level, network bandwidth, taxes and debt interest. A real model would add these at company level.
- This is my own outside-in model from public prices. It is not based on any company's internal numbers.

Run it: `pip install openpyxl matplotlib numpy` then `python build_model.py`

## What I learned
I learned that a GPU cloud is a utilisation business. Before building the model, I thought electricity in Germany would be the big cost, but the GPUs themselves are more than half of the cost of every hour. A server can be very profitable at 70% use and lose money at 40%, so selling reserved capacity matters more than winning on price. I also learned to build a model where every number is either sourced or clearly marked as my assumption, so a CFO can challenge each one.

Built with help from Claude (AI assistant) for code and structure; inputs, checks and conclusions reviewed and explained by me.
