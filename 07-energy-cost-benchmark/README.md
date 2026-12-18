# Renewable Energy Cost Benchmark – Solar PV, Onshore Wind and Battery Storage in Germany

**Area:** Cost control / project controlling (energy) · **Tools:** Excel (live formulas), Python (pandas, matplotlib, openpyxl) · **Data:** real, public (Fraunhofer ISE, IRENA, BloombergNEF, Destatis)

## Business question
A renewable energy developer builds solar parks, wind farms and battery storage. Before signing a contract, cost control has to answer:
1. **What should a project cost?** What is a normal CAPEX per MW (or per MWh for batteries) in Germany?
2. **How have costs changed**, and how much of that is only inflation?
3. **Which cost drivers matter most** for the cost per kWh: equipment price, interest rate, site quality or O&M?
4. **Is a supplier quote too high?**

## Data
I typed every number in by hand from public studies and wrote down where each one comes from (study, table, page) in [`data/cost_data_sources.csv`](data/cost_data_sources.csv).

| Source | What I used |
|---|---|
| [Fraunhofer ISE LCOE study 2024](https://www.ise.fraunhofer.de/content/dam/ise/en/documents/publications/studies/EN2024_ISE_Study_Levelized_Cost_of_Electricity_Renewable_Energy_Technologies.pdf) (also [2021](https://www.ise.fraunhofer.de/content/dam/ise/en/documents/publications/studies/EN2021_Fraunhofer-ISE_LCOE_Renewable_Energy_Technologies.pdf) and [2018](https://www.ise.fraunhofer.de/content/dam/ise/en/documents/publications/studies/EN2018_Fraunhofer-ISE_LCOE_Renewable_Energy_Technologies.pdf)) | German CAPEX bands, O&M, interest rates (WACC), cost per kWh (LCOE) |
| [IRENA, Renewable Power Generation Costs in 2024](https://www.irena.org/-/media/Files/IRENA/Agency/Publication/2025/Jul/IRENA_TEC_RPGC_in_2024_Summary_2025.pdf) | Global installed cost 2010 vs. 2024 |
| [BloombergNEF battery price survey, Dec 2025](https://www.energy-storage.news/li-ion-battery-pack-prices-fell-8-since-last-year-despite-metals-prices-rising-bloombergnef-says/) (via Energy-Storage.news) | Battery pack prices 2010–2025 |
| [Destatis consumer price index](https://www.destatis.de/DE/Presse/Pressemitteilungen/2026/01/PD26_019_611.html) (table 61111-0001) | German inflation, to convert old prices into 2024 euros |

Run it: `pip install pandas matplotlib openpyxl` then `python benchmark.py`

## Deliverable
[`energy_cost_benchmark.xlsx`](energy_cost_benchmark.xlsx), built by [`benchmark.py`](benchmark.py). Yellow cells are inputs; everything else is a live formula.

| Sheet | What it shows |
|---|---|
| Summary | Key findings and recommendations |
| Germany CAPEX | 2018, 2021 and 2024 cost bands, midpoints, converted to 2024 euros with the CPI |
| Global trend | IRENA 2010 vs. 2024 and battery pack prices |
| LCOE calculator | My own cost-per-kWh model for solar and wind, checked against Fraunhofer's range |
| Sensitivity | What happens if CAPEX, yield, interest rate or O&M change |
| Cost drivers 21-24 | How much of the change came from CAPEX and how much from interest rates |
| Battery storage | Project cost for a 10 MW / 20 MWh battery and a rough storage cost per kWh |
| Quote checker | Type in a supplier price and see if it is inside the benchmark band |
| Source data, CPI, Sources | All raw numbers and links |

## Key findings
**1. Benchmark bands for Germany (Fraunhofer ISE 2024)**

| Technology | CAPEX band | Per MW / MWh |
|---|---|---|
| Solar PV, utility-scale | 700–900 €/kW | €0.7–0.9 m per MW |
| Onshore wind | 1,300–1,900 €/kW | €1.3–1.9 m per MW |
| Battery storage, utility-scale | 400–600 €/kWh | €0.4–0.6 m per MWh |

**2. Inflation hides the real trend.** German prices rose 15.7% from 2021 to 2024. In normal euros, solar PV got 20% more expensive (665 → 800 €/kW). In 2024 euros it was only **+4%**. Onshore wind fell **−19%** and batteries **−28%** after inflation.

![German CAPEX before and after inflation](charts/1_germany_capex_real.png)

**3. Over the long term, costs collapsed.** Worldwide, the installed cost of solar PV fell 87% from 2010 to 2024, battery storage 93% and onshore wind 55% (IRENA). Battery pack prices fell from $1,474 to $108 per kWh, and packs for stationary storage cost only $70 in 2025 (BNEF).

![Global cost decline](charts/2_global_cost_decline.png)

**4. Solar and wind are the cheapest new power in Germany.** They cost 4–9 ct/kWh, against 11–18 ct for new gas plants and 15–29 ct for coal. Even solar with a battery (6–11 ct) is mostly cheaper than new gas plants. My own simple model gives **5.7 ct for solar** and **6.0 ct for wind**, both inside the Fraunhofer ranges (white diamonds).

![LCOE Germany 2024](charts/3_lcoe_germany_2024.png)

**5. The interest rate matters as much as the equipment price.**

| 2021 → 2024 (my model) | Solar PV | Onshore wind |
|---|---|---|
| Cost per kWh with 2021 CAPEX and 2021 interest rate | 5.01 ct | 6.48 ct |
| Effect of CAPEX change (in 2024 €) | +0.15 ct | −0.84 ct |
| Effect of higher interest rate (WACC) | **+0.53 ct** | **+0.39 ct** |
| 2024 | 5.68 ct | 6.03 ct |

For solar, most of the increase came from **higher financing costs**, not from more expensive equipment. In the sensitivity test, a 2 percentage point higher interest rate raises the cost per kWh more than 20% higher CAPEX does. Site quality (energy yield) matters most of all.

![Sensitivity](charts/4_sensitivity.png)

**6. Batteries.** A 10 MW / 20 MWh battery (2 hours) costs about €8–12 million in Germany today. With my own assumptions (15 years, 300 full cycles a year), storage costs roughly 17 ct per kWh released, before the cost of the charging power.

![Battery pack prices](charts/5_battery_pack_prices.png)

## Recommendations for cost control
- Use the 2024 bands as a **first check for supplier quotes**. In the example, a solar quote of 950 €/kW is above the band, so I would ask for a cost breakdown. A battery quote below the band should be checked for missing scope (grid connection, installation).
- **Always compare costs in the same year's euros.** Otherwise inflation looks like a cost increase.
- **Track financing costs as closely as equipment costs.** They are a major driver of the cost per kWh.
- **Re-check battery budgets often** (e.g. every quarter), because prices are falling quickly.
- **Site quality first:** a better site lowers the cost per kWh more than any discount on equipment.

## Method notes and limits
- Fraunhofer gives cost **bands** based on market data, not real project invoices. I use the midpoint of each band.
- I convert old values into 2024 euros with the German CPI. The CPI measures consumer prices, not construction prices, so this is a simple approximation.
- My LCOE model: LCOE = (CAPEX × capital recovery factor + fixed O&M) / kWh per kW per year + variable O&M. It leaves out degradation, taxes and decommissioning, so it is a little lower than Fraunhofer's full model.
- The energy yield (1,000 kWh/kW for solar, 2,500 full-load hours for wind) is my assumption inside Fraunhofer's ranges. The battery lifetime, cycles and O&M are my assumptions too, and are marked in the workbook.
- IRENA figures are global averages in US dollars, so I only use them for the long-term trend, not as German benchmarks.
- The 2018 battery figure in Fraunhofer's study covers a different system type, so I left it out of the comparison.
- The supplier quotes in the quote checker are invented examples.

## What I learned
I learned that comparing prices from different years is only fair after removing inflation. At first, solar looked 20% more expensive than in 2021, but after inflation it was only 4%. The biggest surprise was that the interest rate changed the cost per kWh as much as the price of the panels or turbines, because solar and wind parks are paid almost fully at the start. This connects to Management Control and Data Analysis at Viadrina and to Cost Accounting in my B.Com. Next time I would add real tender results from the Bundesnetzagentur and build the same benchmark in Power BI.

Built with help from Claude (AI assistant) for data collection, code and structure; analysis reviewed and explained by me.
