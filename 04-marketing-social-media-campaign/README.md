# "Back to the Kiez": Local Social Media Campaign Plan & Results Report

**Area:** Marketing / social media / community · **Tools:** Excel, Python (pandas, SciPy); Canva and Instagram & TikTok Ads planned for the real campaign · **Data:** campaign plan is complete; results are simulated for practice

## Situation
In [project 02](../02-controlling-budget-vs-actual/), controlling found that the Friedrichshain branch of the (fictional) bakery-café chain **Korn & Krume** lost about 10% of its customers from May 2026. Road works outside the shop reduced walk-in traffic, and the branch missed its profit plan by 39 k€.

**My brief:** win back footfall with an 8-week, €3,000 local campaign, starting February 2027.

## Strategy

**Target groups (personas)**
| Persona | Who | What they need | How we reach them |
|---|---|---|---|
| "Lena, 23" | Student near Ostkreuz / HTW, budget-aware | Cheap, cosy place to study | Instagram, TikTok, student deal, flyers in dorms |
| "Jonas, 31" | Young professional, works from home in Friedrichshain | Quick quality breakfast, good coffee | Instagram, Google Maps, delivery apps |
| "Ingrid, 67" | Long-time neighbour, loyal regular | Familiar faces, reliability | In-store, Google Business Profile, word of mouth |

**SMART goals (8 weeks)**
- Bring weekly transactions back to budget level (about 1,470 a week, from about 1,320).
- 1,200 coupon redemptions.
- 800 new Instagram followers.
- Organic engagement rate of 4% or more.
- Return on campaign cost of 1.5 or more (incremental gross profit ÷ cost).

**Key message:** *"Road works outside, same bread inside."* The campaign leads with honesty and with real people from the Kiez, and avoids a generic discount push.

**Content pillars:** Behind the oven (real bakers at 5 a.m.) · Kiez stories (regulars and neighbouring shops) · Student deal (20% off 2–5 pm, code KIEZ20) · Product of the week · Community (#MeinKiezFrühstück photo challenge)

**Channel mix and budget (€3,000)**
| Item | € |
|---|---|
| Instagram & TikTok paid boosts, 2 km geo-targeting, ages 18–35 | 1,200 |
| 3 local micro-influencers (5–20k followers) | 750 |
| Wolt / Lieferando promotion during road works | 400 |
| 2,000 flyers with QR code at Ostkreuz and student dorms | 250 |
| Student discount cost (expected) | 300 |
| Equipment & Canva Pro | 100 |

## Deliverables
- [`content_calendar.xlsx`](content_calendar.xlsx): 48 planned posts over 8 weeks, with date, channel, weekly theme, format, draft caption and post time, plus Budget and KPI framework sheets.
- [`campaign_results.xlsx`](campaign_results.xlsx): weekly results dashboard, A/B test and ROI summary.
- [`build_campaign.py`](build_campaign.py): generates both files and the charts.

## Results report (simulated data)
| KPI | Target | Result | |
|---|---|---|---|
| Weekly transactions, week 8 | ≈1,470 | 1,447 (−1.6% vs. budget, +10% vs. pre-campaign) | 🟡 almost |
| Coupon redemptions | 1,200 | 705 | 🔴 missed |
| New followers | 800 | 917 | 🟢 |
| Avg. engagement rate | ≥4% | 5.1% | 🟢 |
| Return on cost | ≥1.5 | 1.28 (€3,825 incremental gross profit on €3,000) | 🔴 below target |
| Cost per redemption | – | €4.26 | |

![Transactions](charts/1_transactions.png)
![Redemptions](charts/2_redemptions.png)

**A/B test: which ad creative works better?** Same budget, same audience, weeks 2–3:
- A, product photo: CTR 1.15%
- B, 5 a.m. baker Reel with real staff: CTR **1.60%**, +39%
- Two-proportion z-test: z = 4.01, p = 0.0001, so the difference is statistically significant. I moved the remaining paid budget to Reel-style creatives.

![A/B test](charts/3_ab_test.png)

## What worked, what didn't, what next
- ✅ **Authentic content wins.** Behind-the-scenes Reels beat polished product photos, and engagement rose over time.
- ✅ **Influencers gave a short, strong spike** (weeks 3–5) but faded fast.
- ❌ **Redemptions missed the target.** Many new customers came without using a code, so codes under-count the real effect. Next time: a stamp card or loyalty app for better tracking.
- ❌ **The 8-week return (1.28) is below target**, but the new customers are likely to keep coming. If half of the extra traffic stays for 6 more months, the return passes 3.
- ➡️ **Next:** keep 2 Reels a week organically, drop the flyers (lowest response), and launch a loyalty card.

## Limitations
The uplift is measured against the pre-campaign level. A stronger method is to compare with a control branch that had no campaign, such as Kreuzberg (difference-in-differences), to separate the campaign effect from seasonality. All results data is simulated; the business and brand are fictional.

## What I learned
I learned that real people work better than perfect product photos. The Reel with the bakers at 5 a.m. got many more clicks than the photo, which fits what I studied in Consumer Behaviour and Marketing Communication at Viadrina. I also learned to be honest when a result misses the target: the coupon codes did not show the full effect, because many new customers came without using a code. Next time I would plan better tracking from the first day, for example with a stamp card.

Built with help from Claude (AI assistant) for code and structure; strategy and analysis reviewed and explained by me.
