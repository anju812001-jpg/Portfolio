# Marketing Campaign Analytics: Who Responds, and How to Target Better

**Area:** Marketing analytics / CRM · **Tools:** Python (pandas, scikit-learn, SciPy, matplotlib) · **Data:** real, public (41,188 customer contacts)

## Business question
A bank ran a direct-marketing campaign offering a term deposit, and only **11.3%** of contacted customers said yes.
The marketing team asks:
1. Which customer segments respond best?
2. When and how should we contact them?
3. How many calls are too many?
4. Can we predict who will say yes, so we stop wasting calls?

## Data
"Bank Marketing" dataset by Moro, Cortez & Rita (2014), [UCI Machine Learning Repository](https://archive.ics.uci.edu/dataset/222/bank+marketing): 41,188 phone contacts by a Portuguese bank, 2008–2010. It covers customer profile, contact details, campaign history and economic indicators. File: [`data/bank-additional-full.csv`](data/bank-additional-full.csv).

Run it: `pip install pandas scikit-learn scipy matplotlib openpyxl` then `python analysis.py`

## Key insights
**1. Students and retirees are the best audiences.**

| Segment | Conversion | vs. average |
|---|---|---|
| Age 65+ | 47.2% | 4.2× |
| Students | 31.4% | 2.8× |
| Retired | 25.2% | 2.2× |
| Age 17–24 | 24.0% | 2.1× |
| Age 35–54 | 8.7% | 0.8× |
| Blue-collar | 6.9% | 0.6× |

All segment differences are statistically significant (chi-square tests, p < 0.001).

**2. Past customers are gold.** People who said yes to a previous campaign convert at **65.1%**, 5.8× the average. Yet only 3% of contacts were in this group.

**3. Channel matters.** Mobile phone: 14.7%. Landline: 5.2%.

**4. More calls means diminishing returns.** Conversion drops from 13.0% on the first call to 3.6% after 10+ calls. 8% of contacts got more than 5 calls and converted at only 5.5%.

**5. The economic context drives demand.** When the 3-month Euribor was low (<1.5%), conversion was 24%; when high (>4.5%), it was 4.8%. The strong month effects (e.g. March, September to December above 40%) are partly the same effect: those months had few calls, made in the low-rate period. This is a correlation, not a pure seasonal effect.

**6. A simple targeting model works.** A logistic regression (AUC 0.80 on unseen test data) ranks customers by their chance of saying yes:
- the top 10% convert at 50.8% (4.5× lift)
- calling only the top 30% reaches **73% of all subscribers**

![Gain chart](charts/6_gain_chart.png)

## Business case
I assumed €5 per call and €120 value per new deposit customer, which gives a break-even conversion rate of 4.2%. On the test set:

| Strategy | Calls | Sales | Cost per sale | Net value |
|---|---|---|---|---|
| Call everyone | 12,357 | 1,392 | €44 | €105k |
| Call model's top 70% | 8,650 | 1,271 | €34 | **€109k** |

The result: **30% fewer calls, a 23% lower cost per sale and higher net value.** The call-centre time saved can go to past customers and mobile contacts.

## Recommendations
1. Build a "warm" list first: past responders, students, retirees, under-25s and over-60s.
2. Contact by mobile, not landline.
3. Cap calls at 3 per customer per campaign.
4. Use the model score to skip the bottom 30% of customers.
5. Time campaigns to the rate environment: deposits sell when alternatives pay little.

## More charts
![Age](charts/1_age.png)
![Job](charts/2_job.png)
![Previous outcome](charts/3_previous_outcome.png)
![Call frequency](charts/5_call_frequency.png)
![Month](charts/4_month.png)

## Method notes
- **Call duration was excluded** from the model. It is only known after the call ends, so it would "leak" the answer, an error common in published analyses of this dataset.
- Train/test split 70/30, stratified. The results are on the 30% test data the model never saw.
- Cost and value per call are my assumptions, for illustration.
- Detailed tables: [`results_segments.xlsx`](results_segments.xlsx), [`results_targeting_deciles.csv`](results_targeting_deciles.csv), [`results_cutoff.csv`](results_cutoff.csv), [`results_summary.txt`](results_summary.txt).

## What I learned
The most useful thing I learned is that good marketing is also about knowing whom not to contact. When the weakest 30% of customers were skipped, the bank saved a lot of calls and still kept most of the sales. I also learned that some data looks helpful but is a trap: call duration is only known after the call, so I left it out. This project uses what I learned in Data Analysis (1.3) and Consumer Behaviour at Viadrina.

Built with help from Claude (AI assistant) for code and structure; analysis reviewed and explained by me.
