# SME Credit Check – Bank Statements, KYC and Risk Score

**Area:** Credit risk and financial services operations · **Tools:** Excel (SUMIFS, COUNTIFS, AVERAGEIFS, MINIFS, SUMPRODUCT, INDEX/MATCH, DATEDIF, data validation, conditional formatting, charts), Python (pandas, openpyxl, matplotlib) · **Data:** fictional businesses, simulated bank statements, KYC rules based on the German Money Laundering Act (GwG)

## Business case
"Kiezkapital" is a fictional Berlin lender. It gives small businesses **revenue-based financing**: the business gets money now and pays back the advance plus a fixed fee as a small share of its daily card or online sales. When sales are slow, it pays back less that day.

In December 2026, **20 small businesses** apply: cafés, shops, online stores, agencies and trades. Each one sends 6 months of bank statements (June to November 2026), its company register details and a list of its owners.

The credit team asks for **one workbook** that:
1. turns 1,841 bank transactions into monthly sales, costs, balances and missed payments,
2. runs the KYC checks: ID, company register, beneficial owners, sanctions screening and the bank statement itself,
3. gives every business a risk score and a clear decision: **approve, refer to a person, or decline**,
4. works out a fair offer that the business can afford to repay,
5. makes a one-page credit memo for any business.

## Deliverable
[`sme_credit_check.xlsx`](sme_credit_check.xlsx), built by [`build_credit_check.py`](build_credit_check.py). Yellow cells are inputs; everything else is a live formula. Change a rule on the Settings sheet and every score, decision and offer updates.

| Sheet | What it does |
|---|---|
| Dashboard | Key figures, decision list for all 20 businesses, charts |
| How to use | Step-by-step guide and colour code |
| Settings & rules | Scoring points, risk bands, offer terms, knock-out rules, KYC rules, transaction categories |
| Applications | Business details, amount requested, revenue stated by the applicant, balances printed on the statement |
| Owners | 38 owner rows (people, a holding company and its owners) with their share, ID check and sanctions/PEP screening; finds the beneficial owners (more than 25%) |
| KYC checks | 11 checks per business, result Pass / Refer / Fail and a plain-language list of issues |
| Bank transactions | 1,841 transactions with category and a live running balance |
| Monthly cash flow | Sales, other inflows, business costs, operating cash flow, loan repayments, closing and lowest balance, missed payments |
| Risk score & decision | 7 factors → score 0–100 → band A–E → decision, reason and offer |
| Credit memo | Choose a business ID and get a one-page summary with a chart |

## How the decision works
**1. KYC first.** Based on the German Money Laundering Act (GwG):

| Check | Why it matters |
|---|---|
| ID valid on the decision date, name matches the register | We must know who we are dealing with (§11 GwG) |
| Company register: active, address matches | A company in liquidation cannot take on new debt |
| Beneficial owners: everyone with **more than 25%** identified and verified | §3 GwG. If nobody is above 25%, the managing directors count as beneficial owners |
| Transparency register entry for GmbH and UG | Required for all GmbH/UG since August 2021 |
| Sanctions and PEP screening | A potential match must be checked by a person before any money is paid |
| Account holder = business | A private account mixes personal and business money |
| Statement reconciles: opening balance + transactions = closing balance on the PDF | Finds edited PDF statements |
| Revenue on the application vs. bank data | Finds applicants who count owner deposits as sales |

**Fail** → decline. **Refer** → a person checks it before a decision.

**2. Knock-outs** (automatic decline): trading for less than 12 months, 4 or more missed payments, sales below €5,000 a month.

**3. Risk score** from the bank statements, 100 points:

| Factor | Max points |
|---|---|
| Average monthly sales | 15 |
| Sales trend (last 3 months vs. first 3) | 15 |
| Sales volatility (standard deviation ÷ average) | 15 |
| Operating cash margin (sales − business costs) ÷ sales | 15 |
| Months ending with a negative balance | 10 |
| Missed payments (returned direct debits) | 20 |
| Existing loan repayments ÷ sales | 10 |

Bands: **A** 80+, **B** 65+, **C** 55+ → approve · **D** 45+ → refer to a credit analyst · **E** below 45 → decline.

**4. Offer** = the lowest of: amount requested, a multiple of monthly sales (A 1.0×, B 0.8×, C 0.6×) and what the business can repay within 12 months from its share of sales (A 10%, B 12%, C 15%).

## Key results
| KPI | Value |
|---|---|
| Applications | 20 |
| Approved / referred / declined | 8 / 8 / 4 |
| Amount requested | €595,000 |
| Amount offered | €278,000 (81% of what the approved businesses asked for) |
| KYC pass / refer / fail | 11 / 8 / 1 |
| Businesses with missed payments | 6 |

**What the checks found:**
- **Glow Beauty Lounge UG** is in liquidation in the company register → KYC fail, decline.
- **FreshBox Meal Prep GmbH** says it makes €52,000 a month, but the bank data shows **€29,200**. The rest is €45,000 the owner paid in from a private account to cover losses. Sales fell 18%, and 3 direct debits bounced. Score 35 → decline.
- **Atelier Lindqvist Mode GmbH**: the closing balance printed on the PDF is **€18,400 higher** than opening balance + transactions. A possible edited statement → refer.
- **TechFix Repair Hub GmbH** scores 90, but its managing director is a potential match in the sanctions/PEP screening → refer. A high score is not enough without clean KYC.
- **Blitz Kurier UG**: a 45% owner has not been verified and there is no transparency register entry → refer.
- **Nomad Coffee Roasters GmbH** looks great (sales +42%) but started only 9 months ago → knock-out, decline.
- **Lotus Thai Imbiss UG**: negative balance every month and a bounced direct debit in 4 months → knock-out, decline.
- **Brauerei Wolkenbruch GmbH** asked for €120,000 but sells about €62,000 a month → offer capped at **€61,500**.

![Scores and decisions](charts/1_scores_and_decisions.png)
![Bank statements overview](charts/2_bank_statements_overview.png)
![KYC checks](charts/3_kyc_checks.png)
![Offer vs. request](charts/4_offer_vs_request.png)

## Recommendations for the credit team
- **Never count owner deposits, loans or tax refunds as sales.** Only money from customers is revenue. This one rule changed the FreshBox decision.
- **Always reconcile the statement.** Opening balance + transactions must equal the closing balance. Better still, use open banking data instead of PDF uploads.
- **Look at seasonality before judging the trend.** The bike shop and the gardening company show sales falling 27–31% from summer to autumn. That is normal for them, so an analyst should compare with last year before cutting the offer.
- **Refer, don't decline, when KYC is only incomplete.** 5 of the 8 referred businesses score 85 or more. A quick call or one missing document turns them into good customers.
- Review the Pixelbrot Studio case by hand: a design agency is paid by invoice, so its sales jump between months. The score punishes this, but the business may still be healthy.

## Method notes
- Sales = transactions with category "Sales" (card payouts, marketplace payouts, customer invoices, cash deposits).
- Business costs = all outgoing payments except loan repayments and owner withdrawals, minus money that came back from returned direct debits.
- Missed payment = a direct debit returned because the account did not have enough money (Rücklastschrift).
- Volatility uses the sample standard deviation of the 6 monthly sales figures.
- The Python script runs the same rules in pandas. Results were checked against the Excel formulas after a full recalculation: all 20 scores, bands, decisions and offers match. Python results are in [`results_decisions.csv`](results_decisions.csv).
- Simplified on purpose: no credit bureau data (e.g. SCHUFA or Creditreform), no daily balances, no industry risk.
- All businesses, people and numbers are invented. KYC rules are a simplified version of the German Money Laundering Act; sources are listed on the Settings sheet.

Run it: `pip install pandas matplotlib openpyxl` then `python build_credit_check.py`

## What I learned
I learned that a bank statement tells you much more than a profit and loss statement, but only if you sort every line into the right category. At first I counted all money coming in as revenue, and FreshBox looked healthy. When I took out the owner's own deposits, its sales were falling and it was losing money every month. I also learned that KYC comes before the score: a business with 90 points still cannot get money if we don't know who really owns it. The part I liked most was the statement check, because one simple formula (opening balance + transactions = closing balance) can catch an edited PDF.

Built with help from Claude (AI assistant) for code and structure; checks and results reviewed and explained by me.
