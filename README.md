# Northwind Sales & Profitability Analysis

> Revenue nearly doubled from 2021 to 2025, but gross margin fell every year. I used SQL to find out why. About 93% of the margin drop comes from product costs rising faster than prices, not from discounting. I also found a single key account that brings in 9.5% of revenue while receiving 37% of all discount dollars.

**Tools:** SQL (SQLite) · Python · Excel (dashboard and charts) · Power BI dashboard *(in progress)*
**Dataset:** Northwind Traders global sales data, 2021–2025: 21,923 order lines across 8,045 orders for a fictional specialty-food distributor, including shipping, discount, and unit-cost fields. See the [data dictionary](data/README.md).

![Excel dashboard](images/dashboard.png)

📊 **[Download the Excel workbook](analysis/northwind_analysis.xlsx)**: dashboard, key findings, one tab per SQL query, and the SQL itself.

---

## 1. Business Problem

- **Stakeholder:** VP of Sales and Finance leadership at Northwind Traders
- **Problem:** Sales are growing quickly, but each dollar of revenue earns less profit than it used to. Leadership doesn't know whether to blame discounting, the product mix, specific customers, or costs.
- **Goal:** Explain what drives revenue and margin, and recommend where to act.

### Key Questions
1. How fast is revenue growing, and is profit keeping up?
2. What is causing the margin decline: discounts or costs?
3. Do discounts actually buy enough extra volume to pay for themselves?
4. How dependent is the business on its largest customers, and how are they priced?
5. How do sales reps compare on profit, not just revenue?
6. Are there seasonal peaks, shipping problems, or customers at risk of leaving?

---

## 2. Approach

| Step | What I did | Tools |
|------|------------|-------|
| Data validation | Loaded the Excel data into a SQLite database and checked it: row counts match the source, 0 missing values, every line total = price × quantity × (1 − discount), and every order total = sum of its lines | Python, SQL |
| Data modeling | Built one SQL view that adds revenue, cost, profit, freight split per line, days to ship, and month to every order line ([`00_create_enriched_view.sql`](sql/00_create_enriched_view.sql)) | SQL |
| Analysis | Wrote 14 numbered queries, one per business question, using window functions (`RANK`, `NTILE`, `LAG`, running `SUM OVER`) for Pareto, growth, and ranking analysis | SQL |
| Reporting | A Python script runs every query and writes a formatted Excel workbook: a one-page dashboard, a Key Findings sheet, one sheet per query, and the SQL itself | Python, Excel |

**Key metric definitions**
- **Revenue** = `Unit Price × Quantity × (1 − Discount)`
- **Cost** = `Unit Cost × Quantity`
- **Gross Profit** = `Revenue − Cost`
- **Gross Margin** = `Gross Profit ÷ Revenue`
- **Average Order Value** = `Total Revenue ÷ Number of Orders`
- **Days to Ship** = `Shipped Date − Order Date`

**One data trap handled:** order-level fields (order total, freight) repeat on every line of a multi-line order, so summing them across rows would double-count. Order-level metrics are de-duplicated to one row per order first.

**Fair comparisons:** the 2025 data ends in September, so year-over-year comparisons use **January–September only** for every year.

### Headline numbers (Jan 2021 – Sep 2025)

| Revenue | Gross Profit | Gross Margin | Orders | Avg Order Value | Avg Days to Ship |
|---|---|---|---|---|---|
| $12,550,671 | $4,866,131 | 38.8% | 8,045 | $1,560 | 5.5 |

---

## 3. Key Findings

**1. Revenue is growing fast, but margin is shrinking every year.**
Jan–Sep revenue grew from $1,202,325 (2021) to $2,327,856 (2025): 2,327,856 ÷ 1,202,325 − 1 = **+93.6%**. Over the same period, gross margin fell from **40.4% to 36.9%**, a drop of 3.5 percentage points.

**2. Rising product costs, not discounts, are driving the margin decline.**
Cost as a share of list price rose from 57.7% to 61.0% (+3.3 points), while the average discount rate stayed flat at 3.1–3.3%. Margin *before* discounts fell from 42.3% to 39.0%, which accounts for 3.3 of the 3.5-point drop (3.3 ÷ 3.5 ≈ **93%**).

**3. Deep discounts buy little extra volume and cut profit per line in half.**
Lines at a 25% discount sell 24.2 units on average vs 19.1 at no discount (+27% volume). But margin falls from 40.8% to 20.3%, and profit per line falls from **$234 to $117**.

**4. One customer is 9.5% of revenue and gets 5× the discount rate of everyone else.**
Save-a-lot Markets brought in $1,194,593, which is 3.4× the #2 customer ($353,306). Its average discount is **11.2% vs 2.2%** for all other customers (11.2 ÷ 2.2 ≈ 5×), its margin is 31.2% vs 39.6%, and it receives **36.7% of every discount dollar** the company gives.

**5. The #1 sales rep by revenue has the lowest margin.**
Maria Reyes leads in revenue ($2.53M) but earns a 34.4% margin vs 39.4–40.8% for the other five reps. Even excluding Save-a-lot, she discounts 5.2% vs 0.7–2.2% for every other rep.

**6. Q4 brings in 37.6% of annual revenue in 25% of the year.**
Seasonality index (a month's revenue ÷ the average month, 2021–2024): October 1.59, November 1.62, December 1.31. Q4 share = (1.586 + 1.616 + 1.312) ÷ 12 = **37.6%**.

**7. South American customers wait about 6× longer for shipments.**
Average days to ship: Argentina 10.7, Brazil 9.7, and Venezuela 9.4, vs 1.7 for the USA (10.66 ÷ 1.73 = **6.2×**). Only 16–29% of their orders ship within 7 days, vs 74% overall, and Brazil is the #3 market by revenue ($1.09M).

**8. Seven 2024 customers haven't ordered in 2025.**
They spent **$239,014 in 2024**, which is 7.6% of 2024 revenue (239,014 ÷ 3,135,189). Six of the seven last ordered in Nov–Dec 2024. *Caveat:* 2025 data ends in September, so some may still return in Q4.

**9. Beverages is the profit engine, led by one premium wine.**
Beverages is 25.1% of revenue but 30.9% of gross profit (47.7% margin). One product, Côte de Blaye, alone is 14.5% of revenue and 17.5% of gross profit. Meat/Poultry has the lowest category margin (23.5%).

---

## 4. Recommendations

| # | Recommendation | Based on finding | Expected impact |
|---|----------------|------------------|-----------------|
| 1 | **Run a pricing review** and raise list prices where unit costs have outpaced them | #1, #2 | Recovering the 3.3-point cost squeeze on 2025's pace (~$2.3M Jan–Sep revenue) is worth roughly $75K in gross profit over 9 months (2,327,856 × 0.033 ≈ $76.8K) |
| 2 | **Require manager approval for discounts above 10%** | #3 | Stops trading half the profit per line for 27% more units |
| 3 | **Renegotiate Save-a-lot terms** with volume tiers instead of flat deep discounts | #4 | Protects the largest account while reducing its 36.7% share of all discount dollars |
| 4 | **Add margin and discount rate to sales rep scorecards**, not just revenue | #5 | Rewards profitable selling, not discounted volume |
| 5 | **Plan inventory and staffing for the October–November peak** | #6 | Avoids stockouts and late shipments in the highest-revenue months |
| 6 | **Set a 7-day shipping target for South America**; review carriers or a regional warehouse | #7 | Improves service in the #3 market (Brazil) |
| 7 | **Launch a win-back campaign** for the 7 lapsed customers before Q4 | #8 | Up to $239K of annual revenue at stake |
| 8 | **Secure Côte de Blaye supply** and review Meat/Poultry pricing | #9 | Protects 17.5% of gross profit tied to one product |

---

## 5. Limitations & Next Steps

- **Sample data:** Northwind is a fictional teaching dataset, so the findings show the method, not real market behavior.
- **Partial 2025:** the data ends September 30, 2025. Year comparisons use Jan–Sep to stay fair, and the lapsed-customer list may shrink by year end.
- **Correlation, not causation:** the discount analysis shows how deeply discounted lines perform. It doesn't prove what those customers would have bought without the discount.
- **Next steps:** build an interactive Power BI dashboard, test price elasticity by category, and forecast the Q4 2025 peak.

---

## How to Reproduce

The raw data is course material, so it is **not included** in this repository (see [data/README.md](data/README.md)). With the source file placed at `data/northwind_sales_2021_2025.xlsx`:

```bash
python -m pip install openpyxl
python scripts/load_to_sqlite.py    # Excel -> data/northwind.db (standard library only)
python scripts/build_analysis.py    # runs sql/00-14 -> analysis/northwind_analysis.xlsx
```

## Repository Structure

```
northwind-analysis/
├── data/          # Data dictionary (raw data kept local, not committed)
├── sql/           # 15 SQL files: 00 builds the enriched view, 01-14 each answer one question
├── analysis/      # northwind_analysis.xlsx: dashboard + one tab per query (summary tables only)
├── scripts/       # Python: load Excel into SQLite; run queries and build the Excel workbook
├── images/        # Dashboard screenshot used in this README
└── README.md
```

## About Me

**Tishe**, Information Technology student at Arizona State University (Ira A. Fulton Schools of Engineering), working toward product management and business systems analyst roles.
[LinkedIn](https://www.linkedin.com/in/oluwatishe-subair-23727b337) · [Other projects](https://github.com/Tishe-05)
