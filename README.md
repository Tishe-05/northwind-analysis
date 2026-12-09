# Northwind Sales Analysis

> One-sentence summary of the project and its most important finding.
> *Example: "Analyzed 2 years of Northwind orders to find that 20% of customers drive 65% of revenue, and recommended a retention program for them."*

**Tools:** SQL · Excel · Python (pandas) · Tableau
**Dataset:** [Northwind Traders sample database](https://github.com/microsoft/sql-server-samples/tree/master/samples/databases/northwind-pubs). It tracks a fictional food distributor's orders, customers, products, employees, and suppliers.

---

## 1. Business Problem

*What question does the business need answered, and why does it matter?*

- **Stakeholder:** e.g., VP of Sales
- **Problem:** e.g., Revenue growth has slowed, and leadership doesn't know which customers, products, or regions are behind it.
- **Goal:** e.g., Find the main revenue drivers and the underperforming segments so the team can decide where to focus next quarter.

### Key Questions
1. Which products and categories generate the most revenue and margin?
2. Who are the most valuable customers, and how concentrated is revenue?
3. How do sales trend over time, and are there seasonal patterns?
4. How does performance differ by employee and region?
5. Are shipping times hurting customer experience?

---

## 2. Approach

| Step | What I did | Tools |
|------|------------|-------|
| Data understanding | Mapped the tables and relationships (ER diagram) | SQL |
| Data cleaning | Checked for nulls, duplicates, and inconsistent values | SQL / Excel |
| Analysis | Wrote queries for revenue, customer segments, and trends | SQL / Python |
| Visualization | Built an interactive dashboard | Tableau |

**Key metric definitions** (show the formulas so readers can check the logic):
- **Revenue** = `UnitPrice × Quantity × (1 − Discount)`
- **Average Order Value** = `Total Revenue ÷ Number of Orders`
- **Days to Ship** = `ShippedDate − OrderDate`

---

## 3. Key Findings

*Lead with the number and say why it matters. Put 3 to 5 findings here, most important first.*

1. **Finding headline.** Supporting number and what it means for the business.
2. **Finding headline.** Supporting number and what it means for the business.
3. **Finding headline.** Supporting number and what it means for the business.

<!-- Add a dashboard screenshot here: ![Dashboard](images/dashboard.png) -->

---

## 4. Recommendations

| Recommendation | Based on finding | Expected impact |
|----------------|------------------|-----------------|
| e.g., Launch a loyalty program for the top 20% of customers | #1 | Protect the share of revenue at risk |
| ... | ... | ... |

---

## 5. Limitations & Next Steps

- Northwind is a sample dataset, so the findings show the method, not real market behavior.
- Next steps: e.g., add cost data for profit analysis, or forecast demand.

---

## Repository Structure

```
northwind-analysis/
├── data/          # Raw and cleaned data (or instructions to get it)
├── sql/           # SQL queries, numbered in the order they run
├── notebooks/     # Python / Jupyter analysis
├── dashboard/     # Tableau workbook or a link to Tableau Public
├── images/        # Charts and screenshots used in this README
└── README.md
```

## About Me

**Tishe**, Computer Information Systems student at Arizona State University (W. P. Carey School of Business), working toward product management and business systems analyst roles.
[LinkedIn](#) · [Tableau Public](#) · [Other projects](https://github.com/Tishe-05)
