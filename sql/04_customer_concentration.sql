-- =============================================================================
-- 04  Customer concentration (Pareto / "80-20" analysis)
-- Question: How dependent is revenue on a small group of customers?
-- High concentration = risk: losing one big customer hurts a lot.
-- =============================================================================
WITH by_customer AS (
    SELECT
        e.Customer_Name,
        c.Customer_Country,
        c.Sales_Rep_Name,                       -- assigned rep, from Customers sheet
        COUNT(DISTINCT e.Order_ID)  AS Orders,
        SUM(e.Revenue)              AS Revenue,
        SUM(e.Gross_Profit)         AS Gross_Profit
    FROM order_lines_enriched e
    LEFT JOIN customers c ON c.Customer_Name = e.Customer_Name
    GROUP BY e.Customer_Name, c.Customer_Country, c.Sales_Rep_Name
)
SELECT
    RANK() OVER (ORDER BY Revenue DESC)                      AS Revenue_Rank,
    Customer_Name,
    Customer_Country                                         AS Country,
    Sales_Rep_Name                                           AS Assigned_Rep,
    Orders,
    ROUND(Revenue, 2)                                        AS Revenue,
    ROUND(Gross_Profit, 2)                                   AS Gross_Profit,
    ROUND(Gross_Profit / Revenue, 4)                         AS Gross_Margin_Pct,
    ROUND(Revenue / Orders, 2)                               AS Avg_Order_Value,
    ROUND(Revenue / SUM(Revenue) OVER (), 4)                 AS Revenue_Share_Pct,
    -- Running total of share, biggest customer first. Reading down this column
    -- shows e.g. "the top 10 customers = X% of revenue".
    ROUND(SUM(Revenue) OVER (ORDER BY Revenue DESC ROWS UNBOUNDED PRECEDING)
          / SUM(Revenue) OVER (), 4)                         AS Cumulative_Share_Pct,
    -- NTILE(5) splits the ranked customers into 5 equal-sized groups (quintiles).
    CASE NTILE(5) OVER (ORDER BY Revenue DESC)
        WHEN 1 THEN '1. Top 20%'
        WHEN 2 THEN '2. 20-40%'
        WHEN 3 THEN '3. 40-60%'
        WHEN 4 THEN '4. 60-80%'
        ELSE        '5. Bottom 20%' END                      AS Customer_Segment
FROM by_customer
ORDER BY Revenue DESC;
