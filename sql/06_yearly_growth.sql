-- =============================================================================
-- 06  Year-over-year growth (like-for-like)
-- Question: Is the business growing?
-- IMPORTANT: 2025 data ends in September. Comparing 9 months of 2025 with 12
-- months of 2024 would understate 2025 by ~25% (3 of 12 months missing), so
-- every year is compared on January-September only.
-- =============================================================================
WITH yearly AS (
    SELECT
        Order_Date_Year                                                    AS Year,
        COUNT(DISTINCT CASE WHEN Order_Month_Num <= 9 THEN Order_ID END)      AS Orders_Jan_Sep,
        COUNT(DISTINCT CASE WHEN Order_Month_Num <= 9 THEN Customer_Name END) AS Active_Customers_Jan_Sep,
        SUM(CASE WHEN Order_Month_Num <= 9 THEN Revenue END)                  AS Revenue_Jan_Sep,
        SUM(CASE WHEN Order_Month_Num <= 9 THEN Gross_Profit END)             AS Profit_Jan_Sep,
        -- Full-year revenue only where all 12 months exist (blank for 2025)
        CASE WHEN COUNT(DISTINCT Order_Month_Num) = 12 THEN SUM(Revenue) END  AS Full_Year_Revenue
    FROM order_lines_enriched
    GROUP BY Order_Date_Year
)
SELECT
    Year,
    Orders_Jan_Sep,
    Active_Customers_Jan_Sep,
    ROUND(Revenue_Jan_Sep, 2)                                              AS Revenue_Jan_Sep,
    ROUND(Profit_Jan_Sep, 2)                                               AS Gross_Profit_Jan_Sep,
    ROUND(Profit_Jan_Sep / Revenue_Jan_Sep, 4)                             AS Gross_Margin_Pct,
    -- Growth = this year / last year - 1   (LAG = "value from previous row")
    ROUND(Revenue_Jan_Sep / LAG(Revenue_Jan_Sep) OVER (ORDER BY Year) - 1, 4) AS Revenue_Growth_Pct,
    ROUND(Profit_Jan_Sep  / LAG(Profit_Jan_Sep)  OVER (ORDER BY Year) - 1, 4) AS Profit_Growth_Pct,
    ROUND(Full_Year_Revenue, 2)                                            AS Full_Year_Revenue
FROM yearly
ORDER BY Year;
