-- =============================================================================
-- 05  Monthly trend
-- Question: How do sales and profit move month to month?
-- =============================================================================
SELECT
    Order_Month                                              AS Month,
    Order_Date_Year                                          AS Year,
    Order_Month_Num                                          AS Month_Num,
    COUNT(DISTINCT Order_ID)                                 AS Orders,
    ROUND(SUM(Revenue), 2)                                   AS Revenue,
    ROUND(SUM(Gross_Profit), 2)                              AS Gross_Profit,
    ROUND(SUM(Gross_Profit) / SUM(Revenue), 4)               AS Gross_Margin_Pct,
    ROUND(SUM(Revenue) / COUNT(DISTINCT Order_ID), 2)        AS Avg_Order_Value
FROM order_lines_enriched
GROUP BY Order_Month, Order_Date_Year, Order_Month_Num
ORDER BY Order_Month;
