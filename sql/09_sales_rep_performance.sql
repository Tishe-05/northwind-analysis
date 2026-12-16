-- =============================================================================
-- 09  Sales rep performance
-- Question: How do reps compare on revenue AND on profit quality (margin, discounting)?
-- =============================================================================
SELECT
    RANK() OVER (ORDER BY SUM(Revenue) DESC)                 AS Revenue_Rank,
    Sales_Rep_Name                                           AS Sales_Rep,
    GROUP_CONCAT(DISTINCT Customer_Country)                  AS Countries_Covered,
    COUNT(DISTINCT Customer_Name)                            AS Customers,
    COUNT(DISTINCT Order_ID)                                 AS Orders,
    ROUND(SUM(Revenue), 2)                                   AS Revenue,
    ROUND(SUM(Revenue) / SUM(SUM(Revenue)) OVER (), 4)       AS Revenue_Share_Pct,
    ROUND(SUM(Gross_Profit), 2)                              AS Gross_Profit,
    ROUND(SUM(Gross_Profit) / SUM(Revenue), 4)               AS Gross_Margin_Pct,
    ROUND(SUM(Revenue) / COUNT(DISTINCT Order_ID), 2)        AS Avg_Order_Value,
    -- Discount rate = discount given / value before discount
    ROUND(SUM(Discount_Amount) / SUM(Gross_Sales), 4)        AS Discount_Rate_Pct
FROM order_lines_enriched
GROUP BY Sales_Rep_Name
ORDER BY SUM(Revenue) DESC;
