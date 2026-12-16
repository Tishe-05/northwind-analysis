-- =============================================================================
-- 02  Profit by category
-- Question: Which categories make the most PROFIT, not just revenue?
-- A category can be big in revenue but thin in margin; this shows both.
-- =============================================================================
SELECT
    Product_Category                                         AS Category,
    COUNT(DISTINCT Product_Name)                             AS Products,
    SUM(Product_Order_Quantity)                              AS Units_Sold,
    ROUND(SUM(Revenue), 2)                                   AS Revenue,
    ROUND(SUM(Cost), 2)                                      AS Cost,
    ROUND(SUM(Gross_Profit), 2)                              AS Gross_Profit,
    -- Margin = Profit / Revenue
    ROUND(SUM(Gross_Profit) / SUM(Revenue), 4)               AS Gross_Margin_Pct,
    -- Share of company total: this category / all categories
    ROUND(SUM(Revenue) / SUM(SUM(Revenue)) OVER (), 4)       AS Revenue_Share_Pct,
    ROUND(SUM(Gross_Profit) / SUM(SUM(Gross_Profit)) OVER (), 4) AS Profit_Share_Pct
FROM order_lines_enriched
GROUP BY Product_Category
ORDER BY SUM(Gross_Profit) DESC;
