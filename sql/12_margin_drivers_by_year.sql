-- =============================================================================
-- 12  Why is gross margin falling? (drivers by year)
-- Margin can fall for two reasons:
--   (a) bigger discounts  -> Discount_Rate_Pct would rise
--   (b) costs rising faster than prices -> Cost_To_Price_Pct would rise
-- Margin_Before_Discount_Pct = (Gross sales - Cost) / Gross sales, i.e. the
-- margin we'd earn if no discounts were given. If it falls, (b) is the cause.
-- =============================================================================
SELECT
    Order_Date_Year                                                   AS Year,
    ROUND(SUM(Revenue), 2)                                            AS Revenue,
    ROUND(SUM(Gross_Profit) / SUM(Revenue), 4)                        AS Gross_Margin_Pct,
    ROUND(SUM(Discount_Amount) / SUM(Gross_Sales), 4)                 AS Discount_Rate_Pct,
    ROUND(SUM(Cost) / SUM(Gross_Sales), 4)                            AS Cost_To_Price_Pct,
    ROUND((SUM(Gross_Sales) - SUM(Cost)) / SUM(Gross_Sales), 4)       AS Margin_Before_Discount_Pct
FROM order_lines_enriched
GROUP BY Order_Date_Year
ORDER BY Year;
