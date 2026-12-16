-- =============================================================================
-- 08  Discount impact
-- Question: Do discounts lead to bigger orders, or do they just give away margin?
-- If discounted lines are NOT bigger (Avg_Units_Per_Line), the discount bought
-- no extra volume and only reduced profit.
-- Limitation: compares averages; it doesn't control for product or customer mix.
-- =============================================================================
SELECT
    Discount_Tier,
    COUNT(*)                                                 AS Order_Lines,
    ROUND(COUNT(*) * 1.0 / SUM(COUNT(*)) OVER (), 4)         AS Share_Of_Lines_Pct,
    ROUND(AVG(Product_Order_Quantity), 1)                    AS Avg_Units_Per_Line,
    ROUND(AVG(Revenue), 2)                                   AS Avg_Line_Revenue,
    ROUND(SUM(Revenue), 2)                                   AS Revenue,
    ROUND(SUM(Discount_Amount), 2)                           AS Discount_Given,
    ROUND(SUM(Gross_Profit), 2)                              AS Gross_Profit,
    ROUND(SUM(Gross_Profit) / SUM(Revenue), 4)               AS Gross_Margin_Pct
FROM order_lines_enriched
GROUP BY Discount_Tier, Line_Discount_Pct
ORDER BY Line_Discount_Pct;
