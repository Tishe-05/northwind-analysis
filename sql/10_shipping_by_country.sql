-- =============================================================================
-- 10  Shipping speed and freight cost by customer country
-- Question: Where is shipping slow or expensive relative to order value?
-- Shipping and freight are per ORDER, so first reduce to one row per order.
-- =============================================================================
WITH orders AS (
    SELECT DISTINCT
        Order_ID, Customer_Country, Days_To_Ship, Order_Freight_Cost, Order_Price_Total
    FROM order_lines_enriched
)
SELECT
    Customer_Country                                         AS Country,
    COUNT(*)                                                 AS Orders,
    ROUND(SUM(Order_Price_Total), 2)                         AS Revenue,
    ROUND(AVG(Days_To_Ship), 2)                              AS Avg_Days_To_Ship,
    -- Share of orders shipped within a week (1 if yes, 0 if no -> average = share)
    ROUND(AVG(CASE WHEN Days_To_Ship <= 7 THEN 1.0 ELSE 0 END), 4) AS Shipped_Within_7_Days_Pct,
    ROUND(SUM(Order_Freight_Cost), 2)                        AS Freight_Cost,
    ROUND(SUM(Order_Freight_Cost) / SUM(Order_Price_Total), 4) AS Freight_Pct_Of_Revenue
FROM orders
GROUP BY Customer_Country
ORDER BY SUM(Order_Price_Total) DESC;
