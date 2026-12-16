-- =============================================================================
-- 11  Days-to-ship distribution
-- Question: How many orders ship in 1 day, 2 days, ... and what share ships
-- within N days? (Cumulative_Pct answers "X% of orders ship within N days".)
-- =============================================================================
WITH orders AS (
    SELECT DISTINCT Order_ID, Days_To_Ship FROM order_lines_enriched
)
SELECT
    Days_To_Ship,
    COUNT(*)                                                         AS Orders,
    ROUND(COUNT(*) * 1.0 / SUM(COUNT(*)) OVER (), 4)                 AS Share_Pct,
    ROUND(SUM(COUNT(*)) OVER (ORDER BY Days_To_Ship) * 1.0
          / SUM(COUNT(*)) OVER (), 4)                                AS Cumulative_Pct
FROM orders
GROUP BY Days_To_Ship
ORDER BY Days_To_Ship;
