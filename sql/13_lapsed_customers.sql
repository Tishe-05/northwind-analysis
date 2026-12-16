-- =============================================================================
-- 13  Lapsed customers: ordered in 2024, no orders yet in 2025
-- Caveat: 2025 data ends in September, and Oct-Dec is the busiest season,
-- so some of these may still order. Treat as an "at-risk" list, not lost.
-- =============================================================================
WITH y2024 AS (
    SELECT Customer_Name, Customer_Country, Sales_Rep_Name,
           COUNT(DISTINCT Order_ID) AS Orders_2024,
           SUM(Revenue)             AS Revenue_2024,
           MAX(Order_Date)          AS Last_Order_Date
    FROM order_lines_enriched
    WHERE Order_Date_Year = 2024
    GROUP BY Customer_Name, Customer_Country, Sales_Rep_Name
)
SELECT
    Customer_Name,
    Customer_Country                                AS Country,
    Sales_Rep_Name                                  AS Sales_Rep,
    Orders_2024,
    ROUND(Revenue_2024, 2)                          AS Revenue_2024,
    Last_Order_Date
FROM y2024
WHERE Customer_Name NOT IN (
    SELECT Customer_Name FROM order_lines_enriched WHERE Order_Date_Year = 2025
)
ORDER BY Revenue_2024 DESC;
