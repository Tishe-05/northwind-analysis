-- =============================================================================
-- 07  Seasonality
-- Question: Are some months consistently stronger than others?
-- Uses the four complete years (2021-2024) so every month is counted 4 times.
-- Seasonality index = month's average / overall monthly average.
--   1.10 = 10% above a typical month;  0.90 = 10% below.
-- =============================================================================
WITH monthly AS (
    SELECT
        Order_Date_Year       AS Year,
        Order_Month_Num       AS Month_Num,
        Order_Date_Month      AS Month_Name,
        SUM(Revenue)          AS Revenue
    FROM order_lines_enriched
    WHERE Order_Date_Year BETWEEN 2021 AND 2024
    GROUP BY Order_Date_Year, Order_Month_Num, Order_Date_Month
)
SELECT
    Month_Num,
    Month_Name                                               AS Month,
    ROUND(AVG(Revenue), 2)                                   AS Avg_Monthly_Revenue,
    ROUND(AVG(Revenue) / (SELECT AVG(Revenue) FROM monthly), 3) AS Seasonality_Index
FROM monthly
GROUP BY Month_Num, Month_Name
ORDER BY Month_Num;
