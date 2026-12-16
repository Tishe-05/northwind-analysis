-- =============================================================================
-- 14  Discount rate by customer
-- Question: Is discounting spread evenly, or concentrated on a few accounts?
-- Discount rate = discount given / value before discount.
-- =============================================================================
SELECT
    Customer_Name,
    Customer_Country                                    AS Country,
    Sales_Rep_Name                                      AS Sales_Rep,
    ROUND(SUM(Gross_Sales), 2)                          AS Gross_Sales,
    ROUND(SUM(Discount_Amount), 2)                      AS Discount_Given,
    ROUND(SUM(Discount_Amount) / SUM(Gross_Sales), 4)   AS Discount_Rate_Pct,
    ROUND(SUM(Gross_Profit) / SUM(Revenue), 4)          AS Gross_Margin_Pct,
    ROUND(SUM(Discount_Amount) / SUM(SUM(Discount_Amount)) OVER (), 4) AS Share_Of_All_Discounts_Pct
FROM order_lines_enriched
GROUP BY Customer_Name, Customer_Country, Sales_Rep_Name
ORDER BY Discount_Given DESC;
