-- =============================================================================
-- 03  Product profitability: all 77 products ranked by gross profit
-- Question: Which individual products carry the business, and which lag?
-- =============================================================================
SELECT
    RANK() OVER (ORDER BY SUM(Gross_Profit) DESC)            AS Profit_Rank,
    Product_Name,
    Product_Category                                         AS Category,
    Supplier_Country,
    SUM(Product_Order_Quantity)                              AS Units_Sold,
    -- Average price = value before discount / units (weights by volume)
    ROUND(SUM(Gross_Sales) / SUM(Product_Order_Quantity), 2) AS Avg_Unit_Price,
    ROUND(SUM(Revenue), 2)                                   AS Revenue,
    ROUND(SUM(Gross_Profit), 2)                              AS Gross_Profit,
    ROUND(SUM(Gross_Profit) / SUM(Revenue), 4)               AS Gross_Margin_Pct,
    CASE WHEN MAX(Discontinued_After) IS NOT NULL
         THEN 'Discontinued after ' || MAX(Discontinued_After)
         ELSE 'Active' END                                   AS Status
FROM order_lines_enriched
GROUP BY Product_Name, Product_Category, Supplier_Country
ORDER BY Profit_Rank;
