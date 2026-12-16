-- =============================================================================
-- 01  KPI summary: the headline numbers for the whole business, 2021-2025
-- =============================================================================
WITH totals AS (
    SELECT
        SUM(Revenue)                    AS revenue,
        SUM(Cost)                       AS cost,
        SUM(Gross_Profit)               AS profit,
        SUM(Gross_Sales)                AS gross_sales,
        SUM(Discount_Amount)            AS discounts,
        SUM(Freight_Allocated)          AS freight,
        COUNT(DISTINCT Order_ID)        AS orders,
        COUNT(DISTINCT Customer_Name)   AS customers,
        SUM(Product_Order_Quantity)     AS units
    FROM order_lines_enriched
),
shipping AS (
    -- Shipping is per order, so de-duplicate to one row per order first.
    SELECT AVG(Days_To_Ship) AS avg_days
    FROM (SELECT DISTINCT Order_ID, Days_To_Ship FROM order_lines_enriched)
)
SELECT 'Total revenue'        AS Metric, ROUND(revenue, 2)               AS Value, 'money' AS Unit, 'Sum of line revenue after discounts'          AS How_Calculated FROM totals
UNION ALL SELECT 'Total cost',          ROUND(cost, 2),                  'money', 'Standard unit cost x units sold'                    FROM totals
UNION ALL SELECT 'Gross profit',        ROUND(profit, 2),                'money', 'Revenue - Cost'                                     FROM totals
UNION ALL SELECT 'Gross margin',        ROUND(profit / revenue, 4),      'pct',   'Gross profit / Revenue'                             FROM totals
UNION ALL SELECT 'Discounts given',     ROUND(discounts, 2),             'money', 'Gross sales - Revenue'                              FROM totals
UNION ALL SELECT 'Discount rate',       ROUND(discounts / gross_sales, 4),'pct',  'Discounts given / Gross sales (before discount)'    FROM totals
UNION ALL SELECT 'Freight cost',        ROUND(freight, 2),               'money', 'Sum of freight, counted once per order'             FROM totals
UNION ALL SELECT 'Freight % of revenue',ROUND(freight / revenue, 4),     'pct',   'Freight cost / Revenue'                             FROM totals
UNION ALL SELECT 'Orders',              orders,                          'count', 'Distinct Order_IDs'                                 FROM totals
UNION ALL SELECT 'Customers',           customers,                       'count', 'Distinct customers who ordered'                     FROM totals
UNION ALL SELECT 'Units sold',          units,                           'count', 'Sum of quantity'                                    FROM totals
UNION ALL SELECT 'Average order value', ROUND(revenue / orders, 2),      'money', 'Revenue / Orders'                                   FROM totals
UNION ALL SELECT 'Average days to ship',ROUND(avg_days, 2),              'days',  'Average of (Shipped date - Order date), per order'  FROM shipping;
