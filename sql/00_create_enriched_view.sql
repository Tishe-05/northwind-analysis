-- =============================================================================
-- 00  Enriched order lines (a reusable view)
-- -----------------------------------------------------------------------------
-- Adds the calculated fields every later query needs, so each formula is
-- defined in ONE place. One row = one product on one order.
-- =============================================================================
DROP VIEW IF EXISTS order_lines_enriched;

CREATE VIEW order_lines_enriched AS
SELECT
    o.*,

    -- Revenue: what the customer actually paid for this line, after discount.
    -- (Verified: equals Unit Price x Quantity x (1 - Discount) on every row.)
    o.Product_Order_Price_Total                                         AS Revenue,

    -- Gross sales: value of the line at the price charged, BEFORE discount.
    ROUND(o.Product_Order_Unit_Price * o.Product_Order_Quantity, 2)     AS Gross_Sales,

    -- Discount amount: money given away on this line (Gross sales - Revenue).
    ROUND(o.Product_Order_Unit_Price * o.Product_Order_Quantity
          - o.Product_Order_Price_Total, 2)                             AS Discount_Amount,

    -- Cost: standard unit cost x units sold.
    ROUND(o.Product_Standard_Unit_Cost * o.Product_Order_Quantity, 2)   AS Cost,

    -- Gross profit: Revenue - Cost (before freight).
    ROUND(o.Product_Order_Price_Total
          - o.Product_Standard_Unit_Cost * o.Product_Order_Quantity, 2) AS Gross_Profit,

    -- Freight is charged once per ORDER but repeats on every line. Splitting it
    -- across lines by each line's share of order revenue makes it safe to SUM.
    -- e.g. $100 freight, line = 30% of order revenue -> $30 allocated.
    ROUND(o.Order_Freight_Cost * o.Product_Order_Price_Total
          / NULLIF(o.Order_Price_Total, 0), 4)                          AS Freight_Allocated,

    -- Days to ship: Shipped date - Order date.
    CAST(julianday(o.Order_Shipped_Date) - julianday(o.Order_Date) AS INTEGER) AS Days_To_Ship,

    -- First day of the order's month (e.g. 2023-04-01), for monthly trends.
    substr(o.Order_Date, 1, 7) || '-01'                                 AS Order_Month,
    CAST(strftime('%m', o.Order_Date) AS INTEGER)                       AS Order_Month_Num,

    -- Readable discount label, e.g. 0.15 -> '15%'.
    CAST(CAST(ROUND(o.Line_Discount_Pct * 100) AS INTEGER) AS TEXT) || '%' AS Discount_Tier,

    p.Discontinued_After
FROM order_lines o
LEFT JOIN products p ON p.Product_Name = o.Product_Name;
