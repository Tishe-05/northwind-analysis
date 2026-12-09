# Data

## Source
`northwind_sales_2021_2025.xlsx` is an expanded version of the **Northwind Traders** sample dataset, provided as course material at Arizona State University (W. P. Carey School of Business). Northwind is a fictional specialty-food distributor, so all customers, employees, and figures are made up.

> **The data file is not included in this repository** because it is course material. This page describes its structure so the SQL and analysis can be followed.

- **Coverage:** orders from 2021 to 2025
- **Size:** 21,923 order lines across 8,045 orders (one row per product in an order)

## Sheets
| Sheet | Rows | Description |
|-------|------|-------------|
| `Data` | 21,923 | Main fact table: one row per product in an order |
| `Products` | 77 | Product list with category, supplier country, and discontinued date |
| `Customers` | 89 | Customer list with country and assigned sales rep |

## Data Dictionary (`Data` sheet)
| Column | Description |
|--------|-------------|
| `Order_ID` | Order identifier. One order can span several rows, one per product. |
| `Order_Date_Year` | Year of order (Excel formula: `YEAR(Order_Date)`) |
| `Order_Date_Month` | Month name of order (Excel formula: `TEXT(Order_Date,"mmmm")`) |
| `Order_Date` | Date the order was placed |
| `Order_Shipped_Date` | Date the order shipped |
| `Order_Price_Total` | Total value of the whole order (repeats on each row of that order) |
| `Order_Freight_Cost` | Shipping cost for the whole order (repeats on each row of that order) |
| `Customer_Name` | Customer company name |
| `Customer_Country` | Customer's country |
| `Sales_Rep_Name` | Employee responsible for the order |
| `Product_Name` | Product ordered |
| `Product_Category` | Product category (e.g., Beverages, Seafood) |
| `Supplier_Country` | Country of the product's supplier |
| `Product_Order_Unit_Price` | Price charged per unit on this order |
| `Product_Order_Quantity` | Units ordered |
| `Line_Discount_Pct` | Discount applied to this line |
| `Product_Order_Price_Total` | Line total (expected: Unit Price × Quantity × (1 − Discount); to be verified) |
| `Product_Standard_Unit_Cost` | Standard cost per unit, used for margin analysis |

## Notes for analysis
- **Don't sum `Order_Price_Total` or `Order_Freight_Cost` across rows.** They repeat on every line of an order, so summing them would count each order several times. Use `Product_Order_Price_Total` for revenue, or de-duplicate by `Order_ID` first.
