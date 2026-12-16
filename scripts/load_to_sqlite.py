"""
Load the Northwind Excel workbook into a SQLite database.

Usage (from the project folder):
    python scripts/load_to_sqlite.py

Reads:   data/northwind_sales_2021_2025.xlsx
Creates: data/northwind.db   (tables: order_lines, products, customers)

Uses only Python's standard library. An .xlsx file is a zip of XML files,
so it can be read without extra packages like openpyxl or pandas.
"""
import re
import sqlite3
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from pathlib import Path

PROJECT = Path(__file__).resolve().parent.parent
XLSX = PROJECT / "data" / "northwind_sales_2021_2025.xlsx"
DB = PROJECT / "data" / "northwind.db"

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

# Excel sheet name -> SQLite table name
SHEETS = {"Data": "order_lines", "Products": "products", "Customers": "customers"}

# Columns stored as whole numbers, decimals, or dates; everything else is text.
INTEGER_COLS = {"Order_ID", "Order_Date_Year", "Product_Order_Quantity"}
REAL_COLS = {"Order_Price_Total", "Order_Freight_Cost", "Product_Order_Unit_Price",
             "Line_Discount_Pct", "Product_Order_Price_Total", "Product_Standard_Unit_Cost"}
DATE_COLS = {"Order_Date", "Order_Shipped_Date", "Discontinued_After"}


def excel_serial_to_date(value):
    """Excel stores dates as days since 1899-12-30 (e.g. 44197 = 2021-01-01)."""
    return (datetime(1899, 12, 30) + timedelta(days=float(value))).strftime("%Y-%m-%d")


def col_index(cell_ref):
    """Turn a column letter like 'C' (from 'C12') into a 0-based index (2)."""
    letters = re.match(r"[A-Z]+", cell_ref).group()
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def read_sheets(path):
    z = zipfile.ZipFile(path)
    shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        shared = ["".join(t.text or "" for t in si.iter(NS + "t")) for si in root.findall(NS + "si")]

    workbook = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    targets = {r.get("Id"): r.get("Target") for r in rels}

    sheets = {}
    for sheet in workbook.find(NS + "sheets"):
        target = targets[sheet.get(REL)].lstrip("/")
        target = target if target.startswith("xl/") else "xl/" + target
        rows = []
        for row in ET.fromstring(z.read(target)).iter(NS + "row"):
            values = {}
            for c in row:
                v = c.find(NS + "v")
                if c.get("t") == "inlineStr":
                    text = "".join(t.text or "" for t in c.iter(NS + "t"))
                elif v is None:
                    continue
                elif c.get("t") == "s":
                    text = shared[int(v.text)]
                else:
                    text = v.text  # numbers, and cached results of formulas
                values[col_index(c.get("r"))] = text
            if values:
                rows.append([values.get(i) for i in range(max(values) + 1)])
        sheets[sheet.get("name")] = rows
    return sheets


def convert(column, value):
    if value is None or value == "":
        return None
    if column in DATE_COLS:
        return excel_serial_to_date(value)
    if column in INTEGER_COLS:
        return int(float(value))
    if column in REAL_COLS:
        return float(value)
    return value


def main():
    sheets = read_sheets(XLSX)
    if DB.exists():
        DB.unlink()  # rebuild from scratch so re-running gives the same result
    con = sqlite3.connect(DB)
    for sheet_name, table in SHEETS.items():
        header, *data = sheets[sheet_name]
        width = len(header)

        def sql_type(col):
            if col in INTEGER_COLS:
                return "INTEGER"
            if col in REAL_COLS:
                return "REAL"
            return "TEXT"  # text and ISO dates (YYYY-MM-DD)

        cols_sql = ", ".join(f'"{h}" {sql_type(h)}' for h in header)
        con.execute(f'CREATE TABLE {table} ({cols_sql})')
        records = [[convert(header[i], (row + [None] * width)[i]) for i in range(width)] for row in data]
        con.executemany(f"INSERT INTO {table} VALUES ({', '.join('?' * width)})", records)
        print(f"{table:12s} <- sheet '{sheet_name}': {len(records):,} rows")
    con.commit()
    con.close()
    print(f"\nDatabase written to {DB}")


if __name__ == "__main__":
    main()
