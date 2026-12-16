"""
Run every SQL query in sql/ against data/northwind.db and write the results to Excel.

Usage (from the project folder, after scripts/load_to_sqlite.py):
    python scripts/build_analysis.py

Creates:
  analysis/northwind_analysis.xlsx  - formatted analysis workbook (summary tables only)
  data/northwind_tableau.xlsx       - Tableau data source: full enriched order lines
                                      + every result table (stays local, see .gitignore)
Requires: openpyxl  (pip install openpyxl)
"""
import sqlite3
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart.data_source import NumFmt
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

PROJECT = Path(__file__).resolve().parent.parent
DB = PROJECT / "data" / "northwind.db"
SQL_DIR = PROJECT / "sql"
ANALYSIS_XLSX = PROJECT / "analysis" / "northwind_analysis.xlsx"
TABLEAU_XLSX = PROJECT / "data" / "northwind_tableau.xlsx"

# file prefix -> (sheet name, business question)
QUERIES = {
    "01": ("KPI Summary", "What are the headline numbers for the business, 2021-2025?"),
    "02": ("Profit by Category", "Which categories make the most profit, not just revenue?"),
    "03": ("Product Profitability", "Which products carry the business, and which lag?"),
    "04": ("Customer Concentration", "How dependent is revenue on a small group of customers?"),
    "05": ("Monthly Trend", "How do sales and profit move month to month?"),
    "06": ("Yearly Growth", "Is the business growing? (Jan-Sep of each year, like-for-like)"),
    "07": ("Seasonality", "Are some months consistently stronger? (2021-2024 averages)"),
    "08": ("Discount Impact", "Do discounts lead to bigger orders, or just give away margin?"),
    "09": ("Sales Rep Performance", "How do reps compare on revenue and profit quality?"),
    "10": ("Shipping by Country", "Where is shipping slow or expensive relative to order value?"),
    "11": ("Days to Ship", "How quickly do orders ship?"),
    "12": ("Margin Drivers", "Why is gross margin falling: discounts or costs?"),
    "13": ("Lapsed Customers", "Who ordered in 2024 but not yet in 2025 (Jan-Sep)?"),
    "14": ("Discount by Customer", "Is discounting concentrated on a few accounts?"),
}

# Key findings (numbers come from the sheets named in the last column; re-check
# them if the data changes). Columns: finding, evidence + math, recommendation, source.
KEY_FINDINGS = [
    ("Revenue is growing fast, but margin is shrinking every year.",
     "Jan-Sep revenue: $1.20M (2021) -> $2.33M (2025); 2,327,856 / 1,202,325 - 1 = +93.6%. "
     "Gross margin: 40.4% (2021) -> 36.9% (2025) = -3.5 points.",
     "Track gross margin alongside revenue as a headline KPI.",
     "Yearly Growth, Margin Drivers"),
    ("Rising product costs, not discounts, are driving the margin decline.",
     "Cost as % of price: 57.7% -> 61.0% (+3.3 pts). Discount rate stayed flat at 3.1%-3.3%. "
     "Margin before discounts fell 42.3% -> 39.0% = 3.3 of the 3.5-point drop (~93%).",
     "Run a pricing review: raise list prices where costs have outpaced prices.",
     "Margin Drivers"),
    ("Discounts buy little extra volume but cut profit per line in half.",
     "Units per line: 19.1 at 0% vs 24.2 at 25% (+27%). Margin: 40.8% -> 20.3%. "
     "Profit per line: $3,795,273 / 16,191 = $234 at 0% vs $38,764 / 330 = $117 at 25%.",
     "Require manager approval for discounts above 10%.",
     "Discount Impact"),
    ("One customer is 9.5% of all revenue, and gets 5x the discount rate of everyone else.",
     "Save-a-lot Markets: $1.19M revenue = 3.4x the #2 customer ($353K). "
     "Discount rate 11.2% vs 2.2% for all other customers; margin 31.2% vs 39.6%. "
     "It receives 36.7% of every discount dollar the company gives.",
     "Build a key-account plan: renegotiate Save-a-lot terms (volume tiers instead of flat discounts).",
     "Customer Concentration, Discount by Customer"),
    ("The #1 sales rep by revenue has the lowest margin.",
     "Maria Reyes: #1 revenue ($2.53M) but 34.4% margin vs 39.4%-40.8% for other reps. "
     "Even excluding Save-a-lot she discounts 5.2%, vs 0.7%-2.2% for every other rep.",
     "Add margin and discount rate to rep scorecards, not just revenue.",
     "Sales Rep Performance"),
    ("Q4 brings in 37.6% of annual revenue in 25% of the year.",
     "Seasonality index Oct 1.59, Nov 1.62, Dec 1.31; (1.586 + 1.616 + 1.312) / 12 = 37.6%.",
     "Plan inventory, staffing and promotions around October-November peaks.",
     "Seasonality"),
    ("South American customers wait about 6x longer for shipments than U.S. customers.",
     "Avg days to ship: Argentina 10.7, Brazil 9.7, Venezuela 9.4 vs USA 1.7 (10.66 / 1.73 = 6.2x). "
     "Only 16%-29% ship within 7 days vs 74% of all orders. Brazil is the #3 market ($1.09M).",
     "Investigate carriers or a regional warehouse; set a 7-day shipping target.",
     "Shipping by Country, Days to Ship"),
    ("7 customers who bought in 2024 haven't ordered in 2025 yet.",
     "They spent $239,014 in 2024 = 7.6% of 2024 revenue (239,014 / 3,135,189). "
     "6 of the 7 last ordered in Nov-Dec 2024, then nothing for 9+ months. "
     "2025 data ends in September, so some may still order in Q4.",
     "Launch a win-back outreach before the Q4 peak.",
     "Lapsed Customers"),
    ("Beverages is the profit engine, led by one premium wine.",
     "Beverages: 25.1% of revenue but 30.9% of profit (47.7% margin). Cote de Blaye alone = "
     "14.5% of revenue and 17.5% of gross profit. Meat/Poultry has the lowest margin (23.5%).",
     "Protect Cote de Blaye supply; review Meat/Poultry pricing.",
     "Profit by Category, Product Profitability"),
]

DATE_COLUMNS = {"Order_Date", "Order_Shipped_Date", "Order_Month", "Discontinued_After", "Month"}
MONEY_WORDS = ("Revenue", "Cost", "Profit", "Discount_Given", "Discount_Amount",
               "Order_Value", "Unit_Price", "Gross_Sales", "Freight")

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")


def number_format(column):
    """Pick an Excel display format from the column name."""
    if column.endswith("_Pct") or column == "Line_Discount_Pct":
        return "0.0%"
    if column == "Seasonality_Index":
        return "0.00"
    if column in ("Year", "Order_Date_Year", "Month_Num", "Order_Month_Num", "Order_ID"):
        return "0"  # no thousands comma: 2021, not 2,021
    if column.startswith("Avg_Days") or column.startswith("Avg_Units"):
        return "0.0"
    if column in DATE_COLUMNS:
        return "yyyy-mm-dd"
    if column in ("Product_Order_Unit_Price", "Product_Standard_Unit_Cost", "Avg_Unit_Price",
                  "Freight_Allocated", "Avg_Line_Revenue"):
        return "$#,##0.00"
    if any(w in column for w in MONEY_WORDS):
        return "$#,##0"
    return "#,##0"


def to_excel_value(column, value):
    if column in DATE_COLUMNS and isinstance(value, str) and len(value) == 10:
        return date.fromisoformat(value)  # real Excel date, so Tableau sees a date
    return value


def write_table(ws, columns, rows, start_row, table_name, kpi=False):
    """Write a header + rows starting at start_row and format as an Excel table."""
    for j, col in enumerate(columns, 1):
        cell = ws.cell(row=start_row, column=j, value=col)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    formats = [number_format(c) for c in columns]
    for i, row in enumerate(rows, start_row + 1):
        for j, (col, val) in enumerate(zip(columns, row), 1):
            cell = ws.cell(row=i, column=j, value=to_excel_value(col, val))
            if kpi and col == "Value":  # KPI sheet: format depends on the Unit column
                unit = row[columns.index("Unit")]
                cell.number_format = {"money": "$#,##0", "pct": "0.0%", "days": "0.0"}.get(unit, "#,##0")
            else:
                cell.number_format = formats[j - 1]
    end = f"{get_column_letter(len(columns))}{start_row + max(len(rows), 1)}"
    table = Table(displayName=table_name, ref=f"A{start_row}:{end}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    for j, col in enumerate(columns, 1):  # rough auto-fit
        longest = max([len(col)] + [len(str(r[j - 1])) for r in rows[:200]])
        ws.column_dimensions[get_column_letter(j)].width = min(max(longest + 2, 10), 45)


# ----------------------------------------------------------------------------
# Excel dashboard (first sheet). Charts read live from the analysis sheets.
# Design: one blue for data; orange only to highlight what a finding is about
# (named in each title); no dual axes; recessive gridlines; caveats on-chart.
# ----------------------------------------------------------------------------
BLUE, ORANGE, INK, INK2, RULE = "257DE0", "F47230", "191919", "666666", "E5E5E5"


def _rich(size, color, bold=False):
    from openpyxl.chart.text import RichText
    from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties
    cp = CharacterProperties(sz=size, b=bold, solidFill=color)
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def _title(text, note=None):
    from openpyxl.chart.text import RichText, Text
    from openpyxl.chart.title import Title
    from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties, RegularTextRun
    paras = []
    for t, size, color, bold in [(text, 1200, INK, True)] + ([(note, 900, INK2, False)] if note else []):
        cp = CharacterProperties(sz=size, b=bold, solidFill=color)
        paras.append(Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[RegularTextRun(rPr=cp, t=t)]))
    return Title(tx=Text(rich=RichText(p=paras)), overlay=False)


def _style_chart(chart, title, note, y_fmt=None, gridlines=True, hide_value_axis=False):
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties
    chart.title = _title(title, note)
    chart.legend = None                      # single series: no legend
    chart.x_axis.delete = False              # openpyxl 3.1 hides axes unless told
    chart.y_axis.delete = hide_value_axis
    chart.x_axis.txPr = _rich(900, INK2)
    chart.y_axis.txPr = _rich(900, INK2)
    chart.x_axis.majorTickMark = chart.y_axis.majorTickMark = "none"
    chart.x_axis.spPr = GraphicalProperties(ln=LineProperties(solidFill=RULE))
    chart.y_axis.spPr = GraphicalProperties(ln=LineProperties(noFill=True))
    if y_fmt:
        chart.y_axis.number_format = y_fmt
    if gridlines and not hide_value_axis:
        chart.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=RULE))
    else:
        chart.y_axis.majorGridlines = None
    chart.width, chart.height = 17.5, 7.6


def _labels(series, fmt):
    from openpyxl.chart.label import DataLabelList
    series.dLbls = DataLabelList()
    series.dLbls.showVal = True
    for attr in ("showSerName", "showCatName", "showLegendKey", "showPercent", "showLeaderLines"):
        setattr(series.dLbls, attr, False)
    series.dLbls.numFmt = NumFmt(formatCode=fmt, sourceLinked=False)  # don't inherit the cell format
    series.dLbls.txPr = _rich(900, INK)


def _bar_chart(wb, results, prefix, cat_col, val_col, title, note, label_fmt=None, y_fmt=None,
               horizontal=False, highlight=(), n_rows=None):
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.marker import DataPoint
    sheet, _q, _f, _s, columns, rows = results[prefix]
    ws = wb[sheet]
    last = 5 + (n_rows or len(rows))
    chart = BarChart()
    chart.type = "bar" if horizontal else "col"
    chart.add_data(Reference(ws, min_col=columns.index(val_col) + 1, min_row=5, max_row=last),
                   titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=columns.index(cat_col) + 1, min_row=6, max_row=last))
    chart.gapWidth = 60
    s = chart.series[0]
    s.graphicalProperties.solidFill = BLUE
    s.graphicalProperties.line.noFill = True
    for idx in highlight:
        pt = DataPoint(idx=idx)
        pt.graphicalProperties.solidFill = ORANGE
        pt.graphicalProperties.line.noFill = True
        s.dPt.append(pt)
    if label_fmt:
        _labels(s, label_fmt)
    _style_chart(chart, title, note, y_fmt=y_fmt, hide_value_axis=bool(label_fmt))
    if label_fmt:
        # leave ~18% headroom past the longest bar so its label isn't clipped
        values = [r[columns.index(val_col)] for r in rows[:(n_rows or len(rows))]]
        chart.y_axis.scaling.min = 0
        chart.y_axis.scaling.max = max(values) * 1.18
    if horizontal:
        chart.x_axis.scaling.orientation = "maxMin"   # first row at the top
    return chart


def _line_chart(wb, results, prefix, cat_col, val_col, title, note, y_fmt, label_fmt=None,
                y_min=None, y_max=None, dates=False):
    from openpyxl.chart import LineChart, Reference
    from openpyxl.chart.axis import DateAxis
    sheet, _q, _f, _s, columns, rows = results[prefix]
    ws = wb[sheet]
    chart = LineChart()
    chart.add_data(Reference(ws, min_col=columns.index(val_col) + 1, min_row=5, max_row=5 + len(rows)),
                   titles_from_data=True)
    if dates:
        chart.y_axis.crossAx = 500                 # DateAxis id is 500
        chart.x_axis = DateAxis(crossAx=100)
        chart.x_axis.number_format = "mmm yy"
        chart.x_axis.majorTimeUnit = "months"
        chart.x_axis.majorUnit = 6
    chart.set_categories(Reference(ws, min_col=columns.index(cat_col) + 1, min_row=6, max_row=5 + len(rows)))
    s = chart.series[0]
    s.smooth = False
    s.graphicalProperties.line.solidFill = BLUE
    s.graphicalProperties.line.width = 25400       # 2 pt
    if label_fmt:
        s.marker.symbol = "circle"
        s.marker.size = 8
        s.marker.graphicalProperties.solidFill = BLUE
        s.marker.graphicalProperties.line.solidFill = "FFFFFF"
        _labels(s, label_fmt)
        s.dLbls.position = "t"
    else:
        s.marker.symbol = "none"
    _style_chart(chart, title, note, y_fmt=y_fmt)
    if y_min is not None:
        chart.y_axis.scaling.min = y_min
    if y_max is not None:
        chart.y_axis.scaling.max = y_max
    return chart


def build_dashboard(wb, results):
    from openpyxl.styles import Border, Side
    ws = wb.create_sheet("Dashboard", 0)
    wb.active = 0
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.column_dimensions["A"].width = 2
    for col in range(2, 20):                       # B..S: the 18-column grid
        ws.column_dimensions[get_column_letter(col)].width = 10.5

    ws["B1"] = "Northwind Traders: Sales & Profitability Dashboard"
    ws["B1"].font = Font(bold=True, size=20, color=INK)
    ws["B2"] = ("Jan 2021 - Sep 2025  |  8,045 orders, 89 customers  |  Every chart reads from a "
                "sheet in this workbook, built from the SQL on the 'SQL' sheet.")
    ws["B2"].font = Font(size=10, color=INK2)

    # --- KPI tiles: formulas pointing at the KPI Summary sheet ---
    kpi_rows = {row[0]: i for i, row in enumerate(results["01"][5], start=6)}
    tiles = [("Total revenue", "Total revenue", "$#,##0", "after discounts"),
             ("Gross profit", "Gross profit", "$#,##0", "Revenue - Cost"),
             ("Gross margin", "Gross margin", "0.0%", "Gross profit / Revenue"),
             ("Orders", "Orders", "#,##0", "distinct order IDs"),
             ("Avg order value", "Average order value", "$#,##0", "Revenue / Orders"),
             ("Avg days to ship", "Average days to ship", "0.0", "Shipped - Ordered date")]
    tile_fill = PatternFill("solid", fgColor="F3F6FA")
    for i, (label, metric, fmt, note) in enumerate(tiles):
        c1 = 2 + i * 3
        c3 = c1 + 2
        for r, text, font in [(4, label.upper(), Font(size=9, bold=True, color=INK2)),
                              (5, f"='KPI Summary'!B{kpi_rows[metric]}", Font(size=20, bold=True, color=INK)),
                              (6, note, Font(size=8, italic=True, color=INK2))]:
            ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c3 - 0)
            cell = ws.cell(row=r, column=c1, value=text)
            cell.font, cell.alignment = font, Alignment(horizontal="center", vertical="center")
            if r == 5:
                cell.number_format = fmt
            for c in range(c1, c3 + 1):
                ws.cell(row=r, column=c).fill = tile_fill
    ws.row_dimensions[5].height = 34

    def section(row, text):
        ws.cell(row=row, column=2, value=text).font = Font(bold=True, size=13, color=INK)
        for c in range(2, 20):
            ws.cell(row=row, column=c).border = Border(bottom=Side(style="thin", color="BFBFBF"))

    LEFT, RIGHT = "B", "K"
    section(8, "1. Growth & profitability")
    ws.add_chart(_line_chart(wb, results, "05", "Month", "Revenue",
                             "Monthly revenue", "Jan 2021 - Sep 2025", '$#,##0,"K"', dates=True), f"{LEFT}9")
    ws.add_chart(_bar_chart(wb, results, "06", "Year", "Revenue_Jan_Sep",
                            "Revenue by year, January-September only",
                            "Same 9 months each year, because 2025 data ends in September",
                            label_fmt='$#,##0.00,,"M"'), f"{RIGHT}9")
    ws.add_chart(_line_chart(wb, results, "12", "Year", "Gross_Margin_Pct",
                             "Gross margin by year", "2025 = Jan-Sep. Axis starts at 34%.",
                             "0%", label_fmt="0.0%", y_min=0.34, y_max=0.42), f"{LEFT}25")
    ws.add_chart(_bar_chart(wb, results, "02", "Category", "Gross_Profit",
                            "Gross profit by category", "Jan 2021 - Sep 2025",
                            label_fmt='$#,##0,"K"', horizontal=True), f"{RIGHT}25")

    section(41, "2. Customers & sales team")
    ws.add_chart(_bar_chart(wb, results, "04", "Customer_Name", "Revenue",
                            "Top 10 customers by revenue",
                            "Orange = Save-a-lot Markets, 9.5% of all revenue",
                            label_fmt='$#,##0,"K"', horizontal=True, highlight=[0], n_rows=10), f"{LEFT}42")
    ws.add_chart(_bar_chart(wb, results, "09", "Sales_Rep", "Gross_Margin_Pct",
                            "Gross margin by sales rep",
                            "Ordered by revenue, highest first. Orange = #1 in revenue, lowest margin",
                            label_fmt="0.0%", horizontal=True, highlight=[0]), f"{RIGHT}42")

    section(58, "3. Discounts, seasonality & shipping")
    ws.add_chart(_bar_chart(wb, results, "08", "Discount_Tier", "Gross_Margin_Pct",
                            "Gross margin by discount level", "Share of each line's revenue kept as profit",
                            label_fmt="0.0%"), f"{LEFT}59")
    ws.add_chart(_bar_chart(wb, results, "07", "Month", "Avg_Monthly_Revenue",
                            "Average monthly revenue, 2021-2024",
                            "Orange = October-December (37.6% of annual revenue)",
                            y_fmt='$#,##0,"K"', highlight=[9, 10, 11]), f"{RIGHT}59")
    ship_rows = results["10"][5]
    south_america = [i for i, r in enumerate(ship_rows) if r[0] in ("Argentina", "Brazil", "Venezuela")]
    ship = _bar_chart(wb, results, "10", "Country", "Avg_Days_To_Ship",
                      "Average days to ship by customer country",
                      "Largest markets first. Orange = South America", label_fmt="0.0",
                      horizontal=True, highlight=south_america)
    ship.height = 12.5
    ws.add_chart(ship, f"{LEFT}75")

    # Key findings beside the shipping chart (headlines from the Key Findings sheet)
    ws.merge_cells("K75:S75")
    ws["K75"] = "Key findings (details and recommendations: 'Key Findings' sheet)"
    ws["K75"].font = Font(bold=True, size=12, color=INK)
    for i, (finding, *_rest) in enumerate(KEY_FINDINGS, start=1):
        r = 75 + i
        ws.merge_cells(start_row=r, start_column=11, end_row=r, end_column=19)
        c = ws.cell(row=r, column=11, value=f"{i}.  {finding}")
        c.font = Font(size=10, color=INK)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 28

    # Print / Save-as-PDF: whole dashboard on one landscape-proportioned page
    ws.print_area = "A1:S100"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1


def main():
    con = sqlite3.connect(DB)
    con.executescript((SQL_DIR / "00_create_enriched_view.sql").read_text(encoding="utf-8"))

    results = {}
    for prefix, (sheet, question) in QUERIES.items():
        path = next(SQL_DIR.glob(f"{prefix}_*.sql"))
        sql = path.read_text(encoding="utf-8")
        cur = con.execute(sql)
        columns = [d[0] for d in cur.description]
        results[prefix] = (sheet, question, path.name, sql, columns, cur.fetchall())
        print(f"{path.name:35s} -> {len(results[prefix][5]):>4} rows")

    # ---------- 1. Analysis workbook (for people) ----------
    wb = Workbook()
    about = wb.active
    about.title = "About"
    lines = [
        ("Northwind Traders - Sales & Profitability Analysis", Font(bold=True, size=16)),
        ("Data: 21,923 order lines / 8,045 orders, Jan 2021 - Sep 2025 (fictional company)", None),
        ("Built by running the SQL in the 'SQL' sheet against a SQLite copy of the data.", None),
        ("", None),
        ("Metric definitions", Font(bold=True, size=12)),
        ("Revenue = Unit price x Quantity x (1 - Discount)", None),
        ("Cost = Standard unit cost x Quantity", None),
        ("Gross profit = Revenue - Cost      |      Gross margin = Gross profit / Revenue", None),
        ("Days to ship = Shipped date - Order date", None),
        ("Year-over-year growth compares Jan-Sep of each year, because 2025 data ends in September.", None),
        ("", None),
        ("Sheets", Font(bold=True, size=12)),
    ]
    for i, (text, font) in enumerate(lines, 1):
        c = about.cell(row=i, column=1, value=text)
        if font:
            c.font = font
    about.cell(row=len(lines) + 1, column=1, value="Key Findings").font = Font(bold=True)
    about.cell(row=len(lines) + 1, column=2, value="What the analysis found, and what to do about it")
    r = len(lines) + 2
    for prefix, (sheet, question, *_rest) in results.items():
        about.cell(row=r, column=1, value=sheet).font = Font(bold=True)
        about.cell(row=r, column=2, value=question)
        r += 1
    about.column_dimensions["A"].width = 26
    about.column_dimensions["B"].width = 70

    kf = wb.create_sheet("Key Findings")
    kf["A1"] = "Key Findings & Recommendations"
    kf["A1"].font = Font(bold=True, size=14)
    kf["A2"] = "Ranked by business impact. Every number traces to the sheet in the last column."
    kf["A2"].font = Font(italic=True)
    headers = ["#", "Finding", "Evidence (with math)", "Recommendation", "Source sheet"]
    for j, h in enumerate(headers, 1):
        c = kf.cell(row=4, column=j, value=h)
        c.fill, c.font = HEADER_FILL, HEADER_FONT
    for i, (finding, evidence, rec, source) in enumerate(KEY_FINDINGS, 1):
        for j, val in enumerate([i, finding, evidence, rec, source], 1):
            c = kf.cell(row=4 + i, column=j, value=val)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if j == 2:
                c.font = Font(bold=True)
    for col, width in zip("ABCDE", [4, 40, 70, 45, 24]):
        kf.column_dimensions[col].width = width
    kf.freeze_panes = "A5"

    for prefix, (sheet, question, fname, sql, columns, rows) in results.items():
        ws = wb.create_sheet(sheet)
        ws["A1"] = sheet
        ws["A1"].font = Font(bold=True, size=14)
        ws["A2"] = f"Question: {question}"
        ws["A2"].font = Font(italic=True)
        ws["A3"] = f"Source query: sql/{fname}"
        ws["A3"].font = Font(color="808080", size=9)
        write_table(ws, columns, rows, start_row=5,
                    table_name="t" + sheet.replace(" ", ""), kpi=(prefix == "01"))
        ws.freeze_panes = "A6"

    sql_ws = wb.create_sheet("SQL")
    sql_ws["A1"] = "SQL used for every sheet (run against SQLite)"
    sql_ws["A1"].font = Font(bold=True, size=14)
    r = 3
    for fname_sql in sorted(SQL_DIR.glob("*.sql")):
        sql_ws.cell(row=r, column=1, value=fname_sql.name).font = Font(bold=True, color="1F3864")
        r += 1
        for line in fname_sql.read_text(encoding="utf-8").splitlines():
            c = sql_ws.cell(row=r, column=1, value=line)
            c.font = Font(name="Consolas", size=9)
            r += 1
        r += 1
    sql_ws.column_dimensions["A"].width = 120

    build_dashboard(wb, results)

    ANALYSIS_XLSX.parent.mkdir(exist_ok=True)
    wb.calculation.fullCalcOnLoad = True  # compute the KPI tile formulas when opened
    wb.save(ANALYSIS_XLSX)
    print(f"\nSaved {ANALYSIS_XLSX}")

    # ---------- 2. Tableau source (plain tables, header in row 1) ----------
    tb = Workbook()
    ws = tb.active
    ws.title = "Order Lines"
    cur = con.execute("SELECT * FROM order_lines_enriched ORDER BY Order_Date, Order_ID")
    line_columns = [d[0] for d in cur.description]
    line_rows = cur.fetchall()
    write_table(ws, line_columns, line_rows, start_row=1, table_name="tOrderLines")
    ws.freeze_panes = "A2"
    for prefix, (sheet, _q, _f, _s, columns, rows) in results.items():
        write_table(tb.create_sheet(sheet), columns, rows, start_row=1,
                    table_name="t" + sheet.replace(" ", ""), kpi=(prefix == "01"))
    tb.save(TABLEAU_XLSX)
    print(f"Saved {TABLEAU_XLSX}  (Order Lines sheet: {len(line_rows):,} rows)")
    con.close()


if __name__ == "__main__":
    main()
