"""
Generate a Tableau workbook (.twb) with two dashboards, connected to
data/northwind_tableau.xlsx (sheet 'Order Lines').

Usage (from the project folder, after scripts/build_analysis.py):
    python scripts/build_tableau_workbook.py

Creates: dashboard/northwind_dashboard.twb
Open it in Tableau Desktop. If Tableau can't find the data file, point it to
data/northwind_tableau.xlsx when prompted.
"""
from pathlib import Path
from xml.sax.saxutils import quoteattr, escape

PROJECT = Path(__file__).resolve().parent.parent
XLSX = (PROJECT / "data" / "northwind_tableau.xlsx").as_posix()
OUT = PROJECT / "dashboard" / "northwind_dashboard.twb"

DS = "federated.0northwind0dashboard0src01"
CONN = "excel-direct.0northwind0dashboard0xl1"

MONEY = 'c"$"#,##0;("$"#,##0)'
MONEY2 = 'c"$"#,##0.00;("$"#,##0.00)'
NUM = "n#,##0;-#,##0"

# Physical columns of the 'Order Lines' sheet, in sheet order:
# (name, datatype, role, type, default_format)
COLUMNS = [
    ("Order_ID", "integer", "dimension", "ordinal", None),
    ("Order_Date_Year", "integer", "dimension", "ordinal", None),
    ("Order_Date_Month", "string", "dimension", "nominal", None),
    ("Order_Date", "date", "dimension", "ordinal", None),
    ("Order_Shipped_Date", "date", "dimension", "ordinal", None),
    ("Order_Price_Total", "real", "measure", "quantitative", MONEY),
    ("Order_Freight_Cost", "real", "measure", "quantitative", MONEY),
    ("Customer_Name", "string", "dimension", "nominal", None),
    ("Customer_Country", "string", "dimension", "nominal", None),
    ("Sales_Rep_Name", "string", "dimension", "nominal", None),
    ("Product_Name", "string", "dimension", "nominal", None),
    ("Product_Category", "string", "dimension", "nominal", None),
    ("Supplier_Country", "string", "dimension", "nominal", None),
    ("Product_Order_Unit_Price", "real", "measure", "quantitative", MONEY2),
    ("Product_Order_Quantity", "integer", "measure", "quantitative", NUM),
    ("Line_Discount_Pct", "real", "dimension", "ordinal", "p0%"),
    ("Product_Order_Price_Total", "real", "measure", "quantitative", MONEY),
    ("Product_Standard_Unit_Cost", "real", "measure", "quantitative", MONEY2),
    ("Revenue", "real", "measure", "quantitative", MONEY),
    ("Gross_Sales", "real", "measure", "quantitative", MONEY),
    ("Discount_Amount", "real", "measure", "quantitative", MONEY),
    ("Cost", "real", "measure", "quantitative", MONEY),
    ("Gross_Profit", "real", "measure", "quantitative", MONEY),
    ("Freight_Allocated", "real", "measure", "quantitative", MONEY),
    ("Days_To_Ship", "integer", "measure", "quantitative", NUM),
    ("Order_Month", "date", "dimension", "ordinal", None),
    ("Order_Month_Num", "integer", "dimension", "ordinal", None),
    ("Discount_Tier", "string", "dimension", "nominal", None),
    ("Discontinued_After", "date", "dimension", "ordinal", None),
]
COL = {c[0]: c for c in COLUMNS}

# Calculated fields: key -> (internal name, caption, formula, datatype, format, base columns used)
CALCS = {
    "margin": ("Calculation_1000000000000001", "Gross Margin",
               "SUM([Gross_Profit]) / SUM([Revenue])", "real", "p0.0%", ["Gross_Profit", "Revenue"]),
    "orders": ("Calculation_1000000000000002", "Orders",
               "COUNTD([Order_ID])", "integer", NUM, ["Order_ID"]),
    "aov": ("Calculation_1000000000000003", "Avg Order Value",
            "SUM([Revenue]) / COUNTD([Order_ID])", "real", MONEY, ["Revenue", "Order_ID"]),
    "season": ("Calculation_1000000000000004", "Avg Monthly Revenue (2021-2024)",
               "SUM(IF [Order_Date_Year] <= 2024 THEN [Revenue] END) / 4", "real", MONEY,
               ["Order_Date_Year", "Revenue"]),
    # Shipping is per order: give each order's days a total weight of 1 across its lines.
    "ship": ("Calculation_1000000000000005", "Avg Days to Ship",
             "SUM([Days_To_Ship] / {FIXED [Order_ID] : COUNT([Order_ID])}) / COUNTD([Order_ID])",
             "real", "n#,##0.0;-#,##0.0", ["Days_To_Ship", "Order_ID"]),
}


def caption(name):
    return name.replace("_", " ")


def a(v):
    """XML attribute value (with quotes)."""
    return quoteattr(v)


# ----- field instances ("pills") -----
# returns (instance name, column key, derivation, instance type)
def dim(c, kind="nk"):
    return (f"[none:{c}:{kind}]", c, "None", "nominal" if kind == "nk" else "ordinal")
def summ(c):
    return (f"[sum:{c}:qk]", c, "Sum", "quantitative")
def year(c):
    return (f"[yr:{c}:ok]", c, "Year", "ordinal")
def month(c):
    return (f"[mn:{c}:ok]", c, "Month", "ordinal")
def month_trunc(c):
    return (f"[tmn:{c}:qk]", c, "Month-Trunc", "quantitative")
def calc(key):
    name = CALCS[key][0]
    return (f"[usr:{name}:qk]", key, "User", "quantitative")


def ref(inst):
    return f"[{DS}].{inst[0]}"


def column_xml(cname, indent):
    name, dtype, role, typ, fmt = COL[cname]
    attrs = f"caption={a(caption(name))} datatype={a(dtype)}"
    if fmt:
        attrs += f" default-format={a(fmt)}"
    attrs += f" name={a('[' + name + ']')} role={a(role)}"
    if name == "Customer_Country":
        attrs += " semantic-role='[Country].[Name]'"
    attrs += f" type={a(typ)}"
    return f"{indent}<column {attrs} />\n"


def calc_xml(key, indent):
    name, cap, formula, dtype, fmt, _deps = CALCS[key]
    return (f"{indent}<column caption={a(cap)} datatype={a(dtype)} default-format={a(fmt)} "
            f"name={a('[' + name + ']')} role='measure' type='quantitative'>\n"
            f"{indent}  <calculation class='tableau' formula={a(formula)} />\n"
            f"{indent}</column>\n")


def worksheet_xml(ws):
    instances = [i for i in ws.get("rows", []) + ws.get("cols", []) if i]
    for k in ("color", "text"):
        if ws.get(k):
            instances.append(ws[k])
    if ws.get("sort"):
        instances += list(ws["sort"][:2])
    # unique, in order
    seen, uniq = set(), []
    for i in instances:
        if i[0] not in seen:
            seen.add(i[0]); uniq.append(i)
    base_cols, calc_keys = [], []
    for inst in uniq:
        if inst[2] == "User":
            calc_keys.append(inst[1])
            base_cols += CALCS[inst[1]][5]
        else:
            base_cols.append(inst[1])
    base_cols = sorted(set(base_cols))
    calc_keys = sorted(set(calc_keys))

    ind = "          "
    deps = "".join(calc_xml(k, ind + "  ") for k in calc_keys)
    deps += "".join(column_xml(c, ind + "  ") for c in base_cols)
    for inst in uniq:
        col_name = CALCS[inst[1]][0] if inst[2] == "User" else inst[1]
        deps += (f"{ind}  <column-instance column={a('[' + col_name + ']')} derivation={a(inst[2])} "
                 f"name={a(inst[0])} pivot='key' type={a(inst[3])} />\n")

    sort_xml = ""
    if ws.get("sort"):
        d, by, direction = ws["sort"]
        sort_xml = f"{ind}<computed-sort column={a(ref(d))} direction={a(direction)} using={a(ref(by))} />\n"

    enc = ""
    if ws.get("color"):
        enc += f"              <color column={a(ref(ws['color']))} />\n"
    if ws.get("text"):
        enc += f"              <text column={a(ref(ws['text']))} />\n"
    enc_xml = f"            <encodings>\n{enc}            </encodings>\n" if enc else ""

    label_xml = ""
    if ws.get("kpi"):
        label_xml = ("            <customized-label>\n              <formatted-text>\n"
                     f"                <run fontcolor='#1f3864' fontname='Tableau Bold' fontsize='22'>"
                     f"<![CDATA[<{ref(ws['text'])}>]]></run>\n"
                     "              </formatted-text>\n            </customized-label>\n")
    pane_style = ""
    if ws.get("labels"):
        pane_style = ("            <style>\n              <style-rule element='mark'>\n"
                      "                <format attr='mark-labels-show' value='true' />\n"
                      "              </style-rule>\n            </style>\n")

    rows = " / ".join(ref(i) for i in ws.get("rows", []))
    cols = " / ".join(ref(i) for i in ws.get("cols", []))
    rows_xml = f"        <rows>{escape(rows)}</rows>\n" if rows else "        <rows />\n"
    cols_xml = f"        <cols>{escape(cols)}</cols>\n" if cols else "        <cols />\n"

    title = ws.get("title", ws["name"])
    return (
        f"    <worksheet name={a(ws['name'])}>\n"
        f"      <layout-options>\n        <title>\n          <formatted-text>\n"
        f"            <run fontsize='12'>{escape(title)}</run>\n"
        f"          </formatted-text>\n        </title>\n      </layout-options>\n"
        f"      <table>\n        <view>\n"
        f"          <datasources>\n            <datasource caption='Northwind Order Lines' name={a(DS)} />\n"
        f"          </datasources>\n"
        f"          <datasource-dependencies datasource={a(DS)}>\n{deps}          </datasource-dependencies>\n"
        f"{sort_xml}"
        f"          <aggregation value='true' />\n        </view>\n"
        f"        <style />\n"
        f"        <panes>\n          <pane selection-relaxation-option='selection-relaxation-allow'>\n"
        f"            <view>\n              <breakdown value='auto' />\n            </view>\n"
        f"            <mark class={a(ws['mark'])} />\n"
        f"{enc_xml}{label_xml}{pane_style}"
        f"          </pane>\n        </panes>\n"
        f"{rows_xml}{cols_xml}"
        f"      </table>\n    </worksheet>\n"
    )


WORKSHEETS = [
    # KPI tiles
    dict(name="Total Revenue", mark="Text", text=summ("Revenue"), kpi=True),
    dict(name="Gross Profit", mark="Text", text=summ("Gross_Profit"), kpi=True),
    dict(name="Gross Margin", mark="Text", text=calc("margin"), kpi=True),
    dict(name="Orders", mark="Text", text=calc("orders"), kpi=True),
    dict(name="Avg Order Value", mark="Text", text=calc("aov"), kpi=True),
    # Dashboard 1 charts
    dict(name="Monthly Revenue Trend", title="Monthly Revenue, 2021 - Sep 2025",
         mark="Line", cols=[month_trunc("Order_Date")], rows=[summ("Revenue")]),
    dict(name="Gross Margin by Year", title="Gross Margin by Year (falling every year)",
         mark="Line", cols=[year("Order_Date")], rows=[calc("margin")], labels=True),
    dict(name="Profit by Category", title="Gross Profit by Category (color = margin)",
         mark="Bar", rows=[dim("Product_Category")], cols=[summ("Gross_Profit")],
         color=calc("margin"), labels=True,
         sort=(dim("Product_Category"), summ("Gross_Profit"), "DESC")),
    dict(name="Revenue Seasonality", title="Average Monthly Revenue, 2021-2024 (Q4 peak)",
         mark="Bar", cols=[month("Order_Date")], rows=[calc("season")], color=calc("season")),
    # Dashboard 2 charts
    dict(name="Revenue by Customer", title="Revenue by Customer, all 89 (color = margin)",
         mark="Bar", cols=[dim("Customer_Name")], rows=[summ("Revenue")], color=calc("margin"),
         sort=(dim("Customer_Name"), summ("Revenue"), "DESC")),
    dict(name="Revenue by Sales Rep", title="Revenue by Sales Rep (color = margin)",
         mark="Bar", rows=[dim("Sales_Rep_Name")], cols=[summ("Revenue")], color=calc("margin"),
         labels=True, sort=(dim("Sales_Rep_Name"), summ("Revenue"), "DESC")),
    dict(name="Margin by Discount Level", title="Gross Margin by Discount Level",
         mark="Bar", cols=[dim("Line_Discount_Pct", "ok")], rows=[calc("margin")],
         color=calc("margin"), labels=True),
    dict(name="Days to Ship by Country", title="Average Days to Ship by Customer Country",
         mark="Bar", rows=[dim("Customer_Country")], cols=[calc("ship")], color=calc("ship"),
         labels=True, sort=(dim("Customer_Country"), calc("ship"), "DESC")),
]

# Dashboard layouts: (sheet name, x, y, w, h) in Tableau's 0-100000 units
DASHBOARDS = [
    ("Executive Overview",
     "Northwind Traders | Executive Overview (Jan 2021 - Sep 2025)",
     [("Total Revenue", 0, 7000, 20000, 15000), ("Gross Profit", 20000, 7000, 20000, 15000),
      ("Gross Margin", 40000, 7000, 20000, 15000), ("Orders", 60000, 7000, 20000, 15000),
      ("Avg Order Value", 80000, 7000, 20000, 15000),
      ("Monthly Revenue Trend", 0, 22000, 62000, 39000),
      ("Gross Margin by Year", 62000, 22000, 38000, 39000),
      ("Profit by Category", 0, 61000, 50000, 39000),
      ("Revenue Seasonality", 50000, 61000, 50000, 39000)]),
    ("Customers, Discounts & Shipping",
     "Northwind Traders | Customers, Discounts & Shipping",
     [("Revenue by Customer", 0, 7000, 100000, 43000),
      ("Revenue by Sales Rep", 0, 50000, 34000, 50000),
      ("Margin by Discount Level", 34000, 50000, 33000, 50000),
      ("Days to Ship by Country", 67000, 50000, 33000, 50000)]),
]


def dashboard_xml(name, heading, zones):
    zid = 3
    inner = (f"          <zone h='7000' id='{zid}' type-v2='text' w='100000' x='0' y='0'>\n"
             f"            <formatted-text>\n"
             f"              <run fontcolor='#1f3864' fontname='Tableau Bold' fontsize='18'>{escape(heading)}</run>\n"
             f"            </formatted-text>\n          </zone>\n")
    for sheet, x, y, w, h in zones:
        zid += 1
        inner += f"          <zone h='{h}' id='{zid}' name={a(sheet)} w='{w}' x='{x}' y='{y}' />\n"
    return (f"    <dashboard name={a(name)}>\n"
            f"      <style />\n"
            f"      <size maxheight='900' maxwidth='1400' minheight='900' minwidth='1400' />\n"
            f"      <zones>\n        <zone h='100000' id='2' type-v2='layout-basic' w='100000' x='0' y='0'>\n"
            f"{inner}        </zone>\n      </zones>\n    </dashboard>\n")


def datasource_xml():
    rel_cols = "".join(
        f"            <column datatype={a(c[1])} name={a(c[0])} ordinal='{i}' />\n"
        for i, c in enumerate(COLUMNS))
    last_col = "AC"  # 29 columns -> A..AC
    grid = f"A1:{last_col}21924:no:A1:{last_col}21924:0"
    cols = "".join(column_xml(c[0], "      ") for c in COLUMNS)
    calcs = "".join(calc_xml(k, "      ") for k in CALCS)
    return (
        f"    <datasource caption='Northwind Order Lines' inline='true' name={a(DS)} version='18.1'>\n"
        f"      <connection class='federated'>\n        <named-connections>\n"
        f"          <named-connection caption='northwind_tableau' name={a(CONN)}>\n"
        f"            <connection class='excel-direct' cleaning='no' compat='no' dataRefreshTime='' "
        f"filename={a(XLSX)} interpretationMode='0' password='' server='' validate='no' />\n"
        f"          </named-connection>\n        </named-connections>\n"
        f"        <relation connection={a(CONN)} name='Order Lines' table='[Order Lines$]' type='table'>\n"
        f"          <columns gridOrigin={a(grid)} header='yes' outcome='6'>\n{rel_cols}"
        f"          </columns>\n        </relation>\n      </connection>\n"
        f"      <aliases enabled='yes' />\n{calcs}{cols}"
        f"      <layout dim-ordering='alphabetic' dim-percentage='0.5' measure-ordering='alphabetic' "
        f"measure-percentage='0.4' show-structure='true' />\n"
        f"    </datasource>\n")


def windows_xml():
    out = ""
    for ws in WORKSHEETS:
        out += (f"    <window class='worksheet' name={a(ws['name'])}>\n      <cards>\n"
                "        <edge name='left'>\n          <strip size='160'>\n"
                "            <card type='pages' />\n            <card type='filters' />\n"
                "            <card type='marks' />\n          </strip>\n        </edge>\n"
                "        <edge name='top'>\n          <strip size='2147483647'>\n"
                "            <card type='columns' />\n          </strip>\n"
                "          <strip size='2147483647'>\n            <card type='rows' />\n"
                "          </strip>\n          <strip size='31'>\n            <card type='title' />\n"
                "          </strip>\n        </edge>\n      </cards>\n    </window>\n")
    for i, (name, _h, zones) in enumerate(DASHBOARDS):
        vps = "".join(f"        <viewpoint name={a(z[0])}>\n          <zoom type='entire-view' />\n"
                      f"        </viewpoint>\n" for z in zones)
        maximized = " maximized='true'" if i == 0 else ""
        out += (f"    <window class='dashboard'{maximized} name={a(name)}>\n"
                f"      <viewpoints>\n{vps}      </viewpoints>\n      <active id='-1' />\n    </window>\n")
    return out


def main():
    xml = ("<?xml version='1.0' encoding='utf-8' ?>\n\n"
           "<workbook source-build='2020.1.0 (20201.20.0220.0717)' source-platform='win' "
           "version='18.1' xmlns:user='http://www.tableausoftware.com/xml/user'>\n"
           "  <datasources>\n" + datasource_xml() + "  </datasources>\n"
           "  <worksheets>\n" + "".join(worksheet_xml(w) for w in WORKSHEETS) + "  </worksheets>\n"
           "  <dashboards>\n" + "".join(dashboard_xml(*d) for d in DASHBOARDS) + "  </dashboards>\n"
           "  <windows>\n" + windows_xml() + "  </windows>\n"
           "</workbook>\n")
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_text(xml, encoding="utf-8")
    print(f"Saved {OUT} ({len(WORKSHEETS)} worksheets, {len(DASHBOARDS)} dashboards)")


if __name__ == "__main__":
    main()
