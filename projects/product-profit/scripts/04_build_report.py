"""Writes the Power BI project (PBIP: model and report as text files). Open ProductProfit.pbip in Power BI Desktop, then Refresh.

    python 04_build_report.py <output_folder>
"""
import json, shutil, sys
from pathlib import Path
root = Path(sys.argv[1]); N = "ProductProfit"; SC = "https://developer.microsoft.com/json-schemas/fabric"; RS = f"{SC}/item/report/definition"
for part in (f"{N}.Report/definition", f"{N}.SemanticModel/definition"):          # only this script's own output is replaced
    if (root / part).exists(): shutil.rmtree(root / part)
def w(p, s):
    f = root / p; f.parent.mkdir(parents=True, exist_ok=True)
    f.write_text(s if isinstance(s, str) else json.dumps(s, indent=2, ensure_ascii=False), encoding="utf-8", newline="\n")

# ------------------------------------------------------------------ model
TABLES = {  # table: (view, [(column, type, hidden, extra)])
    "Date": ("Date", [("Date", "dateTime", 0, "isKey\n\t\tformatString: dd mmm yyyy"), ("Year", "int64", 0, ""), ("MonthNo", "int64", 1, ""), ("MonthName", "string", 0, "sortByColumn: MonthNo"), ("MonthStart", "dateTime", 0, "formatString: mmm yyyy")]),
    "Product": ("Product", [("ProductKey", "int64", 1, ""), ("SKU", "string", 0, ""), ("Product", "string", 0, ""), ("Category", "string", 0, "")]),
    "Channel": ("Channel", [("ChannelKey", "int64", 1, ""), ("Channel", "string", 0, "")]),
    "Sales": ("Sales", [("OrderID", "int64", 1, ""), ("Date", "dateTime", 1, ""), ("ProductKey", "int64", 1, ""), ("ChannelKey", "int64", 1, ""), ("Units", "int64", 1, ""), ("SalesBeforeRefunds", "double", 1, ""), ("ProductCost", "double", 1, ""), ("ChannelFee", "double", 1, ""), ("ShippingCost", "double", 1, "")]),
    "Refunds": ("Refunds", [("Date", "dateTime", 1, ""), ("ProductKey", "int64", 1, ""), ("ChannelKey", "int64", 1, ""), ("RefundUnits", "int64", 1, ""), ("RefundAmount", "double", 1, ""), ("CostRecovered", "double", 1, "")]),
    "Ads": ("Ads", [("Date", "dateTime", 1, ""), ("ProductKey", "int64", 1, ""), ("ChannelKey", "int64", 1, ""), ("Campaign", "string", 0, ""), ("AdSpend", "double", 1, "")]),
    "Data Check": ("DataCheck", [("CheckNo", "int64", 0, ""), ("CheckName", "string", 0, ""), ("FigureA", "double", 0, "formatString: #,0.00"), ("FigureB", "double", 0, "formatString: #,0.00"), ("Difference", "double", 0, "formatString: 0.00"), ("Result", "string", 0, "")]),
    "Data Issue": ("DataIssue", [("Source", "string", 0, ""), ("Reference", "string", 0, ""), ("Issue", "string", 0, ""), ("Treatment", "string", 0, ""), ("Amount", "double", 0, "formatString: #,0.00")]),
}
qt = lambda t: f"'{t}'" if " " in t or t == "Date" else t
for t, (view, cols) in TABLES.items():
    s = f"table {qt(t)}\n" + ("\tdataCategory: Time\n" if t == "Date" else "")
    for c, ty, hid, extra in cols:
        s += f"\n\tcolumn {c}\n\t\tdataType: {ty}\n" + ("\t\tisHidden\n" if hid else "") + (f"\t\t{extra}\n" if extra else "") + f"\t\tsummarizeBy: none\n\t\tsourceColumn: {c}\n"
    s += f"\n\tpartition {qt(t)} = m\n\t\tmode: import\n\t\tsource =\n\t\t\t\tlet\n\t\t\t\t    Source = Sql.Database(Server, Database),\n\t\t\t\t    View = Source{{[Schema=\"rpt\", Item=\"{view}\"]}}[Data]\n\t\t\t\tin\n\t\t\t\t    View\n"
    w(f"{N}.SemanticModel/definition/tables/{t}.tmdl", s)

w(f"{N}.SemanticModel/definition/tables/Cost Type.tmdl", """/// Small helper table for the chart "Where each dollar of sales goes"
table 'Cost Type'

	column Part
		dataType: string
		summarizeBy: none
		sortByColumn: Order
		sourceColumn: Part

	column Order
		dataType: int64
		isHidden
		summarizeBy: none
		sourceColumn: Order

	partition 'Cost Type' = m
		mode: import
		source =
				let
				    Source = #table(type table [Part = text, Order = Int64.Type], {{"Product cost", 1}, {"Channel fees", 2}, {"Shipping", 3}, {"Ads", 4}, {"Profit after ads", 5}})
				in
				    Source
""")
USD, PCT, INT = r"\$#,0;-\$#,0;\$0", "0.0%;-0.0%;0.0%", "#,0"
REAL = 'NOT Product[Category] IN { "Not a product", "Unknown code" }'
def change(a, b): return f'VAR ThisYear = {a} VAR LastYear = {b} RETURN IF(ISBLANK(LastYear) || LastYear <= 0, "No earlier year to compare", FORMAT(ThisYear / LastYear - 1, "+0.0%;-0.0%") & " on same months last year")'
M = [
    ("Net Sales", "SUM(Sales[SalesBeforeRefunds]) - SUM(Refunds[RefundAmount])", USD, "Sales after discounts and refunds"),
    ("Product Cost", "SUM(Sales[ProductCost]) - SUM(Refunds[CostRecovered])", USD, "Cost on the day of sale, less goods returned to stock"),
    ("Channel Fees", "SUM(Sales[ChannelFee])", USD, "Marketplace commission and card fees, shared across the order lines by value"),
    ("Shipping", "SUM(Sales[ShippingCost])", USD, "Shipping paid, shared across the order lines by value"),
    ("Ad Spend", "SUM(Ads[AdSpend])", USD, "Ad spend, including brand ads that belong to no product"),
    ("Profit", "[Net Sales] - [Product Cost] - [Channel Fees] - [Shipping] - [Ad Spend]", USD, "Profit after ads, before overheads"),
    ("Profit Margin", "DIVIDE([Profit], [Net Sales])", PCT, ""),
    ("Refund Rate", "DIVIDE(SUM(Refunds[RefundAmount]), SUM(Sales[SalesBeforeRefunds]))", PCT, "Refunds paid as a share of sales before refunds"),
    ("Ads % of Sales", "DIVIDE([Ad Spend], [Net Sales])", PCT, ""),
    ("Units", "SUM(Sales[Units])", INT, ""),
    ("Orders", "DISTINCTCOUNT(Sales[OrderID])", INT, ""),
    ("Net Sales LY", "CALCULATE([Net Sales], SAMEPERIODLASTYEAR('Date'[Date]))", USD, "Same months last year. The date table stops at the last month with data"),
    ("Profit LY", "CALCULATE([Profit], SAMEPERIODLASTYEAR('Date'[Date]))", USD, "Same months last year"),
    ("Profit Margin LY", "DIVIDE([Profit LY], [Net Sales LY])", PCT, ""),
    ("Refund Rate LY", "CALCULATE([Refund Rate], SAMEPERIODLASTYEAR('Date'[Date]))", PCT, ""),
    ("Products Losing Money", f"COUNTROWS(FILTER(CALCULATETABLE(VALUES(Product[Product]), KEEPFILTERS({REAL})), [Profit] < 0)) + 0", INT, "Listed products with a loss in the selected period"),
    ("Status", 'IF(ISBLANK([Net Sales]), BLANK(), IF([Profit] < 0, "Loses money", IF([Profit Margin] < 0.15, "Thin margin", "Healthy")))', "", "Thin margin means under 15%"),
    ("Profit Colour", 'IF([Profit] < 0, "#C0392B", IF([Profit Margin] < 0.15, "#E08A1E", "#257DE0"))', "", ""),
    ("Share of Sales", "SWITCH(SELECTEDVALUE('Cost Type'[Part]), \"Product cost\", DIVIDE([Product Cost], [Net Sales]), \"Channel fees\", DIVIDE([Channel Fees], [Net Sales]), \"Shipping\", DIVIDE([Shipping], [Net Sales]), \"Ads\", [Ads % of Sales], \"Profit after ads\", [Profit Margin])", PCT, ""),
    ("Share of Sales LY", "CALCULATE([Share of Sales], SAMEPERIODLASTYEAR('Date'[Date]))", PCT, ""),
    ("Sales Note", change("[Net Sales]", "[Net Sales LY]"), "", ""),
    ("Profit Note", 'IF([Profit] < 0 && NOT ISBLANK([Profit LY]), "Was " & FORMAT([Profit LY], "$#,0;-$#,0", "en-US") & " in same months last year", ' + change("[Profit]", "[Profit LY]") + ")", "", ""),
    ("Margin Note", 'IF(ISBLANK([Net Sales LY]), "No earlier year to compare", "Was " & FORMAT([Profit Margin LY], "0.0%") & " in same months last year")', "", ""),
    ("Refund Note", 'IF(ISBLANK([Net Sales LY]), "No earlier year to compare", "Was " & FORMAT([Refund Rate LY], "0.0%") & " in same months last year")', "", ""),
    ("Loss Note", f'VAR Worst = TOPN(1, CALCULATETABLE(VALUES(Product[Product]), KEEPFILTERS({REAL})), [Profit], ASC) RETURN IF([Products Losing Money] = 0, "No product is losing money", "Worst: " & CONCATENATEX(Worst, Product[Product], ", "))', "", ""),
    ("Period", 'FORMAT(MIN(\'Date\'[Date]), "mmm yyyy") & " to " & FORMAT(MAX(\'Date\'[Date]), "mmm yyyy")', "", ""),
    ("Checks Result", 'VAR Bad = COUNTROWS(FILTER(\'Data Check\', \'Data Check\'[Result] <> "OK")) + 0 RETURN IF(Bad = 0, "All " & COUNTROWS(\'Data Check\') & " data checks passed", Bad & " data checks need attention")', "", ""),
]
s = "table KPI\n"
for n, dax, f, note in M:
    s += (f"\n\t/// {note}" if note else "") + f"\n\tmeasure {chr(39) + n + chr(39)} = {dax}\n" + (f"\t\tformatString: {f}\n" if f else "")
s += '\n\tcolumn Hidden\n\t\tdataType: string\n\t\tisHidden\n\t\tsummarizeBy: none\n\t\tsourceColumn: Hidden\n\n\tpartition KPI = m\n\t\tmode: import\n\t\tsource =\n\t\t\t\tlet\n\t\t\t\t    Source = #table(type table [Hidden = text], {})\n\t\t\t\tin\n\t\t\t\t    Source\n'
w(f"{N}.SemanticModel/definition/tables/KPI.tmdl", s)
rel = "".join(f"relationship {f.lower()}_{d.lower()}\n\tfromColumn: {f}.{c}\n\ttoColumn: {qt(d)}.{c}\n\n" for f in ("Sales", "Refunds", "Ads") for d, c in (("Date", "Date"), ("Product", "ProductKey"), ("Channel", "ChannelKey")))
w(f"{N}.SemanticModel/definition/relationships.tmdl", rel)
par = 'expression {} = "{}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n\n'
w(f"{N}.SemanticModel/definition/expressions.tmdl", par.format("Server", r"localhost\SQLEXPRESS") + par.format("Database", "ProductProfitDemo"))
w(f"{N}.SemanticModel/definition/database.tmdl", "database\n\tcompatibilityLevel: 1600\n")
w(f"{N}.SemanticModel/definition/model.tmdl", "model Model\n\tculture: en-US\n\tdefaultPowerBIDataSourceVersion: powerBI_V3\n\tsourceQueryCulture: en-US\n\n\tannotation __PBI_TimeIntelligenceEnabled = 0\n\n" + "".join(f"ref table {qt(t)}\n" for t in ["KPI", *TABLES, "Cost Type"]))
w(f"{N}.SemanticModel/definition.pbism", {"$schema": f"{SC}/item/semanticModel/definitionProperties/1.0.0/schema.json", "version": "4.2", "settings": {}})

# ------------------------------------------------------------------ report
INK, GREY, BLUE, PALE, LINE = "#1F2D3D", "#5F6B7A", "#257DE0", "#F4F6F9", "#E1E6ED"
lit = lambda v: {"expr": {"Literal": {"Value": v}}}
txt = lambda v: lit("'" + v.replace("'", "''") + "'"); num = lambda v: lit(f"{v}D"); yes, no = lit("true"), lit("false")
col = lambda h: {"solid": {"color": txt(h)}}
def field(ref):
    t, p = ref.split("."); return {"Measure" if t == "KPI" else "Column": {"Expression": {"SourceRef": {"Entity": t}}, "Property": p}}
def proj(refs, names={}): return {"projections": [{"field": field(r), "queryRef": r, "nativeQueryRef": r.split(".")[1], **({"displayName": names[r]} if r in names else {})} for r in refs]}
def where(ref, values, exclude=False):
    t, p = ref.split("."); c = {"In": {"Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "x"}}, "Property": p}}], "Values": [[{"Literal": {"Value": v}}] for v in values]}}
    return {"Version": 2, "From": [{"Name": "x", "Entity": t, "Type": 0}], "Where": [{"Condition": {"Not": {"Expression": c}} if exclude else c}]}
pages, cur = [], None
def page(pid, name):
    global cur; cur = pid; pages.append(pid)
    w(f"{N}.Report/definition/pages/{pid}/page.json", {"$schema": f"{RS}/page/1.0.0/schema.json", "name": pid, "displayName": name, "displayOption": "FitToPage", "height": 720, "width": 1280, "objects": {"background": [{"properties": {"color": col("#FFFFFF"), "transparency": num(0)}}]}})
seq = 0
def visual(kind, x, y, wd, ht, state=None, title=None, objects=None, sort=None, real=False, frame=True, extra=None, alt=None):
    global seq; seq += 1; v = {"visualType": kind}
    if state: v["query"] = {"queryState": state}
    if sort: v["query"]["sortDefinition"] = {"sort": [{"field": field(sort[0]), "direction": sort[1]}], "isDefaultSort": False}
    if objects: v["objects"] = objects
    box = {"title": [{"properties": {"show": yes, "text": txt(title), "fontSize": num(11), "bold": yes, "fontColor": col(INK)} if title else {"show": no}}], "background": [{"properties": {"show": yes if frame else no, "color": col("#FFFFFF")}}],
           "border": [{"properties": {"show": yes if frame else no, "color": col(LINE), "radius": num(6)}}], "visualHeader": [{"properties": {"show": no}}]}
    if alt or title: box["general"] = [{"properties": {"altText": txt(alt or title)}}]
    v["visualContainerObjects"] = box; v.update(extra or {})
    d = {"$schema": f"{RS}/visualContainer/1.0.0/schema.json", "name": f"v{seq:02}", "position": {"x": x, "y": y, "z": seq * 100, "width": wd, "height": ht, "tabOrder": seq * 100}, "visual": v}
    if real: d["filterConfig"] = {"filters": [{"name": f"f{seq}", "field": field("Product.Category"), "type": "Categorical", "filter": where("Product.Category", ["'Not a product'", "'Unknown code'"], True)}]}
    w(f"{N}.Report/definition/pages/{cur}/visuals/v{seq:02}/visual.json", d)
def text(x, y, wd, ht, paras):
    visual("textbox", x, y, wd, ht, frame=False, objects={"general": [{"properties": {"paragraphs": [{"textRuns": [{"value": t, "textStyle": {"fontSize": f"{sz}pt", "color": c, **({"fontWeight": "bold", "fontFamily": "Segoe UI Semibold"} if b else {})}} for t, sz, c, b in p]} for p in paras]}}]})
def slicer(x, y, wd, ref, title, default=None, single=False):
    o = {"data": [{"properties": {"mode": txt("Dropdown")}}], "header": [{"properties": {"show": yes, "text": txt(title), "textSize": num(9), "fontColor": col(GREY)}}], "items": [{"properties": {"textSize": num(10), "fontColor": col(INK)}}]}
    if single: o["selection"] = [{"properties": {"strictSingleSelect": yes}}]
    if default: o["general"] = [{"properties": {"filter": {"filter": where(ref, [default])}}}]
    visual("slicer", x, y, wd, 62, {"Values": proj([ref])}, objects=o, frame=False, alt=title, real=ref == "Product.Product", extra={"syncGroup": {"groupName": ref, "fieldChanges": True, "filterChanges": True}} if ref != "Product.Product" else None)
def head(title):
    text(24, 0, 660, 56, [[(title, 18, INK, True)]])
    visual("card", 24, 52, 150, 26, {"Values": proj(["KPI.Period"])}, frame=False, alt="Period shown", objects={"labels": [{"properties": {"fontSize": num(10), "color": col(GREY)}}], "categoryLabels": [{"properties": {"show": no}}]})
    slicer(930, 10, 140, "Date.Year", "Year", "2026L", True); slicer(1086, 10, 170, "Channel.Channel", "Channel")
def kpi(i, label, m, note, k=False):   # k: show thousands ($398.2K)
    x = 24 + i * 249
    visual("card", x, 80, 236, 84, {"Values": proj([m], {m: label})}, frame=True, alt=label, objects={"labels": [{"properties": {"fontSize": num(21), "bold": yes, "color": col(INK), "labelDisplayUnits": lit("1000D" if k else "1D"), **({"labelPrecision": lit("1L")} if k else {})}}], "categoryLabels": [{"properties": {"show": yes, "fontSize": num(10), "color": col(GREY)}}]})
    visual("card", x, 165, 236, 26, {"Values": proj([note])}, frame=False, alt=f"{label}: comparison", objects={"labels": [{"properties": {"fontSize": num(9), "color": col(GREY)}}], "categoryLabels": [{"properties": {"show": no}}]})
AX = lambda zero=True: {"categoryAxis": [{"properties": {"showAxisTitle": no, "labelColor": col(GREY), "fontSize": num(9)}}], "valueAxis": [{"properties": {"showAxisTitle": no, "labelColor": col(GREY), "fontSize": num(9), "gridlineColor": col(LINE), **({"start": num(0)} if zero else {})}}]}
def two(a, b): return {"dataPoint": [{"properties": {"fill": col(BLUE)}, "selector": {"metadata": a}}, {"properties": {"fill": col("#A9B4C2")}, "selector": {"metadata": b}}], "legend": [{"properties": {"show": yes, "position": txt("Top"), "labelColor": col(GREY), "fontSize": num(9)}}]}
def lines(x, y, wd, ht, title, a, b):   # a profit line can go below zero, so only sales is forced to start at 0
    visual("lineChart", x, y, wd, ht, {"Category": proj(["Date.MonthName"]), "Y": proj([a, b], {a: "This year", b: "Last year"})}, title, {**AX("Profit" not in a), **two(a, b), "lineStyles": [{"properties": {"strokeWidth": num(2)}}]}, ("Date.MonthName", "Ascending"))
def shares(x, y, wd, ht, title):
    a, b = "KPI.Share of Sales", "KPI.Share of Sales LY"
    o = {**AX(), **two(a, b), "labels": [{"properties": {"show": yes, "fontSize": num(9), "color": col(INK)}}]}; o["valueAxis"] = [{"properties": {"show": no, "gridlineShow": no}}]
    visual("clusteredBarChart", x, y, wd, ht, {"Category": proj(["Cost Type.Part"]), "Y": proj([a, b], {a: "This year", b: "Last year"})}, title, o, ("Cost Type.Part", "Ascending"))
def table(x, y, wd, ht, title, refs, names, sort=None, real=False, size=9, total=False, k=()):
    visual("tableEx", x, y, wd, ht, {"Values": proj(refs, names)}, title, {"grid": [{"properties": {"textSize": num(size), "rowPadding": num(1), "gridVertical": no, "gridHorizontalColor": col(LINE)}}], "columnHeaders": [{"properties": {"fontColor": col("#FFFFFF"), "backColor": col(INK), "bold": yes, "fontSize": num(size)}}], "values": [{"properties": {"fontColorPrimary": col(INK), "fontColorSecondary": col(INK), "backColorPrimary": col("#FFFFFF"), "backColorSecondary": col(PALE), "fontSize": num(size)}}], "total": [{"properties": {"totals": yes if total else no}}], **({"columnFormatting": [{"properties": {"labelDisplayUnits": lit("1000D"), "labelPrecision": lit("1L")}, "selector": {"metadata": m}} for m in k]} if k else {})}, sort, real)

page("p1_overview", "Overview"); head("Product profit overview")
for i, k in enumerate([("Net sales", "KPI.Net Sales", "KPI.Sales Note", True), ("Profit after ads", "KPI.Profit", "KPI.Profit Note", True), ("Profit margin", "KPI.Profit Margin", "KPI.Margin Note"), ("Refund rate", "KPI.Refund Rate", "KPI.Refund Note"), ("Products losing money", "KPI.Products Losing Money", "KPI.Loss Note")]): kpi(i, *k)
lines(24, 196, 608, 244, "Net sales by month", "KPI.Net Sales", "KPI.Net Sales LY"); lines(648, 196, 608, 244, "Profit after ads by month", "KPI.Profit", "KPI.Profit LY")
shares(24, 450, 608, 246, "Where each dollar of net sales goes")
table(648, 450, 608, 126, "Sales channels", ["Channel.Channel", "KPI.Net Sales", "KPI.Profit", "KPI.Profit Margin", "KPI.Refund Rate", "KPI.Ads % of Sales"], {"KPI.Profit": "Profit", "KPI.Profit Margin": "Margin", "KPI.Refund Rate": "Refund rate", "KPI.Ads % of Sales": "Ads % of sales"}, ("KPI.Net Sales", "Descending"), size=10, total=True, k=("KPI.Net Sales", "KPI.Profit"))
text(648, 584, 608, 112, [[("How to read this page", 10, INK, True)], [("Profit is after product cost, channel fees, shipping, refunds and ads. Rent, salaries and tax are not included. \"Last year\" always means the same months. Demonstration report: the shop and all data are fictional.", 10, GREY, False)]])

page("p2_products", "Products"); head("Which products make money?")
visual("clusteredBarChart", 24, 84, 500, 612, {"Category": proj(["Product.Product"]), "Y": proj(["KPI.Profit"])}, "Profit after ads by product (red = loss, orange = margin under 15%)",
       {**AX(), "valueAxis": [{"properties": {"show": no, "gridlineShow": no}}], "legend": [{"properties": {"show": no}}], "labels": [{"properties": {"show": yes, "fontSize": num(9), "color": col(INK), "labelDisplayUnits": lit("1D")}}],
        "dataPoint": [{"properties": {"fill": {"solid": {"color": {"expr": field("KPI.Profit Colour")}}}}, "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}]}}]}, ("KPI.Profit", "Descending"), True)
table(540, 84, 716, 612, "Product scorecard, highest sales first", ["Product.Product", "KPI.Net Sales", "KPI.Profit", "KPI.Profit Margin", "KPI.Profit LY", "KPI.Refund Rate", "KPI.Ads % of Sales", "KPI.Status"],
      {"KPI.Profit Margin": "Margin", "KPI.Profit LY": "Profit last year", "KPI.Refund Rate": "Refund rate", "KPI.Ads % of Sales": "Ads % of sales"}, ("KPI.Net Sales", "Descending"), True)

page("p3_detail", "Product detail"); head("Why did this product's profit change?"); slicer(690, 10, 225, "Product.Product", "Product", "'Aurora Table Lamp'", True)
for i, k in enumerate([("Net sales", "KPI.Net Sales", "KPI.Sales Note"), ("Profit after ads", "KPI.Profit", "KPI.Profit Note"), ("Profit margin", "KPI.Profit Margin", "KPI.Margin Note"), ("Refund rate", "KPI.Refund Rate", "KPI.Refund Note"), ("Units sold", "KPI.Units", "KPI.Status")]): kpi(i, *k)
shares(24, 196, 608, 324, "Where each dollar of this product's sales goes"); lines(648, 196, 608, 324, "Profit after ads by month", "KPI.Profit", "KPI.Profit LY")
table(24, 530, 1232, 166, "This product by channel", ["Channel.Channel", "KPI.Units", "KPI.Net Sales", "KPI.Product Cost", "KPI.Channel Fees", "KPI.Shipping", "KPI.Ad Spend", "KPI.Profit", "KPI.Profit Margin", "KPI.Refund Rate"], {"KPI.Profit Margin": "Margin", "KPI.Refund Rate": "Refund rate"}, ("KPI.Net Sales", "Descending"), size=10, total=True)

page("p4_checks", "Data checks"); text(24, 0, 700, 56, [[("Can we trust these numbers?", 18, INK, True)]])
visual("card", 24, 52, 190, 26, {"Values": proj(["KPI.Checks Result"])}, frame=False, alt="Result of the data checks", objects={"labels": [{"properties": {"fontSize": num(11), "bold": yes, "color": col(INK)}}], "categoryLabels": [{"properties": {"show": no}}]})
table(24, 88, 1232, 250, "Source files compared with this report", ["Data Check.CheckNo", "Data Check.CheckName", "Data Check.FigureA", "Data Check.FigureB", "Data Check.Difference", "Data Check.Result"], {"Data Check.CheckNo": "No.", "Data Check.CheckName": "Check", "Data Check.FigureA": "In the files", "Data Check.FigureB": "In the report"}, ("Data Check.CheckNo", "Ascending"), size=10)
table(24, 350, 1232, 346, "Rows left out or needing a decision", ["Data Issue.Issue", "Data Issue.Source", "Data Issue.Reference", "Data Issue.Treatment", "Data Issue.Amount"], {}, ("Data Issue.Issue", "Ascending"), size=10)

w(f"{N}.Report/definition/pages/pages.json", {"$schema": f"{RS}/pagesMetadata/1.0.0/schema.json", "pageOrder": pages, "activePageName": pages[0]})
w(f"{N}.Report/definition/version.json", {"$schema": f"{RS}/versionMetadata/1.0.0/schema.json", "version": "2.0.0"})
w(f"{N}.Report/definition/report.json", {"$schema": f"{RS}/report/1.0.0/schema.json", "themeCollection": {}, "layoutOptimization": "None"})
w(f"{N}.Report/definition.pbir", {"$schema": f"{SC}/item/report/definitionProperties/2.0.0/schema.json", "version": "4.0", "datasetReference": {"byPath": {"path": f"../{N}.SemanticModel"}}})
w(f"{N}.pbip", {"$schema": f"{SC}/pbip/pbipProperties/1.0.0/schema.json", "version": "1.0", "artifacts": [{"report": {"path": f"{N}.Report"}}], "settings": {"enableAutoRecovery": True}})
print(f"Written {len(pages)} pages, {seq} visuals, {len(M)} measures to {root}")
