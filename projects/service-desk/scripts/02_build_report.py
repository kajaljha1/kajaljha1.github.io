"""Writes the Power BI project (PBIP: model and report as text files). Open ServiceDesk.pbip in Power BI Desktop, then Refresh.

    python 02_build_report.py <output_folder>
"""
import json, os, shutil, stat, sys
from pathlib import Path
root = Path(sys.argv[1]); N = "ServiceDesk"; SC = "https://developer.microsoft.com/json-schemas/fabric"; RS = f"{SC}/item/report/definition"
def unlock(fn, path, err): os.chmod(path, stat.S_IWRITE); fn(path)          # synced folders can be read-only
for part in (f"{N}.Report/definition", f"{N}.SemanticModel/definition"):          # only this script's own output is replaced
    if (root / part).exists(): shutil.rmtree(root / part, onexc=unlock)
def w(p, s):
    f = root / p; f.parent.mkdir(parents=True, exist_ok=True)
    f.write_text(s if isinstance(s, str) else json.dumps(s, indent=2, ensure_ascii=False), encoding="utf-8", newline="\n")

# ------------------------------------------------------------------ cleaning, in Power Query
ind = lambda s, k: "\n".join("\t" * k + x for x in s.strip("\n").split("\n"))
READ = 'Table.PromoteHeaders(Csv.Document(File.Contents(Folder & "{}"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]))'
SHARED = {"CleanRequests": f"""
let
    Raw = {READ.format("requests.csv")},
    // the export mixes 2026-06-03 and 03/06/2026
    ToDate = (t) => if t = "" then null else if Text.Contains(t, "-") then Date.FromText(t, [Format = "yyyy-MM-dd"]) else Date.FromText(t, [Format = "dd/MM/yyyy"]),
    Dates = Table.TransformColumns(Raw, {{{{"Received", ToDate, type nullable date}}, {{"Completed", ToDate, type nullable date}}, {{"Documents", Number.FromText, Int64.Type}},
        {{"Service", each Text.Upper(Text.Start(Text.Trim(_), 1)) & Text.Lower(Text.Middle(Text.Trim(_), 1)), type text}},
        {{"Language", each if Text.StartsWith(Text.Lower(Text.Trim(_)), "non") then "Non-English" else "English", type text}}}}),
    Names = Table.ReplaceValue(Dates, "Nda check", "NDA check", Replacer.ReplaceValue, {{"Service"}}),
    // an exact repeat is the same request exported twice
    Once = Table.Distinct(Names, {{"RequestID"}}),
    Status = Table.AddColumn(Once, "Status", each if [Completed] = null then "Open" else if [Completed] < [Received] then "Check dates" else "Done", type text),
    Priced = Table.NestedJoin(Status, {{"Service", "Language"}}, Prices, {{"Service", "Language"}}, "P", JoinKind.LeftOuter),
    Price = Table.ExpandTableColumn(Priced, "P", {{"PricePerDocument"}}),
    Fee = Table.AddColumn(Price, "Fee", each if [PricePerDocument] = null then 0 else [PricePerDocument] * [Documents], type number)
in
    Fee
""", "Prices": f"""
let
    Raw = {READ.format("price_list.csv")}
in
    Table.TransformColumnTypes(Raw, {{{{"PricePerDocument", type number}}}}, "en-US")
"""}
CLEAN = "let\n    Source = CleanRequests\nin\n    Source"
D = 'dateTime'; T = 'string'; I = 'int64'; F = 'double'
TABLES = {  # table: (Power Query, [(column, type, hidden, extra)])
    "Date": ("""
let
    Days = List.Dates(#date(2026, 6, 1), 183, #duration(1, 0, 0, 0)),
    T = Table.FromList(Days, Splitter.SplitByNothing(), type table [Date = date]),
    A = Table.AddColumn(T, "Month", each Date.ToText([Date], "MMM yyyy", "en-US"), type text),
    B = Table.AddColumn(A, "MonthNo", each Date.Month([Date]), Int64.Type),
    C = Table.AddColumn(B, "Weekday", each Date.ToText([Date], "ddd", "en-US"), type text),
    E = Table.AddColumn(C, "WeekdayNo", each Date.DayOfWeek([Date], Day.Monday), Int64.Type)
in
    E
""", [("Date", D, 0, "isKey\n\t\tformatString: dd mmm yyyy"), ("Month", T, 0, "sortByColumn: MonthNo"), ("MonthNo", I, 1, ""), ("Weekday", T, 0, "sortByColumn: WeekdayNo"), ("WeekdayNo", I, 1, "")]),
    "Service": ("let\n    Source = Table.Distinct(Table.SelectColumns(CleanRequests, {\"Service\"}))\nin\n    Source", [("Service", T, 0, "")]),
    "Language": ("let\n    Source = Table.Distinct(Table.SelectColumns(CleanRequests, {\"Language\"}))\nin\n    Source", [("Language", T, 0, "")]),
    "Requests": (CLEAN, [("RequestID", T, 0, ""), ("Received", D, 0, "formatString: dd mmm yyyy"), ("Completed", D, 0, "formatString: dd mmm yyyy"), ("Service", T, 1, ""), ("Language", T, 1, ""), ("Documents", I, 1, ""), ("CompletedBy", T, 0, ""), ("Status", T, 0, ""), ("Fee", F, 1, "")]),
    "Time": (f"let\n    Raw = {READ.format('timesheet.csv')},\n    Typed = Table.TransformColumnTypes(Raw, {{{{\"WorkDate\", type date}}, {{\"Hours\", type number}}}}, \"en-US\"),\n    Blank = Table.ReplaceValue(Typed, \"\", null, Replacer.ReplaceValue, {{\"Service\", \"Language\"}})\nin\n    Blank",
             [("WorkDate", D, 1, ""), ("Person", T, 0, ""), ("Task", T, 0, ""), ("Service", T, 1, ""), ("Language", T, 1, ""), ("Hours", F, 1, "")]),
    "Holidays": (f"let\n    Raw = {READ.format('holidays.csv')}\nin\n    Table.TransformColumnTypes(Raw, {{{{\"Holiday\", type date}}}}, \"en-US\")", [("Holiday", D, 1, ""), ("Name", T, 1, "")]),
    "Data Check": (f"""
let
    Rows = Table.RowCount({READ.format('requests.csv')}),
    Kept = Table.RowCount(CleanRequests),
    Bad = Table.RowCount(Table.SelectRows(CleanRequests, each [Status] = "Check dates")),
    NoPrice = Table.RowCount(Table.SelectRows(CleanRequests, each [PricePerDocument] = null)),
    NoDate = Table.RowCount(Table.SelectRows(CleanRequests, each [Received] = null)),
    Out = #table(type table [CheckNo = Int64.Type, CheckName = text, Found = Int64.Type, Treatment = text, Result = text], {{
        {{1, "Rows in the export", Rows, "Every row is read", "OK"}},
        {{2, "Requests exported twice", Rows - Kept, "Counted once", if Rows = Kept then "OK" else "Handled"}},
        {{3, "Requests with no received date", NoDate, "Would need a person to decide", if NoDate = 0 then "OK" else "Look"}},
        {{4, "Requests finished before they arrived", Bad, "Counted as received, left out of turnaround and fees", if Bad = 0 then "OK" else "Look"}},
        {{5, "Requests for a service with no price", NoPrice, "Counted, with a fee of 0", if NoPrice = 0 then "OK" else "Look"}}}})
in
    Out
""", [("CheckNo", I, 0, ""), ("CheckName", T, 0, ""), ("Found", I, 0, "formatString: #,0"), ("Treatment", T, 0, ""), ("Result", T, 0, "")]),
}
qt = lambda t: f"'{t}'" if " " in t or t in ("Date", "Time", "Language") else t
for t, (m, cols) in TABLES.items():
    s = f"table {qt(t)}\n" + ("\tdataCategory: Time\n" if t == "Date" else "")
    for c, ty, hid, extra in cols:
        s += f"\n\tcolumn {c}\n\t\tdataType: {ty}\n" + ("\t\tisHidden\n" if hid else "") + (f"\t\t{extra}\n" if extra else "") + f"\t\tsummarizeBy: none\n\t\tsourceColumn: {c}\n"
    if t == "Requests": s += "\n\t/// Working days from received to completed. Weekends and holidays do not count\n\tcolumn 'Working Days' = IF(Requests[Status] = \"Done\", MAX(0, NETWORKDAYS(Requests[Received], Requests[Completed], 1, VALUES(Holidays[Holiday])) - 1))\n\t\tdataType: int64\n\t\tsummarizeBy: none\n"
    s += f"\n\tpartition {qt(t)} = m\n\t\tmode: import\n\t\tsource =\n{ind(m, 4)}\n"
    w(f"{N}.SemanticModel/definition/tables/{t}.tmdl", s)

# ------------------------------------------------------------------ measures
PCT, INT, USD = "0.0%", "#,0", r"\$#,0;-\$#,0;\$0"
DONE = 'Requests[Status] = "Done"'; BYDONE = "USERELATIONSHIP(Requests[Completed], 'Date'[Date])"
M = [
    ("Received", "COUNTROWS(Requests)", INT, "Requests that arrived in the period"),
    ("Completed", f"CALCULATE(COUNTROWS(Requests), {DONE}, {BYDONE})", INT, "Requests finished in the period, whenever they arrived"),
    ("Finished", f"CALCULATE(COUNTROWS(Requests), {DONE})", INT, "Requests that arrived in the period and are finished"),
    ("On Time", f"CALCULATE(COUNTROWS(Requests), {DONE}, Requests[Working Days] <= 2)", INT, "Finished within two working days"),
    ("On Time %", "DIVIDE([On Time], [Finished])", PCT, "By the date the request arrived"),
    ("Target", "IF([Received] > 0, 0.95)", PCT, "Agreed service level. Blank where nothing arrived"),
    ("Late", "[Finished] - [On Time]", INT, ""),
    ("Average Days", "AVERAGE(Requests[Working Days])", "0.0", "Average working days to finish"),
    ("Open at End", "VAR e = MAX('Date'[Date]) RETURN CALCULATE(COUNTROWS(Requests), REMOVEFILTERS('Date'), Requests[Received] <= e, Requests[Status] <> \"Check dates\", ISBLANK(Requests[Completed]) || Requests[Completed] > e) + 0", INT, "Work still open on the last day of the period"),
    ("Fees", f"CALCULATE(SUM(Requests[Fee]), {DONE}, {BYDONE})", USD, "Price list fee for requests finished in the period"),
    ("Hours", "SUM('Time'[Hours])", INT, ""),
    ("Production Hours", "CALCULATE([Hours], KEEPFILTERS('Time'[Task] = \"Production\"))", INT, ""),
    ("Production %", "DIVIDE([Production Hours], [Hours])", PCT, "Share of working time spent on requests"),
    ("Hours per Day", "DIVIDE([Hours], COUNTROWS(SUMMARIZE('Time', 'Time'[Person], 'Time'[WorkDate])))", "0.0", "Average for one person"),
    ("Fee per Hour", "DIVIDE([Fees], [Production Hours])", r"\$0.00", "Fees for each hour of production"),
    ("Done by Person", f"CALCULATE(COUNTROWS(Requests), {DONE}, {BYDONE}, TREATAS(VALUES('Time'[Person]), Requests[CompletedBy]))", INT, ""),
    ("On Time Colour", 'IF([On Time %] < 0.95, "#C0392B", "#257DE0")', "", ""),
    ("On Time Note", 'VAR g = ([On Time %] - 0.95) * 100 RETURN IF(g >= 0, "Meets the 95% target", FORMAT(-g, "0.0") & " points below the 95% target")', "", ""),
    ("Late Note", 'VAR L = ADDCOLUMNS(VALUES(\'Language\'[Language]), "@n", [Late]) VAR t = TOPN(1, L, [@n]) RETURN FORMAT(DIVIDE(MAXX(t, [@n]), [Late]), "0%") & " of them: " & MAXX(t, \'Language\'[Language])', "", ""),
    ("Days Note", '"The average hides the late ones"', "", ""),
    ("Open Note", '"On " & FORMAT(MAX(\'Date\'[Date]), "d mmm yyyy")', "", ""),
    ("Fee Note", 'VAR f = CALCULATE([Fee per Hour], \'Language\'[Language] = "Non-English") RETURN IF(ISBLANK(f), "English requests only", "Non-English: " & FORMAT(f, "$0.00", "en-US"))', "", ""),
    ("Period", 'FORMAT(MIN(\'Date\'[Date]), "mmm yyyy") & IF(DATEDIFF(MIN(\'Date\'[Date]), MAX(\'Date\'[Date]), MONTH) > 0, " to " & FORMAT(MAX(\'Date\'[Date]), "mmm yyyy"))', "", ""),
]
s = "table KPI\n"
for n, dax, f, note in M: s += (f"\n\t/// {note}" if note else "") + f"\n\tmeasure '{n}' = {dax}\n" + (f"\t\tformatString: {f}\n" if f else "")
s += '\n\tcolumn Hidden\n\t\tdataType: string\n\t\tisHidden\n\t\tsummarizeBy: none\n\t\tsourceColumn: Hidden\n\n\tpartition KPI = m\n\t\tmode: import\n\t\tsource =\n\t\t\t\tlet\n\t\t\t\t    Source = #table(type table [Hidden = text], {})\n\t\t\t\tin\n\t\t\t\t    Source\n'
w(f"{N}.SemanticModel/definition/tables/KPI.tmdl", s)
rel = lambda n, a, b, off=False: f"relationship {n}\n" + ("\tisActive: false\n" if off else "") + f"\tfromColumn: {a}\n\ttoColumn: {b}\n\n"
w(f"{N}.SemanticModel/definition/relationships.tmdl", rel("req_received", "Requests.Received", "'Date'.Date") + rel("req_completed", "Requests.Completed", "'Date'.Date", True) + rel("req_service", "Requests.Service", "Service.Service") + rel("req_language", "Requests.Language", "'Language'.Language") + rel("time_date", "'Time'.WorkDate", "'Date'.Date") + rel("time_service", "'Time'.Service", "Service.Service") + rel("time_language", "'Time'.Language", "'Language'.Language"))
w(f"{N}.SemanticModel/definition/expressions.tmdl", 'expression Folder = "C:\\Users\\Public\\ServiceDesk\\source_data\\" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n\n' + "".join(f"expression {k} =\n{ind(v, 2)}\n\n" for k, v in SHARED.items()))
w(f"{N}.SemanticModel/definition/database.tmdl", "database\n\tcompatibilityLevel: 1600\n")
w(f"{N}.SemanticModel/definition/model.tmdl", "model Model\n\tculture: en-US\n\tdefaultPowerBIDataSourceVersion: powerBI_V3\n\tsourceQueryCulture: en-US\n\n\tannotation __PBI_TimeIntelligenceEnabled = 0\n\n" + "".join(f"ref table {qt(t)}\n" for t in ["KPI", *TABLES]))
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
def visual(kind, x, y, wd, ht, state=None, title=None, objects=None, sort=None, frame=True, extra=None, alt=None, only=None):
    global seq; seq += 1; v = {"visualType": kind}
    if state: v["query"] = {"queryState": state}
    if sort: v["query"]["sortDefinition"] = {"sort": [{"field": field(sort[0]), "direction": sort[1]}], "isDefaultSort": False}
    if objects: v["objects"] = objects
    box = {"title": [{"properties": {"show": yes, "text": txt(title), "fontSize": num(11), "bold": yes, "fontColor": col(INK)} if title else {"show": no}}], "background": [{"properties": {"show": yes if frame else no, "color": col("#FFFFFF")}}],
           "border": [{"properties": {"show": yes if frame else no, "color": col(LINE), "radius": num(6)}}], "visualHeader": [{"properties": {"show": no}}]}
    if alt or title: box["general"] = [{"properties": {"altText": txt(alt or title)}}]
    v["visualContainerObjects"] = box; v.update(extra or {})
    d = {"$schema": f"{RS}/visualContainer/1.0.0/schema.json", "name": f"v{seq:02}", "position": {"x": x, "y": y, "z": seq * 100, "width": wd, "height": ht, "tabOrder": seq * 100}, "visual": v}
    if only: d["filterConfig"] = {"filters": [{"name": f"f{seq}", "field": field(only[0]), "type": "Categorical", "filter": where(*only)}]}
    w(f"{N}.Report/definition/pages/{cur}/visuals/v{seq:02}/visual.json", d)
def text(x, y, wd, ht, paras):
    visual("textbox", x, y, wd, ht, frame=False, objects={"general": [{"properties": {"paragraphs": [{"textRuns": [{"value": t, "textStyle": {"fontSize": f"{sz}pt", "color": c, **({"fontWeight": "bold", "fontFamily": "Segoe UI Semibold"} if b else {})}} for t, sz, c, b in p]} for p in paras]}}]})
def slicer(x, y, wd, ref, title):
    o = {"data": [{"properties": {"mode": txt("Dropdown")}}], "header": [{"properties": {"show": yes, "text": txt(title), "textSize": num(9), "fontColor": col(GREY)}}], "items": [{"properties": {"textSize": num(10), "fontColor": col(INK)}}]}
    visual("slicer", x, y, wd, 62, {"Values": proj([ref])}, objects=o, frame=False, alt=title, extra={"syncGroup": {"groupName": ref, "fieldChanges": True, "filterChanges": True}})
def small(x, y, wd, ref, alt):
    visual("card", x, y, wd, 26, {"Values": proj([ref])}, frame=False, alt=alt, objects={"labels": [{"properties": {"fontSize": num(10), "color": col(GREY)}}], "categoryLabels": [{"properties": {"show": no}}]})
def head(title):
    text(24, 0, 640, 56, [[(title, 18, INK, True)]]); small(24, 52, 150, "KPI.Period", "Period shown")
    slicer(690, 10, 180, "Date.Month", "Month"); slicer(884, 10, 180, "Service.Service", "Service"); slicer(1078, 10, 178, "Language.Language", "Language")
def kpi(i, label, m, note, k=False):   # k: show thousands ($398.2K)
    x = 24 + i * 249
    visual("card", x, 80, 236, 84, {"Values": proj([m], {m: label})}, frame=True, alt=label, objects={"labels": [{"properties": {"fontSize": num(21), "bold": yes, "color": col(INK), "labelDisplayUnits": lit("1000D" if k else "1D"), **({"labelPrecision": lit("1L")} if k else {})}}], "categoryLabels": [{"properties": {"show": yes, "fontSize": num(10), "color": col(GREY)}}]})
    visual("card", x, 165, 236, 26, {"Values": proj([note])}, frame=False, alt=f"{label}: comparison", objects={"labels": [{"properties": {"fontSize": num(9), "color": col(GREY)}}], "categoryLabels": [{"properties": {"show": no}}]})
AX = lambda zero=True: {"categoryAxis": [{"properties": {"showAxisTitle": no, "labelColor": col(GREY), "fontSize": num(9)}}], "valueAxis": [{"properties": {"showAxisTitle": no, "labelColor": col(GREY), "fontSize": num(9), "gridlineColor": col(LINE), **({"start": num(0)} if zero else {})}}]}
def two(a, b): return {"dataPoint": [{"properties": {"fill": col(BLUE)}, "selector": {"metadata": a}}, {"properties": {"fill": col("#A9B4C2")}, "selector": {"metadata": b}}], "legend": [{"properties": {"show": yes, "position": txt("Top"), "labelColor": col(GREY), "fontSize": num(9)}}]}
def table(x, y, wd, ht, title, refs, names, sort=None, size=9, total=False, only=None):
    visual("tableEx", x, y, wd, ht, {"Values": proj(refs, names)}, title, {"grid": [{"properties": {"textSize": num(size), "rowPadding": num(1), "gridVertical": no, "gridHorizontalColor": col(LINE)}}], "columnHeaders": [{"properties": {"fontColor": col("#FFFFFF"), "backColor": col(INK), "bold": yes, "fontSize": num(size)}}], "values": [{"properties": {"fontColorPrimary": col(INK), "fontColorSecondary": col(INK), "backColorPrimary": col("#FFFFFF"), "backColorSecondary": col(PALE), "fontSize": num(size)}}], "total": [{"properties": {"totals": yes if total else no}}]}, sort, only=only)

LBL = {"labels": [{"properties": {"show": yes, "fontSize": num(9), "color": col(INK)}}]}
NOAX = {"valueAxis": [{"properties": {"show": no, "gridlineShow": no}}], "legend": [{"properties": {"show": no}}]}
BYCOLOUR = {"dataPoint": [{"properties": {"fill": {"solid": {"color": {"expr": field("KPI.On Time Colour")}}}}, "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}]}}]}
def bars(x, y, wd, ht, title, cat, m, sort, kind="clusteredBarChart", colour=True, only=None):
    visual(kind, x, y, wd, ht, {"Category": proj([cat]), "Y": proj([m])}, title, {**AX(), **NOAX, **LBL, **(BYCOLOUR if colour else {"dataPoint": [{"properties": {"fill": col(BLUE)}}]})}, sort, only=only)

def lang_month(x, y, wd, ht, title, m):   # one pair of columns a month
    fills = [{"properties": {"fill": col(c)}, "selector": {"data": [{"scopeId": {"Comparison": {"ComparisonKind": 0, "Left": field("Language.Language"), "Right": {"Literal": {"Value": f"'{l}'"}}}}}]}} for l, c in (("Non-English", BLUE), ("English", "#A9B4C2"))]
    visual("clusteredColumnChart", x, y, wd, ht, {"Category": proj(["Date.Month"]), "Y": proj([m]), "Series": proj(["Language.Language"])}, title, {**AX(), **LBL, "dataPoint": fills, "legend": [{"properties": {"show": yes, "position": txt("Top"), "labelColor": col(GREY), "fontSize": num(9)}}]}, ("Date.Month", "Ascending"))

page("p1_overview", "Overview"); head("Are requests finished on time?")
for i, k in enumerate([("Finished on time", "KPI.On Time %", "KPI.On Time Note"), ("Late requests", "KPI.Late", "KPI.Late Note"), ("Average working days", "KPI.Average Days", "KPI.Days Note"), ("Still open at the end", "KPI.Open at End", "KPI.Open Note"), ("Fees per production hour", "KPI.Fee per Hour", "KPI.Fee Note")]): kpi(i, *k)
o = {**AX(False), **two("KPI.On Time %", "KPI.Target"), "lineStyles": [{"properties": {"strokeWidth": num(2)}}]}; o["valueAxis"][0]["properties"].update(start=num(0.8), end=num(1))
visual("lineChart", 24, 196, 608, 250, {"Category": proj(["Date.Month"]), "Y": proj(["KPI.On Time %", "KPI.Target"], {"KPI.On Time %": "Finished on time", "KPI.Target": "Target"})}, "Finished within two working days, by month received (axis starts at 80%)", o, ("Date.Month", "Ascending"))
visual("clusteredColumnChart", 648, 196, 608, 250, {"Category": proj(["Date.Month"]), "Y": proj(["KPI.Received", "KPI.Completed"])}, "Requests received and completed by month", {**AX(), **two("KPI.Received", "KPI.Completed")}, ("Date.Month", "Ascending"))
table(24, 456, 608, 130, "English and other languages", ["Language.Language", "KPI.Received", "KPI.On Time %", "KPI.Late", "KPI.Average Days", "KPI.Fee per Hour"], {"KPI.On Time %": "On time", "KPI.Average Days": "Average days", "KPI.Fee per Hour": "Fees per hour"}, ("KPI.Received", "Descending"), size=10, total=True)
lang_month(648, 456, 608, 240, "Finished on time by month: English and other languages", "KPI.On Time %")
text(24, 592, 608, 104, [[("How to read this page", 10, INK, True)], [("On time means finished within two working days. Weekends and holidays do not count. Months follow the date the request arrived. Demonstration report: the company and all data are fictional.", 10, GREY, False)]])

page("p2_late", "Late work"); head("Which requests are late?")
bars(24, 84, 500, 300, "Finished on time by service (red = under 95%)", "Service.Service", "KPI.On Time %", ("KPI.On Time %", "Ascending"))
lang_month(540, 84, 716, 300, "Late requests by month and language", "KPI.Late")
table(24, 396, 1232, 300, "Every service and language, most late requests first", ["Service.Service", "Language.Language", "KPI.Received", "KPI.Finished", "KPI.On Time", "KPI.Late", "KPI.On Time %", "KPI.Average Days"], {"KPI.On Time": "On time", "KPI.On Time %": "On time %", "KPI.Average Days": "Average days"}, ("KPI.Late", "Descending"), size=10, total=True)

page("p3_team", "Team time"); head("Where does the team's time go?")
table(24, 84, 716, 300, "Each person", ["Time.Person", "KPI.Hours", "KPI.Hours per Day", "KPI.Production %", "KPI.Done by Person", "KPI.Production Hours"], {"KPI.Hours per Day": "Hours a day", "KPI.Production %": "On requests", "KPI.Done by Person": "Requests done", "KPI.Production Hours": "Hours on requests"}, ("KPI.Hours per Day", "Descending"), size=11, total=True)
bars(756, 84, 500, 300, "Hours by task", "Time.Task", "KPI.Hours", ("KPI.Hours", "Descending"), colour=False)
visual("clusteredBarChart", 24, 396, 716, 300, {"Category": proj(["Service.Service"]), "Y": proj(["KPI.Fee per Hour"]), "Series": proj(["Language.Language"])}, "Fees earned for each production hour", {**AX(), **LBL, "valueAxis": NOAX["valueAxis"], "dataPoint": [{"properties": {"fill": col(c)}, "selector": {"data": [{"scopeId": {"Comparison": {"ComparisonKind": 0, "Left": field("Language.Language"), "Right": {"Literal": {"Value": f"'{l}'"}}}}}]}} for l, c in (("Non-English", BLUE), ("English", "#A9B4C2"))], "legend": [{"properties": {"show": yes, "position": txt("Top"), "labelColor": col(GREY), "fontSize": num(9)}}]}, ("KPI.Fee per Hour", "Descending"), only=("Service.Service", ["'Board minutes'"], True))
text(756, 396, 500, 200, [[("What this page suggests", 11, INK, True)], [("Only Lena and Tomas can work in other languages. They already work about an hour a day more than everyone else, and their queue still grows. These requests take about twice as long, but the price is only about half as much again.", 10, GREY, False)]])

page("p4_checks", "Data checks"); text(24, 0, 700, 56, [[("Can we trust these numbers?", 18, INK, True)]])
table(24, 70, 1232, 220, "What was found in the export, and what was done about it", ["Data Check.CheckNo", "Data Check.CheckName", "Data Check.Found", "Data Check.Treatment", "Data Check.Result"], {"Data Check.CheckNo": "No.", "Data Check.CheckName": "Check"}, ("Data Check.CheckNo", "Ascending"), size=11)
table(24, 304, 1232, 250, "Requests that need a person to correct the dates", ["Requests.RequestID", "Service.Service", "Language.Language", "Requests.Received", "Requests.Completed", "Requests.CompletedBy"], {"Requests.RequestID": "Request", "Requests.CompletedBy": "Completed by"}, ("Requests.RequestID", "Ascending"), size=11, only=("Requests.Status", ["'Check dates'"]))

w(f"{N}.Report/definition/pages/pages.json", {"$schema": f"{RS}/pagesMetadata/1.0.0/schema.json", "pageOrder": pages, "activePageName": pages[0]})
w(f"{N}.Report/definition/version.json", {"$schema": f"{RS}/versionMetadata/1.0.0/schema.json", "version": "2.0.0"})
w(f"{N}.Report/definition/report.json", {"$schema": f"{RS}/report/1.0.0/schema.json", "themeCollection": {}, "layoutOptimization": "None"})
w(f"{N}.Report/definition.pbir", {"$schema": f"{SC}/item/report/definitionProperties/2.0.0/schema.json", "version": "4.0", "datasetReference": {"byPath": {"path": f"../{N}.SemanticModel"}}})
w(f"{N}.pbip", {"$schema": f"{SC}/pbip/pbipProperties/1.0.0/schema.json", "version": "1.0", "artifacts": [{"report": {"path": f"{N}.Report"}}], "settings": {"enableAutoRecovery": True}})
print(f"Written {len(pages)} pages, {seq} visuals, {len(M)} measures to {root}")
