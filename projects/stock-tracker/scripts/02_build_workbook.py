"""Builds Stock_Tracker.xlsx from source_data. Only plain formulas that also exist in Google Sheets; no macros.

    python 02_build_workbook.py <project_folder>
Open the result once in Excel and save it (03_recalculate.ps1 does this), so the values are stored in the file.
"""
import csv, sys
from datetime import date
from pathlib import Path
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as gl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

root = Path(sys.argv[1]); rows = lambda n: list(csv.DictReader(open(root / "source_data" / n, encoding="utf-8")))
items, recipes, entries, plan = rows("items.csv"), rows("recipes.csv"), rows("entries.csv"), rows("plan.csv")
E1, E2, I1, I2, R1, R2, P1, P2 = 6, 1505, 6, 65, 6, 125, 7, 20          # first and last row of entries, items, recipes, plan
INK, GREY, LINE, PALE, INPUT, BLUE = "1F2D3D", "5F6B7A", "D9DFE7", "F4F6F9", "FFF9E5", "257DE0"
RED, AMB, GRN = ("FBE3E0", "9C2B1F"), ("FDEFD8", "8A5300"), ("E1F3E6", "1E6B38")
F = lambda **k: Font(name="Arial", size=k.pop("size", 10), color=k.pop("color", INK), **k)
fill = lambda h: PatternFill("solid", fgColor=h); edge = Border(bottom=Side(style="thin", color=LINE)); box = Border(*[Side(style="thin", color=LINE)] * 4)
QTY, USD, DAY = None, '"$"#,##0.00', "ddd dd mmm"
QTY = "[>=100]#,##0;[=0]0;#,##0.0"      # 1,740 but 38.2
wb = Workbook(); wb.remove(wb.active); S = {}
def sheet(name, title, note, widths, tab=INK):
    w = wb.create_sheet(name); S[name] = w; w.sheet_view.showGridLines = False; w.sheet_properties.tabColor = tab
    for k, x in enumerate(widths): w.column_dimensions[chr(65 + k)].width = x
    w["A1"], w["A2"] = title, note; w["A1"].font = F(size=16, bold=True); w["A2"].font = F(color=GREY); w.row_dimensions[1].height = 26
    w.page_setup.orientation = "landscape"; w.page_setup.paperSize = 9; w.page_setup.fitToWidth = 1; w.page_setup.fitToHeight = 0; w.sheet_properties.pageSetUpPr.fitToPage = True
    return w
def head(w, r, names, c=1, auto=()):
    for k, n in enumerate(names):
        x = w.cell(r, c + k, n); x.font = F(bold=True, color="FFFFFF"); x.fill = fill(GREY if k in auto else INK); x.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")
    w.row_dimensions[r].height = 32
def put(w, r, c, v, fmt=None, inp=False, **f):
    x = w.cell(r, c, v); x.font = F(**f); x.border = edge
    if fmt: x.number_format = fmt
    if inp: x.fill = fill(INPUT)
    return x
def paint(w, ref, rules):
    for formula, (bg, fg) in rules: w.conditional_formatting.add(ref, FormulaRule(formula=[formula], fill=fill(bg), font=Font(color=fg, bold=True)))
def choose(w, ref, src, msg):
    v = DataValidation(type="list", formula1=src, allow_blank=True, showErrorMessage=True, errorStyle="warning", error=msg, errorTitle="Please check"); w.add_data_validation(v); v.add(ref)
num = lambda s: float(s) if "." in s else int(s)
def dt(s): return date.fromisoformat(s) if s else None

home = sheet("Home", "Thistle & Pan Pantry: stock and operations", None, [26, 15, 15, 15, 15, 3, 24, 20, 24, 8], BLUE)
ent = sheet("Entries", "Entries: type every event here, once", "Fill in the yellow columns on the next empty row. The grey columns work themselves out. Orders, deliveries, batches, sales and waste all go here.", [18, 12, 25, 11, 15, 10, 9, 40, 9], BLUE)
pln = sheet("Plan", "Plan for the week", "Type the batches you want to make. When a batch is made, enter it on Entries with the same batch number and its line here is marked done.", [18, 25, 12, 13, 13, 14, 16, 38], BLUE)
stk = sheet("Stock", "Stock now", "Worked out from Entries. Do not type here.", [24, 13, 9, 11, 11, 13, 12, 13, 13, 13, 12, 14, 13, 13], GREY)
odr = sheet("Order", "Supplier order", None, [26, 12, 9, 13, 14, 3, 24, 11, 14], GREY)
job = sheet("Batch_Sheet", "Batch sheet", None, [26, 14, 9, 14, 14, 14], GREY)
itm = sheet("Items", "Items: everything you buy or make", "Add a new item on the next empty row. A product also needs its recipe on the Recipes sheet.", [24, 12, 9, 22, 9, 11, 11, 12, 11, 34], BLUE)
rec = sheet("Recipes", "Recipes: what goes into ONE jar or bottle", "One row for each ingredient. Include the jar, lid and label.", [25, 22, 12, 8, 12, 12, 13, 12, 12, 11, 30], BLUE)
chk = sheet("Checks", "Checks: can we trust the numbers?", "Every line should say OK.", [5, 58, 14, 14, 14, 12], GREY)
sett = sheet("Start", "Start here", None, [30, 27, 84], INK)
wrk = sheet("Plan_Work", "Working sheet for the plan: do not type here", "Takes the materials for each batch in plan order, and marks the batch where something runs out.", [25, 22, 10], GREY)
wb.move_sheet("Start", -9)

TODAY = "Start!$B$5"
IT = lambda c: f"Items!${c}${I1}:${c}${I2}"; EN = lambda c: f"Entries!${c}${E1}:${c}${E2}"; RE = lambda c: f"Recipes!${c}${R1}:${c}${R2}"; ST = lambda c: f"Stock!${c}${I1}:${c}${I2}"; PL = lambda c: f"Plan!${c}${P1}:${c}${P2}"
# every total uses this: rows with a mistake ("Fix: ...") never touch the stock
def tot(typ, item, extra=""): return f'SUMIFS({EN("D")},{EN("B")},"{typ}",{EN("C")},{item},{EN("H")},"<>Fix*"{extra})'
LAST28 = f',{EN("A")},">"&{TODAY}-28,{EN("A")},"<="&{TODAY}'

# ---- Start
w = sett; w["A2"] = "Demonstration workbook. The business and all of its data are fictional."; w["A2"].font = F(color=GREY)
for r, (a, b, c) in enumerate([("Report date", None, "The day every sheet works to. It uses the date below, or today if that is empty."), ("Fixed date (optional)", date(2026, 12, 16), "Set for this demonstration. Clear it for daily use."), ], 5):
    put(w, r, 1, a, bold=True); put(w, r, 2, b, "dd mmm yyyy", inp=r == 6); put(w, r, 3, c, color=GREY)
w["B5"] = '=IF(B6="",TODAY(),B6)'
head(w, 8, ["Each day", "Where", "What to do"])
for r, t in enumerate([("Something happened", "Entries", "Add one row: date, type, item, quantity. Stock, plan and orders update by themselves."), ("Look at the first page", "Home", "See what to order, what is short and which entries need fixing."), ("Order from a supplier", "Order", "Choose the supplier and print. Then type the order on Entries as type Order."), ("Make a batch", "Batch_Sheet", "Choose the plan line and print. After the batch, enter the quantity made on Entries."), ("Plan next week", "Plan", "Change the date and the batches. The page warns you if anything will run short."), ("New product or ingredient", "Items, Recipes", "Add it to Items. For a product, add its recipe too.")], 9):
    for c, v in enumerate(t, 1): put(w, r, c, v, bold=c == 1).alignment = Alignment(wrap_text=True, vertical="top")
head(w, 17, ["Entry type", "Changes stock", "Use it for"]); TYPES = ["Opening", "Order", "Receive", "Make", "Send out", "Waste", "Correct"]
for r, t in enumerate([("Opening", "Up", "The first count of each item"), ("Order", "No", "An order placed with a supplier. A minus quantity cancels part of it"), ("Receive", "Up", "A delivery that arrived"), ("Make", "Product up, ingredients down", "A finished batch. Use the batch number from the plan"), ("Send out", "Down", "Sold or delivered to a customer"), ("Waste", "Down", "Spoiled, broken or used for tasting"), ("Correct", "Up or down", "A stock count that did not agree. Use minus to reduce")], 18):
    for c, v in enumerate(t, 1): put(w, r, c, v, bold=c == 1)
head(w, 27, ["Suppliers", "", ""]); SUP = "Start!$A$28:$A$42"
sup = list(dict.fromkeys(i["Supplier"] for i in items if i["Supplier"]))
for k in range(15): put(w, 28 + k, 1, sup[k] if k < len(sup) else None, inp=True)
put(w, 28, 3, "Type a new supplier in the next yellow cell, then choose it on Items.", color=GREY)

# ---- Items
head(itm, 5, ["Item", "Kind", "Unit", "Supplier", "Lead days", "Reorder level", "Fill up to", "Pack or batch size", "Unit cost", "Check"], auto=(9,))
for r in range(I1, I2 + 1):
    v = items[r - I1] if r - I1 < len(items) else None
    vals = [v["Item"], v["Kind"], v["Unit"], v["Supplier"] or None, num(v["Lead days"]) if v["Supplier"] else None, num(v["Reorder level"]), num(v["Fill up to"]), num(v["Pack or batch size"]), num(v["Unit cost"])] if v else [None] * 9
    for c, x in enumerate(vals, 1): put(itm, r, c, x, USD if c == 9 else None, inp=True)
    put(itm, r, 10, f'=IF(COUNTA(A{r}:I{r})=0,"",IF(A{r}="","Fix: name missing",IF(COUNTIF({IT("A")[6:]},A{r})>1,"Fix: name used twice",IF(COUNTIF($M$6:$M$8,B{r})=0,"Fix: choose a kind",IF(COUNT(F{r}:I{r})<4,"Fix: level, size or cost missing",IF(H{r}<=0,"Fix: pack size must be above 0",IF(AND(B{r}="Product",COUNTIF({RE("A")},A{r})=0),"Fix: product has no recipe",IF(AND(B{r}<>"Product",D{r}=""),"Fix: supplier missing","OK"))))))))')
for k, t in enumerate(["Ingredient", "Packaging", "Product"]): itm.cell(6 + k, 13, t).font = F(color=GREY)
itm["M5"] = "Kinds"; itm["M5"].font = F(color=GREY)
choose(itm, f"B{I1}:B{I2}", "$M$6:$M$8", "Choose Ingredient, Packaging or Product."); choose(itm, f"D{I1}:D{I2}", SUP, "This supplier is not in the list on Start.")
paint(itm, f"J{I1}:J{I2}", [(f'LEFT($J{I1},3)="Fix"', RED)])

# ---- Entries
head(ent, 5, ["Date", "Type", "Item", "Quantity", "Reference", "By", "Unit", "Check", "Fix no."], auto=(6, 7, 8))
for r in range(E1, E2 + 1):
    v = entries[r - E1] if r - E1 < len(entries) else None
    vals = [dt(v["Date"]), v["Type"], v["Item"], num(v["Quantity"]), v["Reference"], v["By"]] if v else [None] * 6
    for c, x in enumerate(vals, 1): put(ent, r, c, x, {1: "ddd dd mmm yy", 4: "General"}.get(c), inp=True)
    put(ent, r, 7, f'=IF(C{r}="","",IFERROR(INDEX({IT("C")},MATCH(C{r},{IT("A")},0)),"?"))', color=GREY)
    put(ent, r, 8, f'=IF(COUNTA(A{r}:F{r})=0,"",IF(NOT(ISNUMBER(A{r})),"Fix: date missing or not a date",IF(A{r}>{TODAY},"Fix: date is in the future",IF(COUNTIF(Start!$A$18:$A$24,B{r})=0,"Fix: choose a type",IF(ISNA(MATCH(C{r},{IT("A")},0)),"Fix: item is not in the Items list",IF(NOT(ISNUMBER(D{r})),"Fix: quantity is not a number",IF(OR(D{r}=0,AND(D{r}<0,B{r}<>"Correct",B{r}<>"Order")),"Fix: quantity must be above 0",IF(AND(B{r}="Make",COUNTIF({RE("A")},C{r})=0),"Fix: only a product with a recipe can be made",IF(E{r}="","OK",IF(COUNTIFS($A${E1}:$A{r},A{r},$B${E1}:$B{r},B{r},$C${E1}:$C{r},C{r},$D${E1}:$D{r},D{r},$E${E1}:$E{r},E{r})>1,"Check: possible repeat","OK"))))))))))')
    put(ent, r, 9, f'=IF(OR(LEFT(H{r},3)="Fix",LEFT(H{r},5)="Check"),COUNTIF(H${E1}:H{r},"Fix*")+COUNTIF(H${E1}:H{r},"Check*"),"")', color=GREY)
choose(ent, f"B{E1}:B{E2}", "Start!$A$18:$A$24", "Choose a type from the list."); choose(ent, f"C{E1}:C{E2}", IT("A"), "This item is not in the Items list.")
paint(ent, f"H{E1}:H{E2}", [(f'LEFT($H{E1},3)="Fix"', RED), (f'LEFT($H{E1},5)="Check"', AMB)]); ent.freeze_panes = "A6"; ent.auto_filter.ref = f"A5:I{E2}"

# ---- Recipes
head(rec, 5, ["Product", "Ingredient", "Amount for one", "Unit", "Made so far", "Used so far", "Used in last 28 days", "Still to make (plan)", "Needed for plan", "Short for plan?", "Check"], auto=range(3, 11))
for r in range(R1, R2 + 1):
    v = recipes[r - R1] if r - R1 < len(recipes) else None
    for c, x in enumerate([v["Product"], v["Ingredient"], num(v["Amount for one"])] if v else [None] * 3, 1): put(rec, r, c, x, "General" if c == 3 else None, inp=True)
    b = f'=IF($A{r}="","",'
    put(rec, r, 4, b + f'IFERROR(INDEX({IT("C")},MATCH(B{r},{IT("A")},0)),"?"))', color=GREY)
    put(rec, r, 5, b + tot("Make", f"$A{r}") + ")", QTY); put(rec, r, 6, b + f"E{r}*C{r})", QTY)
    put(rec, r, 7, b + tot("Make", f"$A{r}", LAST28) + f"*C{r})", QTY)
    put(rec, r, 8, b + f'SUMIFS({PL("F")},{PL("B")},$A{r}))', QTY); put(rec, r, 9, b + f"H{r}*C{r})", QTY)
    put(rec, r, 10, b + f'IF(AND(H{r}>0,IFERROR(INDEX({ST("N")},MATCH(B{r},{ST("A")},0)),0)>0),"Short",""))')
    put(rec, r, 11, f'=IF(COUNTA(A{r}:C{r})=0,"",IF(COUNTIFS({IT("A")},A{r},{IT("B")},"Product")=0,"Fix: product is not on Items",IF(COUNTIF({IT("A")},B{r})=0,"Fix: ingredient is not on Items",IF(COUNTIFS({IT("A")},B{r},{IT("B")},"Product")>0,"Fix: a product cannot be an ingredient",IF(NOT(ISNUMBER(C{r})),"Fix: amount missing",IF(C{r}<=0,"Fix: amount must be above 0",IF(COUNTIFS($A${R1}:$A${R2},A{r},$B${R1}:$B${R2},B{r})>1,"Fix: ingredient listed twice","OK")))))))')
    put(rec, r, 12, f'=IF(A{r}="","",A{r}&"|"&COUNTIF(A${R1}:A{r},A{r}))', color=GREY)
rec.column_dimensions["L"].hidden = True; rec.freeze_panes = "C6"; choose(rec, f"A{R1}:B{R2}", IT("A"), "This is not in the Items list.")
paint(rec, f"J{R1}:K{R2}", [(f'OR(J{R1}="Short",LEFT(J{R1},3)="Fix")', RED)])

# ---- Stock   (N = short for plan; O..Q = helper numbers for the lists on other sheets)
head(stk, 5, ["Item", "Kind", "Unit", "In", "Out", "Corrected", "On hand", "On the way", "Needed for plan", "After plan", "Reorder level", "Status", "Order or make", "Short for plan"])
for c, n in ((15, "Days left"), (16, "Value"), (17, "Order line"), (18, "Action no."), (19, "Plan item no.")): stk.cell(5, c, n)
head(stk, 5, ["Days left", "Value", "Order line", "Action no.", "Plan item no."], c=15)
stk.column_dimensions["O"].width, stk.column_dimensions["P"].width = 13, 13
for r in range(I1, I2 + 1):
    n = f"Items!A{r}"; g = lambda c: f"Items!{c}{r}"; b = f'=IF($A{r}="","",'; used = lambda c: f'SUMIFS({RE(c)},{RE("B")},$A{r})'
    put(stk, r, 1, f'=IF({n}="","",{n})', bold=True); put(stk, r, 2, b + g("B") + ")", color=GREY); put(stk, r, 3, b + g("C") + ")", color=GREY)
    put(stk, r, 4, b + "+".join(tot(t, f"$A{r}") for t in ("Opening", "Receive", "Make")) + ")", QTY)
    put(stk, r, 5, b + "+".join(tot(t, f"$A{r}") for t in ("Send out", "Waste")) + "+" + used("F") + ")", QTY)
    put(stk, r, 6, b + tot("Correct", f"$A{r}") + ")", QTY); put(stk, r, 7, b + f"ROUND(D{r}-E{r}+F{r},3))", QTY, bold=True)
    put(stk, r, 8, b + f'IF(B{r}="Product",SUMIFS({PL("F")},{PL("B")},$A{r}),MAX(0,ROUND({tot("Order", f"$A{r}")}-{tot("Receive", f"$A{r}")},3))))', QTY)
    put(stk, r, 9, b + f"ROUND({used('I')},3))", QTY); put(stk, r, 10, b + f"ROUND(G{r}+H{r}-I{r},3))", QTY); put(stk, r, 11, b + g("F") + ")", QTY, color=GREY)
    put(stk, r, 12, b + f'IF(G{r}<0,"Below zero",IF(J{r}<=K{r},IF(B{r}="Product","Make more","Order now"),IF(OR(G{r}<=K{r},I{r}>G{r}),IF(B{r}="Product","In the plan","On the way"),"OK"))))')
    put(stk, r, 13, b + f'IF(J{r}<=K{r},IFERROR(MAX(0,CEILING(ROUND(({g("G")}-J{r})/{g("H")},6),1)*{g("H")}),0),0))', QTY, bold=True)
    put(stk, r, 14, b + f"MAX(0,ROUND(I{r}-G{r},3)))", QTY)
    put(stk, r, 15, b + f'IF({tot("Send out", f"$A{r}", LAST28)}+{used("G")}<=0,"",MAX(0,ROUND(G{r}/(({tot("Send out", f"$A{r}", LAST28)}+{used("G")})/28),0))))', "0")
    put(stk, r, 16, b + f"MAX(0,G{r})*{g('I')})", USD)
    put(stk, r, 17, f'=IF(A{r}="","",IF(AND(B{r}<>"Product",M{r}>0),{g("D")}&"|"&(COUNTIFS(Items!D${I1}:D{r},{g("D")},M${I1}:M{r},">0",B${I1}:B{r},"<>Product")),""))', color=GREY)
    put(stk, r, 18, f'=IF(OR(L{r}="Order now",L{r}="Make more",L{r}="Below zero"),COUNTIF(L${I1}:L{r},"Order now")+COUNTIF(L${I1}:L{r},"Make more")+COUNTIF(L${I1}:L{r},"Below zero"),"")', color=GREY)
    put(stk, r, 19, f'=IF(A{r}="","",IF(I{r}>0,COUNTIF(I${I1}:I{r},">0"),""))', color=GREY)
for c in "QRS": stk.column_dimensions[c].hidden = True
stk.freeze_panes = "B6"; stk.auto_filter.ref = f"A5:P{I2}"
paint(stk, f"L{I1}:L{I2}", [(f'OR($L{I1}="Below zero",$L{I1}="Order now",$L{I1}="Make more")', RED), (f'OR($L{I1}="On the way",$L{I1}="In the plan")', AMB), (f'$L{I1}="OK"', GRN)]); paint(stk, f"N{I1}:N{I2}", [(f'AND(ISNUMBER($N{I1}),$N{I1}>0)', RED)])

# ---- Plan
w = pln; put(w, 4, 1, "Week beginning", bold=True); put(w, 4, 2, "=MIN(A7:A20)", "ddd dd mmm yyyy", bold=True)
head(w, 6, ["Day", "Product", "Quantity", "Batch no.", "Made so far", "Still to make", "Status", "Materials"], auto=(4, 5, 6, 7))
for r in range(P1, P2 + 1):
    v = plan[r - P1] if r - P1 < len(plan) else None
    for c, x in enumerate([dt(v["Day"]), v["Product"], int(v["Quantity"]), v["Batch"]] if v else [None] * 4, 1): put(w, r, c, x, {1: DAY, 3: "#,##0"}.get(c), inp=True)
    b = f'=IF(OR(B{r}="",C{r}=""),"",'
    put(w, r, 5, b + f'IF(D{r}="",0,' + tot("Make", f"B{r}", f',{EN("E")},D{r}') + "))", "#,##0"); put(w, r, 6, b + f"MAX(0,C{r}-E{r}))", "#,##0")
    put(w, r, 7, b + f'IF(D{r}="","Batch no. missing",IF(COUNTIF($D${P1}:$D${P2},D{r})>1,"Batch no. used twice",IF(F{r}=0,"Done",IF(A{r}<{TODAY},"Late",IF(E{r}>0,"Part made","To do"))))))')
    put(w, r, 8, b + f'IF(F{r}=0,"",IF(Plan_Work!{gl(5 + 2 * (r - P1))}$4=0,"Enough in stock","Short: see the list below")))')
choose(w, f"B{P1}:B{P2}", IT("A"), "This is not in the Items list.")
paint(w, f"G{P1}:G{P2}", [(f'$G{P1}="Done"', GRN), (f'OR($G{P1}="Late",LEFT($G{P1},5)="Batch")', RED), (f'$G{P1}="Part made"', AMB)]); paint(w, f"H{P1}:H{P2}", [(f'LEFT($H{P1},5)="Short"', RED)])
w["A23"] = "What the rest of the plan needs"; w["A23"].font = F(size=12, bold=True)
head(w, 24, ["", "Item", "Needed", "On hand", "Short by", "On the way", "Unit", "What to do"], auto=range(8))
for k in range(1, 31):
    r = 24 + k; m = f'MATCH({k},{ST("S")},0)'; g = lambda c: f'=IFERROR(INDEX({ST(c)},{m}),"")'
    put(w, r, 1, None); put(w, r, 2, g("A"), bold=True)
    for c, s in ((3, "I"), (4, "G"), (5, "N"), (6, "H"), (7, "C")): put(w, r, c, g(s), QTY if c < 7 else None)
    put(w, r, 8, f'=IF(B{r}="","",IF(E{r}=0,"Enough in stock",IF(F{r}>=E{r},"Short today, delivery is on the way","Order now")))')
paint(w, "H25:H54", [('LEFT($H25,5)="Short"', AMB), ('$H25="Order now"', RED)])

# ---- Plan_Work: two columns for each plan line: needed by this batch, and needed by all batches up to this one
head(wrk, 5, ["Product", "Ingredient", "On hand"])
for k in range(P2 - P1 + 1):
    a, b = gl(4 + 2 * k), gl(5 + 2 * k); pr = P1 + k; head(wrk, 5, [f"Line {k + 1}", "Up to here"], c=4 + 2 * k); wrk.column_dimensions[a].width = wrk.column_dimensions[b].width = 9
    wrk[f"{a}4"] = "Short items"; wrk[f"{b}4"] = f"=SUMPRODUCT(--({a}{R1}:{a}{R2}>0),--(ROUND({b}{R1}:{b}{R2},3)>$C${R1}:$C${R2}))"
    for c in (a, b): wrk[f"{c}4"].font = F(size=8, color=GREY)
    for r in range(R1, R2 + 1):
        put(wrk, r, 4 + 2 * k, f'=IF(AND($A{r}<>"",$A{r}=Plan!$B${pr}),N(Plan!$F${pr})*Recipes!$C{r},0)', "0.###", color=GREY)
        put(wrk, r, 5 + 2 * k, f'=IF($A{r}="",0,{gl(3 + 2 * k) + str(r) if k else 0}+SUMIFS({a}${R1}:{a}${R2},$B${R1}:$B${R2},$B{r}))', "0.###", color=GREY)
for r in range(R1, R2 + 1):
    put(wrk, r, 1, f'=IF(Recipes!A{r}="","",Recipes!A{r})', color=GREY); put(wrk, r, 2, f'=IF(Recipes!B{r}="","",Recipes!B{r})', color=GREY)
    put(wrk, r, 3, f'=IF(A{r}="",0,IFERROR(INDEX({ST("G")},MATCH(B{r},{ST("A")},0)),0))', "0.###", color=GREY)
wrk.freeze_panes = "D6"

# ---- Order
w = odr; w["A2"] = "Choose a supplier in the yellow cell, then print."; w["A2"].font = F(color=GREY)
put(w, 4, 1, "Supplier", bold=True); put(w, 4, 2, "Greenway Produce", inp=True, bold=True); w.merge_cells("B4:E4"); choose(w, "B4", SUP, "Choose a supplier from the list.")
put(w, 5, 1, "Order date", bold=True); put(w, 5, 2, f"={TODAY}", "dd mmm yyyy").alignment = Alignment(horizontal="left"); w.merge_cells("B5:E5")
put(w, 6, 1, "Expected by", bold=True); put(w, 6, 2, f'=IFERROR(B5+INDEX({IT("E")},MATCH(B4,{IT("D")},0)),"")', "dd mmm yyyy").alignment = Alignment(horizontal="left"); w.merge_cells("B6:E6")
head(w, 8, ["Item", "Quantity", "Unit", "Unit cost", "Cost"])
for k in range(1, 21):
    r = 8 + k; m = f'MATCH($B$4&"|{k}",{ST("Q")},0)'
    put(w, r, 1, f'=IFERROR(INDEX({ST("A")},{m}),"")', bold=True); put(w, r, 2, f'=IFERROR(INDEX({ST("M")},{m}),"")', "[>=1000]#,##0;General"); put(w, r, 3, f'=IFERROR(INDEX({ST("C")},{m}),"")')
    put(w, r, 4, f'=IFERROR(INDEX({IT("I")},{m}),"")', USD); put(w, r, 5, f'=IF(A{r}="","",B{r}*D{r})', USD)
put(w, 29, 1, "Total", bold=True); put(w, 29, 5, "=SUM(E9:E28)", USD, bold=True)
w["A30"] = f'=IF(B4="","Choose a supplier.",IF(COUNTIFS({IT("D")},B4,{ST("M")},">0")=0,"Nothing to order from this supplier today.",IF(COUNTIFS({IT("D")},B4,{ST("M")},">0")>20,"This page holds 20 items. See Stock for the rest.","")))'; w["A30"].font = F(color=RED[1])
head(w, 8, ["Suppliers today", "Items", "Cost"], c=7)
for k in range(15):
    r = 9 + k; put(w, r, 7, f'=IF(Start!A{28 + k}="","",Start!A{28 + k})', bold=True); put(w, r, 8, f'=IF(G{r}="","",COUNTIFS({IT("D")},G{r},{ST("M")},">0"))', "0"); put(w, r, 9, f'=IF(G{r}="","",SUMPRODUCT(({IT("D")}=G{r})*({IT("B")}<>"Product"),{ST("M")},{IT("I")}))', USD)
w.print_area = "A1:E30"; w.page_setup.orientation = "portrait"

# ---- Batch sheet
w = job; w["A2"] = "Choose the batch in the yellow cell, then print."; w["A2"].font = F(color=GREY); at = f'MATCH($B$4,{PL("D")},0)'
put(w, 4, 1, "Batch no.", bold=True); put(w, 4, 2, "W51-6", inp=True, bold=True); choose(w, "B4", PL("D"), "Choose a batch number from the plan.")
for r, (t, c, f) in enumerate([("Product", "B", None), ("Day", "A", "ddd dd mmm yyyy"), ("Still to make", "F", "#,##0")], 5):
    put(w, r, 1, t, bold=True); put(w, r, 2, f'=IFERROR(INDEX({PL(c)},{at}),"")', f, bold=True).alignment = Alignment(horizontal="left"); w.merge_cells(f"B{r}:D{r}")
head(w, 9, ["Ingredient or packaging", "Amount", "Unit", "On hand", "Enough?", "Weighed by"])
for k in range(1, 16):
    r = 9 + k; m = f'MATCH($B$5&"|{k}",{RE("L")},0)'
    put(w, r, 1, f'=IFERROR(INDEX({RE("B")},{m}),"")', bold=True); put(w, r, 2, f'=IFERROR(INDEX({RE("C")},{m})*$B$7,"")', "[>=100]#,##0;0.00"); put(w, r, 3, f'=IFERROR(INDEX({RE("D")},{m}),"")')
    put(w, r, 4, f'=IF(A{r}="","",IFERROR(INDEX({ST("G")},MATCH(A{r},{ST("A")},0)),0))', QTY); put(w, r, 5, f'=IF(OR(A{r}="",B{r}=""),"",IF(ROUND(B{r},3)<=D{r},"Yes","No"))'); put(w, r, 6, None)
    w.row_dimensions[r].height = 20
paint(w, "E10:E24", [('$E10="No"', RED), ('$E10="Yes"', GRN)])
for r, t in ((26, "Quantity made"), (27, "Best before"), (28, "Made by")): put(w, r, 1, t, bold=True); [put(w, r, c, None) for c in range(2, 5)]; w.row_dimensions[r].height = 24
w["A30"] = f'=IF(COUNTIF({RE("A")},B5)>15,"This page holds 15 ingredients. See Recipes for the rest.","After the batch: add one row on Entries. Type Make, the product, the quantity made and this batch number.")'; w["A30"].font = F(color=GREY)
w.print_area = "A1:F30"; w.page_setup.orientation = "portrait"

# ---- Checks
head(chk, 5, ["No.", "Check", "Expected", "Found", "Difference", "Result"]); types = lambda t: f'SUMIFS({EN("D")},{EN("B")},"{t}",{EN("H")},"<>Fix*")'
C = [("Rows typed on Entries = rows accepted + rows to fix", f'=SUMPRODUCT(--(({EN("A")}<>"")+({EN("B")}<>"")+({EN("C")}<>"")+({EN("D")}<>"")+({EN("E")}<>"")+({EN("F")}<>"")>0))', f'=COUNTIF({EN("H")},"OK")+COUNTIF({EN("H")},"Check*")+COUNTIF({EN("H")},"Fix*")'),
     ("Entries with a mistake (left out of stock until fixed)", "=0", f'=COUNTIF({EN("H")},"Fix*")'), ("Entries that may be repeats (counted, please check)", "=0", f'=COUNTIF({EN("H")},"Check*")'),
     ("All movements on Entries = total of the Stock sheet", f'=ROUND({types("Opening")}+{types("Receive")}+{types("Make")}+{types("Correct")}-{types("Send out")}-{types("Waste")}-SUM({RE("F")}),2)', f'=ROUND(SUM({ST("G")}),2)'),
     ("Items below zero", "=0", f'=COUNTIF({ST("G")},"<0")'), ("Mistakes on the Items sheet", "=0", f'=COUNTIF({IT("J")},"Fix*")'), ("Mistakes on the Recipes sheet", "=0", f'=COUNTIF({RE("K")},"Fix*")'),
     ("Items received above the quantity ordered", "=0", f'=SUMPRODUCT(--(ROUND(SUMIFS({EN("D")},{EN("B")},"Receive",{EN("C")},{IT("A")},{EN("H")},"<>Fix*")-SUMIFS({EN("D")},{EN("B")},"Order",{EN("C")},{IT("A")},{EN("H")},"<>Fix*"),3)>0),--({IT("A")}<>""))'),
     ("Plan lines with a missing or repeated batch number", "=0", f'=COUNTIF({PL("G")},"Batch*")'), ("Entries sheet nearly full (fewer than 50 empty rows)", "=0", f'=IF(ROWS({EN("A")})-COUNTIF({EN("H")},"?*")<50,1,0)')]
for k, (t, a, b) in enumerate(C, 1):
    r = 5 + k; put(chk, r, 1, k); put(chk, r, 2, t); put(chk, r, 3, a, "#,##0"); put(chk, r, 4, b, "#,##0"); put(chk, r, 5, f"=ROUND(D{r}-C{r},2)", "#,##0"); put(chk, r, 6, f'=IF(E{r}=0,"OK","Look")')
CE = 5 + len(C); paint(chk, f"F6:F{CE}", [('$F6="OK"', GRN), ('$F6="Look"', RED)]); put(chk, CE + 2, 2, f'=IF(COUNTIF(F6:F{CE},"Look")=0,"All {len(C)} checks passed",COUNTIF(F6:F{CE},"Look")&" of {len(C)} checks need a look")', bold=True)

# ---- Home
w = home; w["A2"] = f'="As of "&TEXT({TODAY},"dd mmm yyyy")&". Demonstration: the business and all data are fictional."'; w["A2"].font = F(color=GREY)
cards = [("Items to order", f'=COUNTIF({ST("L")},"Order now")'), ("Batches still to make", f'=COUNTIF({PL("F")},">0")'), ("Short for the plan", f'=COUNTIF({ST("N")},">0")'), ("Entries to fix or check", f'=COUNTIF({EN("H")},"Fix*")+COUNTIF({EN("H")},"Check*")'), ("Stock value", f'=SUM({ST("P")})')]
for k, (t, f) in enumerate(cards, 1):
    for r, v in ((4, t), (5, f)):
        x = w.cell(r, k, v); x.fill = fill(PALE); x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); x.font = F(color=GREY, size=9) if r == 4 else F(size=18, bold=True)
w["E5"].number_format = '"$"#,##0'; w.row_dimensions[4].height, w.row_dimensions[5].height = 28, 36; w["A5"].number_format = "0"
paint(w, "A5:D5", [("AND(COLUMN(A5)<>2,A5>0)", ("F4F6F9", RED[1]))])
w["A7"] = "To order or make"; w["G7"] = "Sheet health"; head(w, 8, ["Item", "Status", "On hand", "Quantity", "Days left"])
for k in range(1, 13):
    r = 8 + k; m = f'MATCH({k},{ST("R")},0)'
    for c, s in enumerate("ALGMO", 1): put(w, r, c, f'=IFERROR(INDEX({ST(s)},{m}),"")', QTY if c in (3, 4) else None, bold=c == 1)
paint(w, "B9:B20", [('B9<>""', RED)])
w["A21"] = f'=IF(COUNT({ST("R")})>12,"and "&(COUNT({ST("R")})-12)&" more on the Stock sheet","")'; w["A21"].font = F(color=GREY)
put(w, 8, 7, f"=Checks!B{CE + 2}", bold=True); w.merge_cells("G8:J8")
w["G10"] = "Entries to fix or check"; head(w, 11, ["What is wrong", "", "Item", "Row"], c=7); w.merge_cells("G11:H11"); w.row_dimensions[11].height = None
for k in range(1, 9):
    r = 11 + k; m = f'MATCH({k},{EN("I")},0)'; put(w, r, 7, f'=IFERROR(INDEX({EN("H")},{m}),"")'); put(w, r, 8, None); put(w, r, 9, f'=IFERROR(INDEX({EN("C")},{m})&"","")'); put(w, r, 10, f'=IFERROR({m}+{E1 - 1},"")')
    w.merge_cells(f"G{r}:H{r}")
w["G21"] = '=IF(D5>8,"and "&(D5-8)&" more on the Entries sheet","")'; w["G21"].font = F(color=GREY); w["I11"].alignment = w["J11"].alignment = Alignment(vertical="center")
for c in ("A7", "G7", "G10"): w[c].font = F(size=12, bold=True)
w["A23"] = "Made and sent out, last 7 weeks, by week beginning (jars and bottles)"; w["A23"].font = F(size=12, bold=True)
head(chk, 22, ["", "Chart data: week beginning", "Made", "Sent out", "Date"])
for k in range(7):
    r = 23 + k; put(chk, r, 5, f"={TODAY}-WEEKDAY({TODAY},2)+1-7*{6 - k}", "dd mmm yyyy", color=GREY); put(chk, r, 2, f'=TEXT(E{r},"dd mmm")')
    for c, t in ((3, "Make"), (4, "Send out")): put(chk, r, c, f'=SUMIFS({EN("D")},{EN("B")},"{t}",{EN("H")},"<>Fix*",{EN("A")},">="&E{r},{EN("A")},"<"&E{r}+7)', "#,##0")
ch = BarChart(); ch.type = "col"; ch.add_data(Reference(chk, min_col=3, max_col=4, min_row=22, max_row=29), titles_from_data=True); ch.set_categories(Reference(chk, min_col=2, min_row=23, max_row=29))
for s, c in zip(ch.series, (BLUE, "A9B4C2")): s.graphicalProperties.solidFill = c; s.graphicalProperties.line.noFill = True
ch.title = None; ch.legend.position = "t"; ch.legend.overlay = False; ch.roundedCorners = False; ch.x_axis.delete = ch.y_axis.delete = False; ch.y_axis.number_format = "#,##0"; ch.gapWidth = 60; ch.overlap = -5
ch.y_axis.majorGridlines.spPr = None; ch.graphical_properties = None; ch.width, ch.height = 27, 7.5; w.add_chart(ch, "A24")
from openpyxl.chart.shapes import GraphicalProperties
ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=__import__("openpyxl").drawing.line.LineProperties(solidFill=LINE))

for w in wb:                                   # number headings sit on the right, above their numbers
    if w.title in ("Entries", "Stock", "Start"): continue
    for row in w.iter_rows(min_row=5, max_row=24):
        for c in row:
            below = w.cell(c.row + 1, c.column)
            if c.font.color is not None and c.font.color.rgb == "00FFFFFF" and c.value and (below.number_format != "General" or c.value in ("Quantity", "Days left", "Row")): c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right")
wb.active = 1; [setattr(x.sheet_view, "tabSelected", x.title == "Home") for x in wb]
wb.save(root / "Stock_Tracker.xlsx"); print("Built", root / "Stock_Tracker.xlsx", [x.title for x in wb])
