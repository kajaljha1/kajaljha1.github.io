"""Compares a saved workbook with the answer key, which was worked out from the clean records.

    python 03_test_workbook.py <workbook.xlsx> <answer_key.json> <month number>
"""
import json, sys, warnings
import openpyxl
warnings.filterwarnings("ignore")
wb = openpyxl.load_workbook(sys.argv[1], data_only=True); key = json.load(open(sys.argv[2])); m = int(sys.argv[3]); K = key["months"][str(m)]
bad = n = 0
def eq(name, got, want):
    global bad, n
    n += 1; ok = abs((got or 0) - want) < .011 if isinstance(want, (int, float)) else got == want
    if not ok: bad += 1; print(f"  FAIL {name}: workbook {got} expected {want}")
def table(sheet, first="A"):
    rows = list(wb[sheet].iter_rows(values_only=True)); h = rows[0]; return [dict(zip(h, r)) for r in rows[1:] if r[0] is not None]
P = wb["P&L"]; line = {P.cell(r, 2).value: r for r in range(7, 25)}
ytd = {}
for i in range(1, m + 1):
    for a, v in key["months"][str(i)]["accounts"].items(): ytd[a] = ytd.get(a, 0) + v
for a in set(ytd): eq("month " + a, P.cell(line[a], 3).value, K["accounts"].get(a, 0)); eq("YTD " + a, P.cell(line[a], 9).value, ytd[a])
eq("net profit", P.cell(line["Net profit"], 3).value, 2 * K["accounts"]["Revenue"] - sum(K["accounts"].values())); eq("YTD net profit", P.cell(line["Net profit"], 9).value, 2 * ytd["Revenue"] - sum(ytd.values()))
R = wb["Receivables"]; eq("total owed", R["C25"].value, K["outstanding"]); eq("overdue", R["I25"].value, K["overdue"]); eq("over 90", R["H25"].value, K["over90"]); eq("unmatched receipts", -R["C28"].value, K["unmatched_in"])
got = {R.cell(r, 2).value: R.cell(r, 9).value for r in range(5, 25) if R.cell(r, 2).value}
for c, v in K["overdue_by_customer"].items(): eq("overdue " + c, got.get(c), v)
S, E, B = table("Data_Sales"), table("Data_Expenses"), table("Data_Bank")
eq("bank balance", wb["Summary"]["H5"].value, K["bank"])
eq("overpaid bills", {e["Bill No"]: round(e["Overpaid"], 2) for e in E if e["Overpaid"]}, K["overpaid_bills"])
eq("overpaid invoices", {s["Invoice No"]: round(-s["Outstanding"], 2) for s in S if s["Outstanding"] < 0}, K["overpaid_invoices"])
eq("receipts to match, count", sum(1 for b in B if b["In Key"]), K["unmatched_in_n"]); eq("payments with no bill", sum(b["Money Out"] for b in B if b["Out Key"]), K["nobill"]); eq("no bill, count", sum(1 for b in B if b["Out Key"]), K["nobill_n"])
errs = [f"{w.title}!{c.coordinate}" for w in wb for row in w.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith(("#N/A", "#REF", "#VALUE", "#DIV", "#NAME", "#NUM", "#NULL", "#SPILL"))]
eq("cells showing an error", len(errs), 0)
imp = {r[9]: r for r in wb["Data_Issues"].iter_rows(min_row=2, max_row=4, values_only=True)}
D = key["duplicates"]
for s, k in (("Sales", "sales"), ("Expenses", "expenses"), ("Bank", "bank")): eq(s + " repeats removed", imp[s][11], D[k])
print(f"Month {m}: {n - bad} of {n} tests passed | workbook says: {wb['Checks']['F15'].value}" if not bad else f"Month {m}: {bad} of {n} FAILED | {wb['Checks']['F15'].value}")
sys.exit(1 if bad else 0)
