"""Compares the SQL results with the answer key, which was worked out separately from the clean records.

    python 03_test_database.py <answer_key.json> [server]
"""
import json, subprocess, sys
key = json.load(open(sys.argv[1])); server = sys.argv[2] if len(sys.argv) > 2 else r"localhost\SQLEXPRESS"
def q(sql):
    r = subprocess.run(["sqlcmd", "-S", server, "-E", "-C", "-b", "-d", "ProductProfitDemo", "-h", "-1", "-W", "-s", "|", "-Q", "SET NOCOUNT ON; " + sql], capture_output=True, text=True)
    if r.returncode: sys.exit(r.stdout + r.stderr)
    return [l.split("|") for l in r.stdout.splitlines() if l.strip()]
COLS = {"gross": "SalesBeforeRefunds", "refunds": "Refunds", "net_sales": "NetSales", "cost": "ProductCost", "fees": "ChannelFees", "shipping": "Shipping", "ads": "Ads", "units": "Units", "profit": "Profit"}
n = bad = 0
def eq(name, got, want):
    global n, bad
    n += 1
    if abs(got - want) > .011: bad += 1; print(f"  FAIL {name}: SQL {got} expected {want}")
for box, group in (("months", "CONVERT(char(7), MonthStart, 23)"), ("products", "CONCAT([Year], '|', REPLACE(SKU, 'NO-PRODUCT', 'BRAND'))"), ("channels", "CONCAT([Year], '|', Channel)")):
    sep = " + '~' + ".join(f"CAST(CAST(SUM({c}) AS decimal(18,4)) AS varchar(30))" for c in COLS.values())
    rows = {k.replace("^", "|"): dict(zip(COLS, map(float, v.split("~")))) for k, v in q(f"SELECT REPLACE({group}, '|', '^'), {sep} FROM rpt.ProfitByMonth GROUP BY {group}")}
    want = {k: v for k, v in key[box].items()}
    eq(f"{box}: number of rows", len(rows), len(want))
    for k, v in want.items():
        for c in COLS: eq(f"{box} {k} {c}", rows.get(k, {}).get(c, 0), v[c])
issues = {(a, b): int(c) for a, b, c in q("SELECT Source, Issue, COUNT(*) FROM rpt.DataIssue GROUP BY Source, Issue")}; I = key["issues"]
eq("order lines repeated", issues.get(("Order lines", "Repeated row"), 0), I["order lines repeated"]); eq("order line conflict", issues.get(("Order lines", "Same order line, different details"), 0), I["order line conflict"])
eq("unknown product lines", issues.get(("Order lines", "Product code not in product list"), 0), I["unknown product lines"]); eq("ad rows repeated", issues.get(("Ad spend", "Repeated row"), 0), I["ad rows repeated"])
eq("refund without order", sum(v for k, v in issues.items() if k[0] == "Refunds"), I["refund without order"]); eq("total issues", sum(issues.values()), sum(I.values()))
eq("orders", int(q("SELECT COUNT(DISTINCT OrderID) FROM rpt.Sales")[0][0]), key["rows"]["orders"]); eq("built-in checks not OK", int(q("SELECT COUNT(*) FROM rpt.DataCheck WHERE Result <> 'OK'")[0][0]), 0)
print(f"{n - bad} of {n} SQL figures match the answer key"); sys.exit(1 if bad else 0)
