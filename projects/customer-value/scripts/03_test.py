"""Works out the same figures again in pandas, without the SQL, and compares.   python 03_test.py <work_folder>"""
import json, sys
from pathlib import Path
import pandas as pd
r = json.loads((Path(__file__).resolve().parents[1] / "output/results.json").read_text(encoding="utf-8")); n = bad = 0
def eq(what, a, b, tol=0.51):
    global n, bad; n += 1
    if not (a == b or (isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) <= tol)): bad += 1; print("  DIFFERENT", what, a, b) if bad < 15 else None
raw = pd.read_pickle(Path(sys.argv[1]) / "retail.pkl"); d = raw.drop_duplicates(); code = d.StockCode.astype(str); prod = code.str[:5].str.isdigit() & (code.str.len() >= 5)
s = d[prod & (d.UnitPrice > 0)].copy(); s["v"] = s.Quantity * s.UnitPrice; s["day"] = s.InvoiceDate.dt.normalize(); s["m"] = s.day.dt.strftime("%Y-%m"); s["InvoiceNo"] = s.InvoiceNo.astype(str)
for (what, got), want in zip(r["log"], [len(raw), len(raw) - len(d), int((~prod).sum()), int((prod & (d.UnitPrice <= 0)).sum()), len(s), int(s.CustomerID.isna().sum())]): eq(what, got, want)
eq("total", r["total"][0], s.v.sum()); eq("unknown", r["total"][1], s[s.CustomerID.isna()].v.sum())
buys = s[s.Quantity > 0]; mo = buys.groupby("m").InvoiceNo.nunique(); mv = s.groupby("m").v.sum()
for m, v, o in r["months"]: eq(m, v, mv[m]); eq(m, o, int(mo[m]))
k = buys[buys.CustomerID.notna()]; net = s.groupby("CustomerID").v.sum(); end = s.day.max(); seen = 0
for c, g in k.groupby("CustomerID"):
    days = sorted(g.day.unique()); row = by[c] if seen else (by := {x[0]: x for x in r["customers"]})[c]; seen += 1
    gap = (days[-1] - days[0]).days / (len(days) - 1) if len(days) > 1 else None; orders = g.InvoiceNo.nunique(); quiet = (end - days[-1]).days
    group = "New" if (end - days[0]).days <= 60 else "One order" if orders == 1 else "Occasional" if orders < 4 else "Slipping away" if quiet > max(60, 2 * (gap or 0)) else "Regular"
    for what, a, b, t in (("orders", row[2], orders, 0), ("first", row[3], str(days[0].date()), 0), ("last", row[4], str(days[-1].date()), 0), ("gap", row[5], gap, .051), ("net", row[6], net[c], .51), ("group", row[7], group, 0)): eq(f"{c} {what}", a, b, t)
eq("customers", len(r["customers"]), seen)
p = k.assign(p=k.day.dt.year * 12 + k.day.dt.month); f = p.groupby("CustomerID").p.transform("min"); co = p.assign(f=f, l=p.p - f).groupby(["f", "l"]).CustomerID.nunique()
for m, l, c in r["repeat"]: eq(f"{m}+{l}", c, int(co[int(m[:4]) * 12 + int(m[5:]), l]))
eq("repeat cells", len(r["repeat"]), len(co)); print(f"{n - bad:,} of {n:,} figures match the separate calculation"); sys.exit(bad > 0)