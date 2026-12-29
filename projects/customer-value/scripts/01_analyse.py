"""Loads the public Online Retail file into SQLite, runs the SQL, and writes the results.

    python 01_analyse.py "<path to Online Retail.xlsx>" <work_folder>
"""
import csv, json, sqlite3, sys
from pathlib import Path
import pandas as pd
here = Path(__file__).resolve().parents[1]; work = Path(sys.argv[2]); work.mkdir(parents=True, exist_ok=True); cache = work / "retail.pkl"
d = pd.read_pickle(cache) if cache.exists() else pd.read_excel(sys.argv[1]); d.to_pickle(cache)      # the Excel file takes minutes to read, so it is read once
raw = pd.DataFrame({"invoice": d.InvoiceNo.astype(str), "code": d.StockCode.astype(str), "description": d.Description, "qty": d.Quantity, "time": d.InvoiceDate.astype(str), "day": d.InvoiceDate.dt.strftime("%Y-%m-%d"), "price": d.UnitPrice, "customer": d.CustomerID.astype("Int64").astype(object).where(d.CustomerID.notna(), None), "country": d.Country})
db = sqlite3.connect(work / "retail.db"); raw.to_sql("raw", db, if_exists="replace", index=False)
for f in sorted((here / "sql").glob("*.sql")): db.executescript(f.read_text(encoding="utf-8"))
q = lambda s: [list(r) for r in db.execute(s)]
out = {"log": q("SELECT item, n FROM clean_log ORDER BY no"), "months": q("SELECT month, round(net), orders FROM months ORDER BY 1"), "repeat": q("SELECT * FROM repeat_orders ORDER BY 1, 2"),
       "total": q("SELECT round(sum(net)), round(sum(net_unknown)) FROM months")[0], "last_day": q("SELECT max(day) FROM lines")[0][0],
       "customers": q("SELECT customer, country, orders, first_day, last_day, round(usual_gap, 1), round(net, 2), customer_group FROM customers ORDER BY net DESC")}
(here / "output").mkdir(exist_ok=True); (here / "output/results.json").write_text(json.dumps(out, separators=(",", ":")), encoding="utf-8", newline="\n")
with open(here / "output/customers_to_contact.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f, lineterminator="\n"); w.writerow(["Customer", "Country", "Orders", "Last order", "Days quiet", "Usual gap (days)", "Net sales (GBP)"])
    w.writerows(q("SELECT customer, country, orders, last_day, days_quiet, round(usual_gap), round(net) FROM customers WHERE customer_group = 'Slipping away' ORDER BY net DESC"))
for r in q("SELECT customer_group, count(*), round(sum(net)), round(100.0 * sum(net) / (SELECT sum(net) FROM customers), 1) FROM customers GROUP BY 1 ORDER BY 3 DESC"): print(r)
print(out["log"], out["total"])