"""Creates fictional shop exports for the product profit demo, plus an answer key.

    python 01_generate_source_data.py <output_folder>

The answer key is worked out here, from clean records, BEFORE mess is added. It never uses the SQL.
Everything is invented. The random seed is fixed, so each run gives the same files.
"""
import csv, json, random, sys
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

R = random.Random(20262)
OUT = Path(sys.argv[1]); SRC = OUT / "source_data"; SRC.mkdir(parents=True, exist_ok=True)
START, END = date(2025, 1, 1), date(2026, 11, 30)

# sku, name, category, price, unit cost, orders a week, shipping per unit, refund rate, returned goods resaleable, ads as share of sales
P = [("LT-101", "Aurora Table Lamp", "Lighting", 89, 35.5, 9.5, 8.4, .13, .15, .150),
     ("LT-102", "Harbour Floor Lamp", "Lighting", 139, 58, 2.8, 15.5, .07, .5, .060),
     ("LT-103", "Pebble Night Light", "Lighting", 24, 7.8, 5.0, 3.1, .03, .8, .030),
     ("LT-104", "Woven Pendant Shade", "Lighting", 64, 22, 3.0, 7.2, .05, .7, .040),
     ("TX-201", "Linen Throw", "Textiles", 58, 19.5, 6.5, 4.6, .04, .9, .050),
     ("TX-202", "Velvet Cushion Cover", "Textiles", 26, 7.2, 8.0, 2.9, .05, .9, .045),
     ("TX-203", "Wool Runner Rug", "Textiles", 119, 49, 2.6, 13.0, .08, .8, .070),
     ("TX-204", "Cotton Bath Set", "Textiles", 46, 17.5, 4.5, 5.1, .03, .9, .030),
     ("TX-205", "Striped Tea Towels", "Textiles", 18, 5.4, 5.5, 2.4, .02, .9, .010),
     ("KT-301", "Stoneware Dinner Set", "Kitchen", 98, 41, 3.6, 13.5, .09, .1, .050),
     ("KT-302", "Oak Serving Board", "Kitchen", 42, 13.5, 5.0, 4.8, .02, .9, .020),
     ("KT-303", "Glass Storage Trio", "Kitchen", 34, 11.8, 4.8, 6.0, .06, .1, .030),
     ("KT-304", "Copper Kettle", "Kitchen", 74, 31, 2.7, 6.2, .04, .7, .050),
     ("KT-305", "Ceramic Mug Pair", "Kitchen", 28, 8.6, 6.0, 4.4, .04, .1, .025),
     ("FN-401", "Folding Side Table", "Furniture", 79, 36, 4.2, 19.5, .06, .6, .050),
     ("FN-402", "Rattan Stool", "Furniture", 92, 39, 2.9, 14.0, .05, .7, .045),
     ("FN-403", "Ladder Shelf", "Furniture", 149, 66, 2.0, 24.0, .06, .6, .055),
     ("FN-404", "Hallway Bench", "Furniture", 189, 88, 1.2, 29.0, .05, .7, .050),
     ("DC-501", "Beeswax Candle Set", "Decor", 32, 7.4, 6.8, 3.2, .01, .9, .012),
     ("DC-502", "Botanical Print", "Decor", 38, 6.9, 4.4, 4.0, .02, .9, .030),
     ("DC-503", "Round Wall Mirror", "Decor", 108, 44, 2.5, 17.0, .10, .1, .060),
     ("DC-504", "Terracotta Planter", "Decor", 36, 11.0, 4.6, 7.4, .07, .1, .030),
     ("DC-505", "Reed Diffuser", "Decor", 29, 8.1, 5.6, 3.0, .02, .8, .035),
     ("DC-506", "Paper Star Garland", "Decor", 21, 5.8, 3.2, 2.5, .03, .8, .150)]
SKU = {p[0]: p for p in P}
COST = {p[0]: [(START, p[4])] for p in P}
COST["LT-101"].append((date(2026, 3, 1), 43.0))      # supplier price rise on the best seller
COST["KT-301"].append((date(2026, 2, 1), 46.5))
COST["FN-401"].append((date(2026, 5, 1), 39.0))
COST["DC-501"].append((date(2026, 1, 1), 7.9))
def unit_cost(sku, d): return [c for f, c in COST[sku] if f <= d][-1]

SEASON = {1: .85, 2: .82, 3: .9, 4: .92, 5: .95, 6: .9, 7: .88, 8: .92, 9: 1.0, 10: 1.12, 11: 1.45, 12: 1.6}
lines, charges, refunds = [], {}, []
oid, rid, d = 100000, 5000, START
while d <= END:
    growth = 1 + .16 * (d - START).days / 365
    rate = {p[0]: p[5] * SEASON[d.month] * growth / 7 * (1.35 if p[0] == "LT-101" and d.year == 2026 else 1) for p in P}
    lam = sum(rate.values()) / 1.35
    n = max(0, round(R.gauss(lam, lam ** .5)))
    for _ in range(n):
        oid += 1
        channel = "Marketplace" if R.random() < (.38 if d.year == 2025 else .50) else "Web Store"
        k = R.choices([1, 2, 3], [.71, .23, .06])[0]
        picks = []
        while len(picks) < k:
            s = R.choices(list(rate), list(rate.values()))[0]
            if s not in picks: picks.append(s)
        total = ship = 0
        for ln, s in enumerate(picks, 1):
            p = SKU[s]; q = R.choices([1, 2, 3], [.84, .13, .03])[0]
            price = round(p[3] * (1 if d.year == 2025 else 1.02), 2)
            disc = round(price * q * R.choices([0, .1, .15, .2], [.72, .16, .08, .04])[0], 2)
            lines.append(dict(o=oid, ln=ln, d=d, c=channel, s=s, q=q, p=price, disc=disc))
            total += price * q - disc; ship += p[6] * q
            if R.random() < p[7] * (1.25 if channel == "Marketplace" else .85):
                rq = q if R.random() < .85 else 1; rd = d + timedelta(R.randint(5, 24))
                if rd <= END:
                    rid += 1; refunds.append(dict(r=rid, o=oid, s=s, d=rd, q=rq, a=round((price * q - disc) * rq / q, 2), back=R.random() < p[8], od=d, c=channel))
        fee = round(total * .15, 2) if channel == "Marketplace" else round(total * .029 + .30, 2)
        charges[oid] = (fee, round(ship * R.uniform(.93, 1.09) * (.82 if k > 1 else 1), 2))
    d += timedelta(1)

# A few lines carry a product code that is not in the product list. They stay in sales, with no cost.
for l in R.sample([l for l in lines if l["s"] == "TX-205" and l["d"].year == 2026 and not any(r["o"] == l["o"] for r in refunds)], 4): l["s"] = "HL-999"

ads, by_month = [], defaultdict(float)
for l in lines:
    by_month[l["d"].replace(day=1), l["c"], l["s"]] += l["p"] * l["q"] - l["disc"]
for (m, c, s), v in sorted(by_month.items()):
    if s == "HL-999": continue
    share = SKU[s][9] * (1.45 if s == "LT-101" and m.year == 2026 else 1) * (1.15 if c == "Marketplace" else .95)
    a = round(v * share * R.uniform(.85, 1.15), 2)
    if a >= 5: ads.append(dict(m=m, c=c, n=f"{SKU[s][1]} ads", s=s, a=a))
for m in sorted({k[0] for k in by_month}):            # brand campaigns belong to no single product
    ads.append(dict(m=m, c="Web Store", n="Brand awareness", s="", a=round(R.uniform(230, 340) * SEASON[m.month], 2)))

# ---------------- answer key, from the clean records only
KEYS = ("gross", "refunds", "cost", "fees", "shipping", "ads", "units", "refund_units")
month, prod, chan = (defaultdict(lambda: dict.fromkeys(KEYS, 0.0)) for _ in range(3))
def add(d, s, c, **kw):
    for box, key in ((month, d.strftime("%Y-%m")), (prod, f"{d.year}|{s or 'BRAND'}"), (chan, f"{d.year}|{c}")):
        for k, v in kw.items(): box[key][k] += v
tot = defaultdict(float)
for l in lines: l["net"] = l["p"] * l["q"] - l["disc"]; tot[l["o"]] += l["net"]
for l in lines:
    f, sh = charges[l["o"]]; w = l["net"] / tot[l["o"]]
    add(l["d"], l["s"], l["c"], gross=l["net"], units=l["q"], cost=0 if l["s"] == "HL-999" else l["q"] * unit_cost(l["s"], l["d"]), fees=f * w, shipping=sh * w)
for r in refunds: add(r["d"], r["s"], r["c"], refunds=r["a"], refund_units=r["q"], cost=-r["q"] * unit_cost(r["s"], r["od"]) if r["back"] else 0)
for a in ads: add(a["m"], a["s"], a["c"], ads=a["a"])
def finish(box):
    out = {}
    for k, v in sorted(box.items()):
        v["net_sales"] = v["gross"] - v["refunds"]; v["profit"] = v["net_sales"] - v["cost"] - v["fees"] - v["shipping"] - v["ads"]; out[k] = {a: round(b, 2) for a, b in v.items()}
    return out
key = dict(months=finish(month), products=finish(prod), channels=finish(chan))

# ---------------- write the exports, adding the mess
def write(name, head, rows):
    with open(SRC / name, "w", newline="", encoding="utf-8") as f: w = csv.writer(f); w.writerow(head); w.writerows(rows)
def fdate(d): return d.isoformat() if d.year == 2025 else d.strftime("%d/%m/%Y")
def fch(c): return R.choices([c, c.upper(), c.lower() + " ", c.replace(" ", "")], [.9, .04, .03, .03])[0]
def fsku(s): return R.choices([s, s.lower(), " " + s], [.93, .04, .03])[0]
def famt(v): return R.choices([f"{v:.2f}", f"${v:,.2f}"], [.93, .07])[0]
dups = {}
for y in (2025, 2026):
    rows = [[l["o"], l["ln"], fdate(l["d"]), fch(l["c"]), fsku(l["s"]), l["q"], famt(l["p"]), famt(l["disc"])] for l in lines if l["d"].year == y]
    i = R.randint(1000, 3000); rep = [list(r) for r in rows[i:i + (28 if y == 2025 else 41)]]; dups[y] = len(rep)
    if y == 2026: bad = list(rows[500]); bad[5] = bad[5] + 5; rows.append(bad)      # same order line, different quantity
    write(f"order_lines_{y}.csv", ["Order ID", "Line", "Order Date", "Channel", "SKU", "Qty", "Unit Price", "Discount"], rows + rep)
write("order_charges.csv", ["Order ID", "Channel Fee", "Shipping Cost"], [[o, f"{f:.2f}", f"{s:.2f}"] for o, (f, s) in charges.items()])
rr = [[f"R{r['r']}", r["o"], fsku(r["s"]), fdate(r["d"]), r["q"], famt(r["a"]), "Y" if r["back"] else "N"] for r in refunds]
rr.insert(200, ["R9999", 999999, "TX-201", "2025-08-14", 1, "58.00", "N"])            # refund for an order that does not exist
write("refunds.csv", ["Refund ID", "Order ID", "SKU", "Refund Date", "Qty", "Refund Amount", "Back In Stock"], rr)
ar = [[a["m"].strftime("%Y-%m"), a["c"], a["n"], a["s"], f"{a['a']:.2f}"] for a in ads]
write("ad_spend.csv", ["Month", "Channel", "Campaign", "SKU", "Spend"], ar + [ar[40], ar[41]])
write("products.csv", ["SKU", "Product", "Category", "List Price"], [[p[0], p[1], p[2], f"{p[3]:.2f}"] for p in P])
write("product_costs.csv", ["SKU", "Effective From", "Unit Cost"], [[s, f.isoformat(), f"{c:.2f}"] for s, v in COST.items() for f, c in v])
key["issues"] = {"order lines repeated": sum(dups.values()), "order line conflict": 1, "unknown product lines": 4, "refund without order": 1, "ad rows repeated": 2}
key["rows"] = {"orders": len(charges), "lines": len(lines), "refunds": len(refunds), "ads": len(ads)}
json.dump(key, open(OUT / "answer_key.json", "w"), indent=1)

print(key["rows"])
for y in ("2025", "2026"):
    t = {k: sum(v[k] for m, v in key["months"].items() if m[:4] == y and m[5:] <= "11") for k in ("net_sales", "profit", "refunds", "cost", "fees", "shipping", "ads")}
    print(y, "Jan-Nov", {k: round(v) for k, v in t.items()}, f"margin {t['profit'] / t['net_sales']:.1%}")
print("channels", {k: (round(v["net_sales"]), f"{v['profit'] / v['net_sales']:.1%}") for k, v in key["channels"].items()})
for k, v in sorted(((k, v) for k, v in key["products"].items() if k[:4] == "2026"), key=lambda x: x[1]["profit"]):
    print(f"{k[5:]:7} {SKU[k[5:]][1] if k[5:] in SKU else '-':22} sales {v['net_sales']:8.0f} profit {v['profit']:8.0f} {v['profit'] / (v['net_sales'] or 1):7.1%}  2025: {key['products'].get('2025' + k[4:], {}).get('profit', 0):.0f}")
