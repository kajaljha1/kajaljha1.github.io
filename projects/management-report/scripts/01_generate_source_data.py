"""Creates SYNTHETIC monthly exports for a fictional wholesaler, "Brightleaf Supplies".

The exports are deliberately messy, the way real ones are. The clean figures are kept
separately in an answer key so the finished workbook can be tested against them.

    python 01_generate_source_data.py <output_folder>
"""
import csv, json, os, random, sys
from datetime import date, timedelta
from collections import defaultdict

random.seed(20261)
OUT = sys.argv[1]
SRC, NEXT = os.path.join(OUT, "source_data"), os.path.join(OUT, "next_month_example")
YEAR, OPENING_BANK, HELD_BACK = 2026, 110000.00, 12    # December is the "next month" demo

# name, terms, share of invoices, typical days late, typical invoice size
CUSTOMERS = [("Northgate Clinic",30,9,2,2600),("Harbour View Hotel",30,8,4,3100),("Elm Street Schools Trust",45,7,0,2900),
 ("Kestrel Facilities",30,12,38,3300),("Oakline Property Care",30,6,3,1900),("Summit Food Hall",14,6,5,1500),
 ("Riverside Care Homes",30,8,1,2700),("Bluebird Bakery",14,5,2,900),("Castle Fitness",30,4,9,1100),("Meadow Vets",30,4,1,850),
 ("Pioneer Packaging Co",30,6,6,2400),("Lakeside Events",14,4,27,1700),("Granite Construction",45,6,12,2800),("Willow Dental Group",30,4,0,950),
 ("Crown Car Wash",14,3,4,700),("Fernhill Farm Shop",14,3,3,650),("Metro Print Works",30,3,7,1200),("Alder Community Centre",30,2,2,800)]
GROUPS = [("Cleaning Supplies",.50),("Packaging",.32),("Safety Wear",.18)]
SEASON = [.88,.90,1.0,.98,1.03,1.05,.97,.94,1.06,1.10,1.02,1.12]
SUPPLIERS = {"Cost of goods sold":["Allied Chem Wholesale","Paperline Mills","SafeHands Import"],"Freight & delivery":["Swift Haulage","ParcelPoint"],
 "Wages":["Payroll"],"Rent & utilities":["Dockside Estates","City Power"],"Vehicles & travel":["FuelCard Services","Station Garage"],
 "Marketing":["Bright Ads","PrintHub"],"Software & phones":["CloudLedger","TeleOne"],"Repairs & maintenance":["FixIt Services"],
 "Professional fees":["Moss & Co Accountants"],"Bank charges":["Bank"]}
RAWCAT = {"Cost of goods sold":["Stock purchases","stock purchase","COGS"],"Freight & delivery":["Freight","Courier","freight "],"Wages":["Wages"],
 "Rent & utilities":["Rent","Utilities"],"Vehicles & travel":["Fuel","Motor","Travel"],"Marketing":["Marketing","Advertising"],
 "Software & phones":["Software","Telephone"],"Repairs & maintenance":["Repairs"],"Professional fees":["Accountancy"],"Bank charges":["Bank charges"]}
r2 = lambda x: round(x + 1e-9, 2)
def dm(m): return (date(YEAR + (m == 12), m % 12 + 1, 1) - date(YEAR, m, 1)).days

sales, bills, moves = [], [], []
inv, cn, bill = 10201, 501, 20101
for m in range(1, 13):
    n, made = round(56 * SEASON[m-1]), []
    for _ in range(n):
        c = random.choices(CUSTOMERS, [x[2] for x in CUSTOMERS])[0]
        d = date(YEAR, m, random.randint(1, dm(m)))
        g = random.choices([x[0] for x in GROUPS], [x[1] for x in GROUPS])[0]
        amt = r2(c[4] * random.uniform(.55, 1.5))
        made.append(dict(no=f"INV-{inv}", d=d, cust=c[0], g=g, amt=amt, to="", due=d + timedelta(c[1]), late=c[3])); inv += 1
    sales += made
    for i in random.sample(made, 2):                       # credit notes: 10-30% of an invoice
        d = min(i["d"] + timedelta(random.randint(1, 9)), date(YEAR, m, dm(m)))
        sales.append(dict(no=f"CN-{cn}", d=d, cust=i["cust"], g=i["g"], amt=-r2(i["amt"] * random.uniform(.1, .3)), to=i["no"], due=d)); cn += 1
    rev = sum(i["amt"] for i in made)
    freight = .055 * (1.42 if m >= 8 else 1)                 # story: freight cost jumps from August
    plan = [("Cost of goods sold", rev*.56*random.uniform(.97,1.03), 8), ("Freight & delivery", rev*freight*random.uniform(.96,1.04), 5), ("Wages", 21500 + (900 if m >= 7 else 0), 1),
            ("Rent & utilities", 5200 + random.uniform(-150, 250), 2), ("Vehicles & travel", random.uniform(1300,1800), 4), ("Marketing", random.uniform(900,2100), 2),
            ("Software & phones", random.uniform(640,720), 2), ("Repairs & maintenance", random.uniform(200,900), 1), ("Professional fees", 450, 1), ("Bank charges", random.uniform(36,58), 1)]
    for acc, total, k in plan:
        w = [random.uniform(.6, 1.4) for _ in range(k)]
        for x in w:
            d = date(YEAR, m, dm(m)) if acc in ("Wages", "Bank charges") else date(YEAR, m, random.randint(1, dm(m)))
            bills.append(dict(no=f"BILL-{bill}", d=d, sup=random.choice(SUPPLIERS[acc]), acc=acc, cat=random.choice(RAWCAT[acc]), amt=r2(total*x/sum(w)))); bill += 1

# four bills that arrive with no usable category
for b in random.sample([b for b in bills if b["acc"] in ("Vehicles & travel", "Marketing") and b["d"].month < 12], 4):
    b["acc"], b["cat"] = "Uncategorised", random.choice(["", "Misc?"])

credits = defaultdict(float)
for s in sales:
    if s["to"]: credits[s["to"]] += s["amt"]
invs = [s for s in sales if not s["to"]]
by = defaultdict(list)
for i in invs: by[i["cust"]].append(i)
special = {}
early = [i for i in invs if i["d"].month < 10 and i["late"] < 10]
pick = random.sample(early, 13)
for i in pick[:5]: special[i["no"]] = "part"
for i in pick[5:9]: special[i["no"]] = "noref"
for i in pick[9:11]: special[i["no"]] = "over"
joint = None
hv = [i for i in by["Harbour View Hotel"] if i["d"].month in (8, 9) and i["no"] not in special][:2]
for i in hv: special[i["no"]] = "joint"
for i in invs:
    net = r2(i["amt"] + credits[i["no"]]); pay = i["due"] + timedelta(max(-6, round(random.gauss(i["late"], 5))))
    if i["cust"] == "Kestrel Facilities" and i["d"].month >= 8: pay += timedelta(45)       # story: one big slow payer
    kind = special.get(i["no"], "ok"); t = i["no"]
    if kind == "joint": continue
    amt = r2(net * .6) if kind == "part" else r2(net + 100) if kind == "over" else net
    ref = {"noref": ""}.get(kind, random.choice([t, t.replace("-", " "), t.replace("-", ""), t.lower(), "Payment " + t]))
    moves.append(dict(d=pay, desc=random.choice(["TRANSFER FROM ", "DIRECT CREDIT "]) + i["cust"].upper(), ref=ref, inn=amt, out=0, m=None if kind == "noref" else t, k=kind))
moves.append(dict(d=max(i["due"] for i in hv) + timedelta(3), desc="DIRECT CREDIT HARBOUR VIEW HOTEL", ref=f"{hv[0]['no']} & {hv[1]['no'][4:]}", inn=r2(sum(i["amt"] + credits[i["no"]] for i in hv)), out=0, m=None, k="joint"))
twice = random.sample([b for b in bills if b["acc"] in ("Freight & delivery", "Cost of goods sold") and 3 < b["d"].month < 10], 2)
nobank = random.sample([b for b in bills if b["acc"] == "Marketing" and b["d"].month < 9], 2)
for b in bills:
    if b in nobank: continue
    lag = 0 if b["acc"] in ("Wages", "Bank charges") else random.randint(5, 28)
    row = dict(d=b["d"] + timedelta(lag), desc=("BANK FEE" if b["sup"] == "Bank" else "PAYMENT " + b["sup"].upper()), ref=random.choice([b["no"], b["no"].replace("-", " ")]), inn=0, out=b["amt"], m=b["no"], k="bill")
    moves.append(row)
    if b in twice: moves.append(dict(row, d=row["d"] + timedelta(9), k="twice"))
for m, d, t, a in [(3,12,"CARD 4471 ONLINE MARKETPLACE",186.40),(6,20,"CARD 4471 OFFICE CAFE",64.15),(9,3,"CARD 4471 ONLINE MARKETPLACE",329.00),(11,17,"DIRECT DEBIT INSURE4U",412.50)]:
    moves.append(dict(d=date(YEAR, m, d), desc=t, ref="", inn=0, out=a, m=None, k="nobill"))
moves = sorted([x for x in moves if x["d"].year == YEAR], key=lambda x: (x["d"], x["desc"], x["ref"], x["inn"], x["out"]))
bal = OPENING_BANK
for x in moves: bal = r2(bal + x["inn"] - x["out"]); x["bal"] = bal

# ---------- write messy files ----------
def fd(d): return random.choice([d.isoformat(), d.strftime("%d/%m/%Y"), d.strftime("%d %b %Y"), d.strftime("%d-%b-%y"), " " + d.strftime("%d/%m/%Y")])
def fa(a):
    if a < 0: return random.choice([f"({abs(a):,.2f})", f"-{abs(a):.2f}", f"-${abs(a):,.2f}"])
    return random.choice([f"{a:.2f}", f"{a:,.2f}", f"${a:,.2f}", f"{a:.2f} "])
def fn(n): return random.choice([n, n, n, n.upper(), n.lower(), f"  {n} ", n + " Ltd", n + " Ltd.", n.replace(" ", "  ", 1)])
def write(folder, name, head, rows):
    os.makedirs(folder, exist_ok=True)
    with open(os.path.join(folder, name), "w", newline="", encoding="utf-8") as f: w = csv.writer(f); w.writerow(head); w.writerows(rows)
dups = {"sales": 0, "expenses": 0, "bank": 0}
for m in range(1, 13):
    base, tag = (NEXT if m == HELD_BACK else SRC), f"{YEAR}-{m:02d}"
    s = sorted([x for x in sales if x["d"].month == m], key=lambda x: (x["d"], x["no"]))
    out = [[x["no"], fd(x["d"]), fn(x["cust"]), x["g"] if random.random() > .15 else x["g"].upper(), fa(x["amt"]), x["to"]] for x in s]
    if m > 1 and m != 12:
        p = random.sample([x for x in sales if x["d"].month == m-1], 2)      # late rows exported again
        out = [[x["no"], fd(x["d"]), fn(x["cust"]), x["g"], fa(x["amt"]), x["to"]] for x in p] + out; dups["sales"] += 2
    if m == 5: k = s[10]; out.append([k["no"], fd(k["d"]), fn(k["cust"]), k["g"], fa(r2(k["amt"] + 150)), k["to"]]); conflict = k["no"]
    if m == 7: out.append(["INV-99001", "31/02/2026", "Bluebird Bakery", "Packaging", "$480.00", ""])
    if m == 10: out.append(["", "", "", "", "", ""])
    write(os.path.join(base, "sales"), f"sales_{tag}.csv", ["Invoice No", "Invoice Date", "Customer", "Product Group", "Net Amount", "Applies To"], out)
    e = sorted([x for x in bills if x["d"].month == m], key=lambda x: (x["d"], x["no"]))
    out = [[x["no"], fd(x["d"]), x["sup"], x["cat"], fa(x["amt"])] for x in e]
    if m in (4, 9): out.insert(5, list(out[3])); dups["expenses"] += 1
    write(os.path.join(base, "expenses"), f"expenses_{tag}.csv", ["Bill No", "Bill Date", "Supplier", "Category", "Net Amount"], out)
    b = [x for x in moves if x["d"].month == m]
    out = [[x["d"].strftime("%d/%m/%Y"), x["desc"], x["ref"], f"{x['inn']:,.2f}" if x["inn"] else "", f"{x['out']:,.2f}" if x["out"] else "", f"{x['bal']:,.2f}"] for x in b]
    if m in (2, 6, 10):                                                        # statement overlaps by three lines
        out = [[x["d"].strftime("%d/%m/%Y"), x["desc"], x["ref"], f"{x['inn']:,.2f}" if x["inn"] else "", f"{x['out']:,.2f}" if x["out"] else "", f"{x['bal']:,.2f}"] for x in [y for y in moves if y["d"].month == m-1][-3:]] + out; dups["bank"] += 3
    write(os.path.join(base, "bank"), f"bank_{tag}.csv", ["Date", "Description", "Reference", "Money In", "Money Out", "Balance"], out)
write(os.path.join(SRC, "setup"), "customers.csv", ["Customer", "Terms Days"], [[c[0], c[1]] for c in CUSTOMERS])
write(os.path.join(SRC, "setup"), "category_map.csv", ["Export Category", "Account"], sorted({(c.strip().lower(), a) for a, l in RAWCAT.items() for c in l}))
ACC = list(RAWCAT)
avg = sum(c[2]*c[4]*1.025 for c in CUSTOMERS) / sum(c[2] for c in CUSTOMERS)
bud = {"Revenue": [round(56*s*avg*1.01, -2) for s in SEASON]}
bud["Cost of goods sold"] = [round(x*.555, -2) for x in bud["Revenue"]]; bud["Freight & delivery"] = [round(x*.055, -1) for x in bud["Revenue"]]
for a, v in [("Wages",21500),("Rent & utilities",5250),("Vehicles & travel",1600),("Marketing",1500),("Software & phones",700),("Repairs & maintenance",500),("Professional fees",450),("Bank charges",50)]: bud[a] = [v]*12
write(os.path.join(SRC, "setup"), "budget_2026.csv", ["Account"] + [f"{YEAR}-{m:02d}" for m in range(1, 13)], [[a] + v for a, v in bud.items()])

# ---------- answer key, worked out from the clean records only ----------
key = {}
for m in range(1, 13):
    end = date(YEAR, m, dm(m)); a = defaultdict(float)
    for s in sales:
        if s["d"].month == m: a["Revenue"] += s["amt"]
    for b in bills:
        if b["d"].month == m: a[b["acc"]] += b["amt"]
    rec, paid = defaultdict(float), defaultdict(float)
    for x in moves:
        if x["d"] <= end and x["m"]: (rec if x["inn"] else paid)[x["m"]] += x["inn"] or x["out"]
    cr = defaultdict(float)
    for s in sales:
        if s["to"] and s["d"] <= end: cr[s["to"]] += s["amt"]
    o = {i["no"]: (r2(i["amt"] + cr[i["no"]] - rec[i["no"]]), (end - i["due"]).days, i["cust"]) for i in invs if i["d"] <= end}
    od = defaultdict(float)
    for v, dd, c in o.values():
        if v > 0 and dd > 0: od[c] += v
    key[m] = dict(accounts={k: r2(v) for k, v in a.items()}, bank=r2(OPENING_BANK + sum(x["inn"] - x["out"] for x in moves if x["d"] <= end)),
        outstanding=r2(sum(v for v, _, _ in o.values() if v > 0)), overdue=r2(sum(od.values())), overdue_by_customer={k: r2(v) for k, v in od.items()},
        over90=r2(sum(v for v, dd, _ in o.values() if v > 0 and dd > 90)),
        unmatched_in=r2(sum(x["inn"] for x in moves if x["d"] <= end and x["inn"] and not x["m"])), unmatched_in_n=sum(1 for x in moves if x["d"] <= end and x["inn"] and not x["m"]),
        nobill=r2(sum(x["out"] for x in moves if x["d"] <= end and x["k"] == "nobill")), nobill_n=sum(1 for x in moves if x["d"] <= end and x["k"] == "nobill"),
        overpaid_bills={b["no"]: r2(paid[b["no"]] - b["amt"]) for b in bills if paid[b["no"]] - b["amt"] > .005},
        overpaid_invoices={k: -v[0] for k, v in o.items() if v[0] < -.005})
json.dump(dict(months=key, duplicates=dups, conflict=conflict, invoices=len(invs), credit_notes=len(sales)-len(invs), bills=len(bills)), open(os.path.join(OUT, "answer_key.json"), "w"), indent=1)
n = key[11]; r = n["accounts"]
print("Nov revenue", r["Revenue"], "costs", r2(sum(v for k, v in r.items() if k != "Revenue")), "| bank", n["bank"], "| outstanding", n["outstanding"], "overdue", n["overdue"], "over90", n["over90"])
print("by month net:", [r2(2*key[m]["accounts"]["Revenue"] - sum(key[m]["accounts"].values())) for m in key]); print("bank:", [key[m]["bank"] for m in key])
print("unmatched in", n["unmatched_in"], n["unmatched_in_n"], "| no bill", n["nobill"], n["nobill_n"], "| overpaid bills", n["overpaid_bills"], "| overpaid inv", n["overpaid_invoices"])
print("dups", dups, "conflict", conflict, "| top overdue", sorted(n["overdue_by_customer"].items(), key=lambda x: -x[1])[:4]); print("budget rev", bud["Revenue"])
