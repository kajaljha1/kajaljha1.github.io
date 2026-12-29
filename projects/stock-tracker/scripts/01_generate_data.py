"""Writes the fictional items, recipes, entries and weekly plan, plus an answer key worked out while simulating the shop.

    python 01_generate_data.py <project_folder>

The answer key comes from the simulation's own running stock, not from the workbook's formulas.
"""
import csv, json, math, random, sys
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

root = Path(sys.argv[1]); R = random.Random(31126)
START, TODAY, WEEK = date(2026, 11, 2), date(2026, 12, 16), date(2026, 12, 14)
# item: kind, unit, supplier, lead days, reorder level, fill up to, pack size, unit cost
BUY = {
    "Tomatoes": ("Ingredient", "kg", "Greenway Produce", 2, 60, 200, 10, 1.60),
    "Onions": ("Ingredient", "kg", "Greenway Produce", 2, 30, 110, 10, 0.90),
    "Apples": ("Ingredient", "kg", "Greenway Produce", 2, 30, 100, 10, 1.40),
    "Red Peppers": ("Ingredient", "kg", "Greenway Produce", 2, 30, 100, 5, 2.80),
    "Chillies": ("Ingredient", "kg", "Greenway Produce", 2, 6, 20, 1, 6.50),
    "Garlic": ("Ingredient", "kg", "Greenway Produce", 2, 4, 14, 1, 5.20),
    "Sugar": ("Ingredient", "kg", "Millbrook Dry Goods", 4, 60, 200, 25, 1.10),
    "Sea Salt": ("Ingredient", "kg", "Millbrook Dry Goods", 4, 6, 20, 5, 1.30),
    "Mustard Seed": ("Ingredient", "kg", "Millbrook Dry Goods", 4, 4, 14, 2, 4.80),
    "Smoked Paprika": ("Ingredient", "kg", "Millbrook Dry Goods", 4, 2, 8, 1, 11.50),
    "Cider Vinegar": ("Ingredient", "litre", "Orchard Vinegar Co", 5, 60, 200, 20, 1.75),
    "Olive Oil": ("Ingredient", "litre", "Orchard Vinegar Co", 5, 15, 60, 5, 7.20),
    "Jar 300 ml": ("Packaging", "each", "Clearline Glass", 7, 800, 2200, 100, 0.38),
    "Bottle 250 ml": ("Packaging", "each", "Clearline Glass", 7, 300, 1000, 100, 0.42),
    "Lid 63 mm": ("Packaging", "each", "Clearline Glass", 7, 1200, 3600, 200, 0.09),
    "Label": ("Packaging", "each", "Printwell Labels", 5, 700, 2400, 500, 0.06),
}
J, B = "Jar 300 ml", "Bottle 250 ml"
RECIPES = {  # amounts for one jar or bottle
    "Tomato Chutney": {"Tomatoes": .22, "Onions": .06, "Sugar": .05, "Cider Vinegar": .05, "Sea Salt": .003, J: 1},
    "Apple & Onion Chutney": {"Apples": .20, "Onions": .08, "Sugar": .06, "Cider Vinegar": .06, "Mustard Seed": .004, J: 1},
    "Red Pepper Relish": {"Red Peppers": .21, "Onions": .05, "Sugar": .04, "Cider Vinegar": .04, "Garlic": .005, J: 1},
    "Chilli Jam": {"Red Peppers": .12, "Chillies": .03, "Sugar": .14, "Cider Vinegar": .05, J: 1},
    "Wholegrain Mustard": {"Mustard Seed": .07, "Cider Vinegar": .11, "Sugar": .02, "Sea Salt": .005, J: 1},
    "Smoky Tomato Sauce": {"Tomatoes": .24, "Onions": .04, "Smoked Paprika": .004, "Garlic": .004, "Olive Oil": .015, B: 1},
    "Hot Chilli Sauce": {"Chillies": .05, "Tomatoes": .12, "Garlic": .006, "Cider Vinegar": .05, "Sea Salt": .004, B: 1},
    "Garlic Oil Dressing": {"Olive Oil": .12, "Cider Vinegar": .06, "Garlic": .010, "Sea Salt": .003, B: 1},
}
for r in RECIPES.values(): r["Lid 63 mm"] = 1; r["Label"] = 1
LEVEL = {"Tomato Chutney": (120, 320), "Apple & Onion Chutney": (90, 240), "Red Pepper Relish": (90, 240), "Chilli Jam": (120, 320), "Wholegrain Mustard": (70, 190), "Smoky Tomato Sauce": (110, 290), "Hot Chilli Sauce": (80, 220), "Garlic Oil Dressing": (60, 170)}
ITEMS = dict(BUY)
for p, (lo, hi) in LEVEL.items():
    ITEMS[p] = ("Product", "each", "", 0, lo, hi, 24, round(sum(q * BUY[i][7] for i, q in RECIPES[p].items()), 2))

stock, ordered, received = defaultdict(float), defaultdict(float), defaultdict(float)
log, due, no = [], [], {"PO": 201, "DN": 501, "B": 101, "SO": 1001}
use28, OUT28 = defaultdict(float), TODAY - timedelta(days=27)
def ref(k): no[k] += 1; return f"{k}-{no[k] - 1}"
def add(d, typ, item, q, rf, who):
    q = round(q, 3); log.append([d, typ, item, q, rf, who])
    if typ in ("Opening", "Receive", "Correct"): stock[item] += q
    if typ == "Receive": received[item] += q
    if typ == "Order": ordered[item] += q
    if typ in ("Send out", "Waste"): stock[item] -= q
    if typ == "Send out" and d >= OUT28: use28[item] += q
    if typ == "Make":
        stock[item] += q
        for i, per in RECIPES[item].items():
            stock[i] -= per * q
            if d >= OUT28: use28[i] += per * q
for i, v in ITEMS.items(): add(START, "Opening", i, round(v[5] * R.uniform(.72, .95) / v[6]) * v[6] if v[0] != "Product" else round(v[5] * R.uniform(.6, .9)), "Count", "Asha")
plan = [("Tomato Chutney", 144, 0), ("Chilli Jam", 120, 0), ("Smoky Tomato Sauce", 120, 1), ("Red Pepper Relish", 96, 2),
        ("Apple & Onion Chutney", 120, 3), ("Hot Chilli Sauce", 144, 3), ("Wholegrain Mustard", 120, 4), ("Garlic Oil Dressing", 96, 4)]
d = START
while d <= TODAY:
    if d.weekday() < 5:
        for x in [x for x in due if x[0] <= d]:
            due.remove(x); add(d, "Receive", x[1], x[2], ref("DN") if x[3] else f"DN-{no['DN'] - 1}", "Ben")
        if d < WEEK:                                      # normal weeks: make what is running low
            low = sorted((p for p in RECIPES if stock[p] <= LEVEL[p][0] * 1.35), key=lambda p: stock[p] / LEVEL[p][0])[:2]
            for p in low:
                q = math.ceil((LEVEL[p][1] - stock[p]) / 24) * 24
                while q > 0 and any(stock[i] < per * q for i, per in RECIPES[p].items()): q -= 24
                if q > 0: add(d, "Make", p, q, ref("B"), R.choice(["Asha", "Marek"]))
        else:                                             # plan week: lines due so far, one of them short
            for n, (p, q, day) in enumerate(plan):
                if WEEK + timedelta(days=day) == d and n != 3:
                    add(d, "Make", p, q if n != 2 else 96, f"W51-{n + 1}", "Marek")
        for p in R.sample(list(RECIPES), 5):
            q = min(R.choice([12, 18, 24, 36, 48, 60]), int(stock[p]))
            if q > 0: add(d, "Send out", p, q, ref("SO"), "Ben")
        if R.random() < .12:
            i = R.choice(["Tomatoes", "Apples", "Red Peppers", "Onions"]); add(d, "Waste", i, R.choice([1.5, 2, 3]), "Spoiled", "Asha")
        by = defaultdict(list)
        for i, v in BUY.items():
            if stock[i] + ordered[i] - received[i] <= v[4] and d < date(2026, 12, 15): by[v[2]].append(i)
        for s, items in by.items():
            po = ref("PO")
            for n, i in enumerate(items):
                v = BUY[i]; q = math.ceil(round((v[5] - stock[i] - ordered[i] + received[i]) / v[6], 9)) * v[6]
                add(d, "Order", i, q, po, "Asha"); due.append((d + timedelta(days=v[3] + R.choice([0, 0, 1])), i, q, n == 0))
    if d == date(2026, 11, 30): add(d, "Correct", "Label", -35, "Stock count", "Asha"); add(d, "Correct", "Sugar", 2.5, "Stock count", "Asha")
    d += timedelta(days=1)
clean = len(log)
# mistakes a real team makes: four must be left out of stock, one is a possible repeat (counted, but flagged)
bad = [[date(2026, 12, 8), "Receive", "Suger", 50, "DN-900", "Ben"], ["", "Send out", "Chilli Jam", 24, "SO-9001", "Ben"],
       [date(2026, 12, 10), "Waste", "Onions", -3, "Spoiled", "Asha"], [date(2026, 12, 15), "Make", "Label", 48, "B-900", "Marek"]]
rep = next(e for e in reversed(log) if e[1] == "Send out" and e[0] == date(2026, 12, 11)); stock[rep[2]] -= rep[3]; use28[rep[2]] += rep[3]
when = {"Suger": date(2026, 12, 8), "Chilli Jam": date(2026, 12, 9), "Onions": date(2026, 12, 10), "Label": date(2026, 12, 15)}
for e in bad: log.insert(max(k for k, x in enumerate(log) if x[0] and x[0] <= when[e[2]]) + 1, e)
log.insert(next(k for k, e in enumerate(log) if e is rep) + 1, list(rep))

made = {n: (0 if n > 3 or n == 3 else (96 if n == 2 else q)) for n, (p, q, _) in enumerate(plan)}
left = defaultdict(float)
for n, (p, q, _) in enumerate(plan): left[p] += q - made[n]
need = defaultdict(float)
for p, q in left.items():
    for i, per in RECIPES[p].items(): need[i] += per * q
key = {"today": str(TODAY), "entries": len(log), "clean_entries": clean, "left_out": 4, "possible_repeats": 1, "items": {}}
for i, v in ITEMS.items():
    key["items"][i] = {"on_hand": round(stock[i], 3), "on_order": round(ordered[i] - received[i], 3) if v[0] != "Product" else left[i], "used_28": round(use28[i], 3), "plan_need": round(need[i], 3), "plan_short": round(max(0, need[i] - stock[i]), 3), "value": round(max(0, stock[i]) * v[7], 2)}
    k = key["items"][i]; after = round(k["on_hand"] + k["on_order"] - k["plan_need"], 3)
    k["order_or_make"] = math.ceil(round((v[5] - after) / v[6], 6)) * v[6] if after <= v[4] else 0
data = root / "source_data"; data.mkdir(parents=True, exist_ok=True); (root / "tests").mkdir(exist_ok=True)
def out(name, head, rows):
    with open(data / name, "w", newline="", encoding="utf-8") as f: w = csv.writer(f); w.writerow(head); w.writerows(rows)
out("items.csv", ["Item", "Kind", "Unit", "Supplier", "Lead days", "Reorder level", "Fill up to", "Pack or batch size", "Unit cost"], [[i, *v] for i, v in ITEMS.items()])
out("recipes.csv", ["Product", "Ingredient", "Amount for one"], [[p, i, q] for p, r in RECIPES.items() for i, q in r.items()])
out("entries.csv", ["Date", "Type", "Item", "Quantity", "Reference", "By"], log)
out("plan.csv", ["Day", "Product", "Quantity", "Batch"], [[WEEK + timedelta(days=x), p, q, f"W51-{n + 1}"] for n, (p, q, x) in enumerate(plan)])
(root / "tests" / "answer_key.json").write_text(json.dumps(key, indent=1), encoding="utf-8")
print(f"{len(log)} entries, {len(ITEMS)} items, lowest clean stock {min(stock.values()):.2f}")
for i, k in key["items"].items(): print(f"{i:24}{k['on_hand']:>9.1f} level {ITEMS[i][4]:>4} coming {k['on_order']:>6.0f} need {k['plan_need']:>7.1f} short {k['plan_short']:>6.1f}")
