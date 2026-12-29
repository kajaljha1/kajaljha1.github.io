"""Tests the tracker. The figures are worked out again here in Python from the typed cells only, then compared with the sheet.

    python 04_test_workbook.py write <Stock_Tracker.xlsx> <scenarios.json>     makes the list of test edits
    python 04_test_workbook.py check <xlsx> [<xlsx> ...] [--key answer_key.json]
"""
import json, math, sys, warnings
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path
from openpyxl import load_workbook
warnings.filterwarnings("ignore")
BLANK = (None, "")
def grid(w, r1, r2, cols): return [(r, [w.cell(r, c).value for c in range(1, cols + 1)]) for r in range(r1, r2 + 1)]

def model(wb):
    """What the answers should be, using only the cells a person types in."""
    today = wb["Start"]["B5"].value.replace(hour=0, minute=0, second=0)
    items = {v[0]: v for _, v in grid(wb["Items"], 6, 65, 9) if v[0] not in BLANK}
    rec = defaultdict(dict)
    for _, v in grid(wb["Recipes"], 6, 125, 3):
        if v[0] not in BLANK: rec[v[0]][v[1]] = v[2]
    m = {k: defaultdict(float) for k in ("hand", "order", "recv", "u28", "need", "left", "batch")}; state, seen = {}, set()
    for r, v in grid(wb["Entries"], 6, 1505, 6):
        d, t, i, q, ref, _ = v
        if all(x in BLANK for x in v): continue
        ok = isinstance(d, datetime) and d <= today and t in ("Opening", "Order", "Receive", "Make", "Send out", "Waste", "Correct") and i in items and isinstance(q, (int, float)) and q != 0 and (q > 0 or t in ("Order", "Correct")) and (t != "Make" or i in rec)
        k = (d, t, i, q, ref); state[r] = "Fix" if not ok else "Check" if ref not in BLANK and k in seen else "OK"; seen.add(k)
        if not ok: continue
        new = today - timedelta(days=28) < d
        if t in ("Opening", "Receive", "Make", "Correct"): m["hand"][i] += q
        if t in ("Send out", "Waste"): m["hand"][i] -= q
        if t == "Order": m["order"][i] += q
        if t == "Receive": m["recv"][i] += q
        if t == "Send out" and new: m["u28"][i] += q
        if t == "Make":
            m["batch"][(ref, i)] += q
            for g, a in rec[i].items(): m["hand"][g] -= a * q; m["u28"][g] += a * q if new else 0
    lines, run = [], defaultdict(float)
    for r, v in grid(wb["Plan"], 7, 20, 4):
        if v[1] in BLANK or v[2] in BLANK: continue
        made = m["batch"][(v[3], v[1])]; left = max(0, v[2] - made); m["left"][v[1]] += left
        for g, a in rec[v[1]].items(): m["need"][g] += a * left; run[g] += a * left
        lines.append((r, v[1], v[3], made, left, "" if left == 0 else "Short" if any(round(run[g], 3) > round(m["hand"][g], 3) for g in rec[v[1]]) else "Enough"))
    out = {}
    for i, v in items.items():
        h, prod = round(m["hand"][i], 3), v[1] == "Product"; way = m["left"][i] if prod else max(0, round(m["order"][i] - m["recv"][i], 3)); need = round(m["need"][i], 3); after = round(h + way - need, 3)
        st = "Below zero" if h < 0 else ("Make more" if prod else "Order now") if after <= v[5] else ("In the plan" if prod else "On the way") if h <= v[5] or need > h else "OK"
        out[i] = {"G": h, "H": way, "I": need, "J": after, "L": st, "M": math.ceil(round((v[6] - after) / v[7], 6)) * v[7] if after <= v[5] else 0, "N": max(0, round(need - h, 3)), "P": max(0, h) * v[8]}
        out[i]["M"] = max(0, out[i]["M"]); u = m["u28"][i]; out[i]["O"] = "" if u <= 0 else max(0, math.floor(h / (u / 28) + .5))
    return items, rec, out, state, lines

def check(path, key=None):
    wb = load_workbook(path, data_only=True); items, rec, want, state, lines = model(wb); n = bad = 0
    def eq(what, a, b):
        nonlocal n, bad; n += 1
        same = abs((a or 0) - (b or 0)) < .006 if isinstance(a, (int, float)) and isinstance(b, (int, float)) else (a or "") == (b or "")
        if not same: bad += 1; print(f"  {path.stem}: {what}: sheet {a!r}, expected {b!r}") if bad < 9 else None
    S = wb["Stock"]; row = {S.cell(r, 1).value: r for r in range(6, 66) if S.cell(r, 1).value}
    eq("items on Stock", len(row), len(items))
    for i, w in want.items():
        for c, v in w.items(): eq(f"Stock {i} {S[c + '5'].value}", S[f"{c}{row[i]}"].value, v)
    for r, s in state.items(): eq(f"Entries row {r}", str(wb["Entries"].cell(r, 8).value).split(":")[0], s)
    P = wb["Plan"]
    for r, p, b, made, left, mat in lines: eq(f"Plan {b} made", P.cell(r, 5).value, made); eq(f"Plan {b} left", P.cell(r, 6).value, left); eq(f"Plan {b} materials", str(P.cell(r, 8).value or "")[:5], mat[:5])
    needs = {P.cell(r, 2).value: P.cell(r, 3).value for r in range(25, 55) if P.cell(r, 2).value}; eq("plan materials list", {k: round(v, 3) for k, v in needs.items()}, {i: w["I"] for i, w in want.items() if w["I"] > 0})
    O = wb["Order"]; s = O["B4"].value; got = {O.cell(r, 1).value: O.cell(r, 2).value for r in range(9, 29) if O.cell(r, 1).value}; exp = {i: want[i]["M"] for i, v in items.items() if v[3] == s and v[1] != "Product" and want[i]["M"] > 0}
    eq(f"Order for {s}", got, exp); eq("Order total", O["E29"].value, sum(q * items[i][8] for i, q in exp.items()))
    for r in range(9, 24):
        if O.cell(r, 7).value: eq(f"Supplier cost {O.cell(r, 7).value}", O.cell(r, 9).value, sum(want[i]["M"] * v[8] for i, v in items.items() if v[3] == O.cell(r, 7).value and v[1] != "Product"))
    B = wb["Batch_Sheet"]; ln = next((x for x in lines if x[2] == B["B4"].value), None)
    if ln: eq("Batch sheet", {B.cell(r, 1).value: round(B.cell(r, 2).value, 3) for r in range(10, 25) if B.cell(r, 1).value}, {g: round(a * ln[4], 3) for g, a in rec[ln[1]].items()})
    H = wb["Home"]; vals = [w["L"] for w in want.values()]; fix = sum(s != "OK" for s in state.values())
    for c, v in (("A5", vals.count("Order now")), ("B5", sum(x[4] > 0 for x in lines)), ("C5", sum(w["N"] > 0 for w in want.values())), ("D5", fix), ("E5", sum(w["P"] for w in want.values()))): eq(f"Home {H[c[0] + '4'].value}", H[c].value, v)
    C = {wb["Checks"].cell(r, 1).value: wb["Checks"].cell(r, 6).value for r in range(6, 16)}
    eq("check 1", C[1], "OK"); eq("check 2", C[2], "Look" if "Fix" in state.values() else "OK"); eq("check 3", C[3], "Look" if "Check" in state.values() else "OK"); eq("check 4", C[4], "OK"); eq("check 5", C[5], "Look" if any(w["G"] < 0 for w in want.values()) else "OK")
    eq("cells with an error", sum(isinstance(c.value, str) and c.value.startswith("#") for w in wb for x in w.iter_rows() for c in x), 0)
    if key:
        for i, k in key["items"].items():
            for a, c in (("on_hand", "G"), ("on_order", "H"), ("plan_need", "I"), ("order_or_make", "M"), ("plan_short", "N"), ("value", "P")): eq(f"answer key {i} {a}", round(S[f"{c}{row[i]}"].value, 2), round(k[a], 2))
        eq("answer key left out", sum(s == "Fix" for s in state.values()), key["left_out"]); eq("answer key repeats", sum(s == "Check" for s in state.values()), key["possible_repeats"]); eq("answer key entries", len(state), key["entries"])
    print(f"{path.stem}: {n - bad} of {n} figures match | checks to look at: {[k for k, v in C.items() if v != 'OK'] or 'none'}"); return n, bad

def scenarios(book):
    wb = load_workbook(book); w = wb["Entries"]; nxt = max(r for r in range(6, 1506) if any(w.cell(r, c).value not in BLANK for c in range(1, 7))) + 1
    def entry(r, d, t, i, q, ref=None): return [dict(sheet="Entries", cell=f"{c}{r}", value=v, **({"date": True} if c == "A" and v else {})) for c, v in zip("ABCDE", (d, t, i, q, ref))]
    row = {w.cell(r, 3).value: r for r in range(6, nxt) if w.cell(r, 5).value in ("DN-900", "SO-9001", "B-900") or w.cell(r, 4).value == -3}; T = "2026-12-16"
    fixed = [dict(sheet="Entries", cell=f"C{row['Suger']}", value="Sugar"), dict(sheet="Entries", cell=f"A{row['Chilli Jam']}", value="2026-12-09", date=True), dict(sheet="Entries", cell=f"D{row['Onions']}", value=3), dict(sheet="Entries", cell=f"C{row['Label']}", value="Chilli Jam")]
    s = [dict(name="make_a_batch", edits=entry(nxt, T, "Make", "Red Pepper Relish", 96, "W51-4") + [dict(sheet="Batch_Sheet", cell="B4", value="W51-7")]),
         dict(name="mistakes_fixed", edits=fixed + [dict(sheet="Order", cell="B4", value="Millbrook Dry Goods")]),
         dict(name="new_mistakes", edits=entry(nxt, "2027-01-20", "Make", "Chilli Jam", 24) + entry(nxt + 1, T, "Sold", "Chilli Jam", 24) + entry(nxt + 2, T, "Send out", "Chilli Jam", "ten") + entry(nxt + 3, T, "Waste", None, 2) + entry(nxt + 4, T, "Send out", "Chilli Jam", 0)),
         dict(name="sold_too_much", edits=entry(nxt, T, "Send out", "Hot Chilli Sauce", 90, "SO-2000") + entry(nxt + 1, T, "Waste", "Bottle 250 ml", 230, "Broken")),
         dict(name="order_and_deliver", edits=entry(nxt, T, "Order", "Bottle 250 ml", 1100, "PO-300") + entry(nxt + 1, T, "Receive", "Label", 2000, "DN-600") + entry(nxt + 2, T, "Order", "Mustard Seed", 20, "PO-301") + entry(nxt + 3, T, "Order", "Mustard Seed", -20, "PO-301") + [dict(sheet="Order", cell="B4", value="Clearline Glass")]),
         dict(name="new_product", edits=[dict(sheet="Items", cell=f"{c}30", value=v) for c, v in zip("ABCDEFGHI", ("Plum Sauce", "Product", "each", None, 0, 50, 150, 24, 1.5))] + [dict(sheet="Items", cell=f"{c}31", value=v) for c, v in zip("ABCDEFGHI", ("Plums", "Ingredient", "kg", "Greenway Produce", 2, 20, 80, 10, 2.2))] + [dict(sheet="Recipes", cell=f"{c}{r}", value=v) for r, z in ((60, ("Plum Sauce", "Plums", .3)), (61, ("Plum Sauce", "Bottle 250 ml", 1))) for c, v in zip("ABC", z)] + entry(nxt, T, "Opening", "Plums", 60, "Count") + entry(nxt + 1, T, "Make", "Plum Sauce", 72, "B-500") + [dict(sheet="Plan", cell=f"{c}15", value=v, **({"date": True} if c == "A" else {})) for c, v in zip("ABCD", ("2026-12-18", "Plum Sauce", 120, "W51-9"))]),
         dict(name="next_week", edits=[dict(sheet="Start", cell="B6", value="2026-12-23", date=True)]),
         dict(name="full_sheet", edits=[e for r in range(nxt, 1506) for e in entry(r, T, "Send out", "Tomato Chutney", .1)[:4]])]
    return s

if __name__ == "__main__":
    if sys.argv[1] == "write": Path(sys.argv[3]).write_text(json.dumps(scenarios(sys.argv[2])), encoding="utf-8"); print("Test edits written")
    else:
        a = sys.argv[2:]; key = json.loads(Path(a[a.index("--key") + 1]).read_text(encoding="utf-8")) if "--key" in a else None; a = a[:a.index("--key")] if key else a
        t = [check(Path(x), key) for x in a]; print(f"TOTAL {sum(n - b for n, b in t)} of {sum(n for n, _ in t)} figures match"); sys.exit(any(b for _, b in t))
