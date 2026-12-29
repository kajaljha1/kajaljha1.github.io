"""Makes the fictional exports for Harbourline Document Services, and an answer key worked out before the mess is added.

    python 01_generate_data.py <project_folder>
"""
import csv, json, random, sys
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

root = Path(sys.argv[1]); src = root / "source_data"; R = random.Random(40417)
for d in (src, root / "tests"): d.mkdir(parents=True, exist_ok=True)
START, END = date(2026, 6, 1), date(2026, 11, 30)
HOLIDAYS = {date(2026, 8, 31): "Summer holiday", date(2026, 10, 12): "Autumn holiday"}
days = [START + timedelta(i) for i in range((END - START).days + 1)]
work = [d for d in days if d.weekday() < 5 and d not in HOLIDAYS]
index = {d: i for i, d in enumerate(work)}

# service: (share of work, price English, price Non-English, hours English); Non-English takes about twice as long
SERVICES = {"Contract summary": (.34, 24, 34, .80), "NDA check": (.27, 11, 16, .34), "Data extraction": (.25, 15, 22, .50), "Amendment filing": (.14, 9, 13, .26)}
ENGLISH, OTHER = ["Priya", "Callum", "Noor", "Mateo", "Hanna"], ["Lena", "Tomas"]      # only two people can read other languages
FAST, SLOW, SLOWER = [36, 44, 17, 2, 1], [6, 27, 43, 14, 7, 3], [3, 18, 40, 21, 12, 6]

requests, n = [], 10000
for d in work:
    autumn = d.month >= 10; volume = R.gauss(46, 5) * (1.12 if autumn else 1) * (1.15 if d.weekday() == 0 else 1)
    for _ in range(max(20, round(volume))):
        n += 1; other = R.random() < (.25 if autumn else .15); s = R.choices(list(SERVICES), [v[0] for v in SERVICES.values()])[0]
        lag = R.choices(range(6), (SLOWER if autumn else SLOW) if other else FAST + [0])[0]; i = index[d] + lag
        requests.append(dict(id=f"R{n}", received=d, completed=work[i] if i < len(work) else None, service=s, language="Non-English" if other else "English", lag=lag, units=R.choices([1, 2, 3, 4], [70, 18, 8, 4])[0]))

# who did it: the least busy person who can, so the two language specialists end up overloaded
load, time = defaultdict(float), defaultdict(float)
for r in sorted((r for r in requests if r["completed"]), key=lambda r: (r["completed"], r["id"])):
    r["person"] = min(OTHER if r["language"] != "English" else ENGLISH, key=lambda p: (load[p, r["completed"]], R.random()))
    h = SERVICES[r["service"]][3] * (2.05 if r["language"] != "English" else 1) * (1 + .55 * (r["units"] - 1)) * R.uniform(.8, 1.2)
    load[r["person"], r["completed"]] += h; time[r["completed"], r["person"], "Production", r["service"], r["language"]] += h
for d in work:
    for p in ENGLISH + OTHER:
        time[d, p, "Meetings", "", ""] += .5 if d.weekday() else 1
        down = R.uniform(1.2, 2.6) if date(2026, 10, 19) <= d <= date(2026, 10, 23) else (R.uniform(.3, 1) if R.random() < .12 else 0)
        if down: time[d, p, "System downtime", "", ""] += down
        used = sum(time.get((d, p, t, "", ""), 0) for t in ("Meetings", "System downtime")) + load[p, d]
        if used < 7.5: time[d, p, "Quality review" if R.random() < .6 else "Training", "", ""] += 7.5 - used
time = {k: round(v, 2) for k, v in time.items() if v >= .005}

# records with a problem that must be seen in the report
done = [r for r in requests if r["completed"]]
for r in R.sample([r for r in done if r["lag"] > 0], 6): r["swap"] = True                 # finished before it arrived
for r in R.sample([r for r in done if "swap" not in r and r["language"] == "English"], 9): r["service"] = "Board minutes"       # not on the price list

# ---- answer key
price = lambda r: SERVICES[r["service"]][2 if r["language"] != "English" else 1] * r["units"] if r["service"] in SERVICES else 0
def facts(rows, by=lambda r: r["received"].strftime("%Y-%m")):
    out = defaultdict(lambda: dict(received=0, done=0, on_time=0, days=0))
    for r in rows:
        o = out[by(r)]; o["received"] += 1
        if r["completed"] and "swap" not in r: o["done"] += 1; o["on_time"] += r["lag"] <= 2; o["days"] += r["lag"]
    return {k: out[k] for k in sorted(out)}
good = [r for r in requests if r["completed"] and "swap" not in r]
eom = {f"2026-{m:02}": max(d for d in days if d.month == m) for m in range(6, 12)}
prod = lambda f: round(sum(v for k, v in time.items() if k[2] == "Production" and f(k)), 2)
fee = lambda f: sum(price(r) for r in good if f(r))
key = dict(total=facts(requests, lambda r: "all")["all"], months=facts(requests), languages=facts(requests, lambda r: r["language"]), services=facts(requests, lambda r: r["service"] + "|" + r["language"]),
           open={k: sum(r["received"] <= e and "swap" not in r and (r["completed"] is None or r["completed"] > e) for r in requests) for k, e in eom.items()},
           completed={k: sum(r["completed"].strftime("%Y-%m") == k for r in good) for k in eom},
           fees={"all": fee(lambda r: True), **{x: fee(lambda r: r["language"] == x) for x in ("English", "Non-English")}},
           production={"all": prod(lambda k: True), **{x: prod(lambda k: k[4] == x) for x in ("English", "Non-English")}},
           people={p: dict(hours=round(sum(v for k, v in time.items() if k[1] == p), 2), production=prod(lambda k: k[1] == p), completed=sum(r["person"] == p for r in good), days=len(work)) for p in ENGLISH + OTHER},
           tasks={t: round(sum(v for k, v in time.items() if k[2] == t), 2) for t in sorted({k[2] for k in time})}, issues=dict(repeats=14, dates=6, price=9))
(root / "tests/answer_key.json").write_text(json.dumps(key, indent=1), encoding="utf-8", newline="\n")

# ---- the exports, with ordinary mess
rows = []
for r in requests:
    a, b = r["received"], r["completed"]
    if "swap" in r: a, b = b, a; a = r["received"]; b = a - timedelta(3)
    f = (lambda d: d.strftime("%d/%m/%Y")) if R.random() < .3 else (lambda d: d.isoformat())
    rows.append([r["id"], f(a), f(b) if b else "", R.choices([r["service"], r["service"].upper(), f" {r['service']} "], [90, 5, 5])[0], R.choices([r["language"], r["language"].lower(), r["language"].replace("-", " ")], [88, 6, 6])[0], r["units"], r.get("person", "")])
for x in R.sample(range(len(rows)), 14): rows.append(list(rows[x]))
R.shuffle(rows)
def save(name, head, body):
    with open(src / name, "w", newline="", encoding="utf-8") as f: csv.writer(f, lineterminator="\n").writerows([head, *body])
save("requests.csv", ["RequestID", "Received", "Completed", "Service", "Language", "Documents", "CompletedBy"], rows)
save("timesheet.csv", ["WorkDate", "Person", "Task", "Service", "Language", "Hours"], [[k[0].isoformat(), *k[1:], v] for k, v in sorted(time.items())])
save("price_list.csv", ["Service", "Language", "PricePerDocument"], [[s, l, v[i]] for s, v in SERVICES.items() for i, l in ((1, "English"), (2, "Non-English"))])
save("holidays.csv", ["Holiday", "Name"], [[d.isoformat(), t] for d, t in HOLIDAYS.items()])
t = key["total"]; print(len(rows), "requests;", len(time), "time rows; on time", round(t["on_time"] / t["done"], 4), "days", round(t["days"] / t["done"], 2))
for g in ("months", "languages"): print({k: (v["received"], round(v["on_time"] / v["done"], 3), round(v["days"] / v["done"], 2)) for k, v in key[g].items()})
print("open", key["open"], "\nfee/hour", {k: round(key["fees"][k] / key["production"][k], 1) for k in key["fees"]}, "\npeople", {p: (round(v["hours"] / v["days"], 2), round(v["production"] / v["hours"], 2)) for p, v in key["people"].items()}, key["tasks"])
