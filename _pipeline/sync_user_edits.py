"""Copies anything the user typed into Finance.xlsx back into finance_data.json, so a rebuild keeps it.
Usage: python sync_user_edits.py Finance.xlsx finance_data.json
Picks up: tab order, reinvest targets, category budget targets, the Octopus split, the dashboard month, new or re-categorised PayMe rows,
and category changes on the Transactions and Bank sheets. Prints every change it makes.
"""
import json, sys, datetime, re
from collections import Counter
from openpyxl import load_workbook

xlsx, jpath = sys.argv[1], sys.argv[2]
wb = load_workbook(xlsx)                      # formulas, not cached values
data = json.load(open(jpath, encoding="utf-8"))
log = []

def iso(v):
    if isinstance(v, datetime.datetime): return v.date().isoformat()
    if isinstance(v, datetime.date): return v.isoformat()
    return None
def num(v): return isinstance(v, (int, float)) and not isinstance(v, bool)

# Reinvest targets (sheet "Reinvest"; older workbooks kept them on "Budget" with a save target in D)
rs = wb["Reinvest"] if "Reinvest" in wb.sheetnames else wb["Budget"]
tg = data.setdefault("budget_targets", {})
for r in range(5, rs.max_row + 1):
    m = rs[f"A{r}"].value
    if not isinstance(m, str) or len(m) != 7: continue
    v = rs[f"C{r}"].value
    old = tg.get(m, {}).get("reinvest")
    if num(v) and v != old:
        log.append(f"Reinvest target {m}: {old} -> {v}"); tg[m] = {"reinvest": v}
    elif not num(v) and old is not None:
        log.append(f"Reinvest target {m}: {old} -> cleared"); tg.pop(m, None)

# Category targets (sheet "Budget": rows 6-9, column A = month it applies from, one column per category)
if "Budget" in wb.sheetnames and wb["Budget"]["A5"].value == "Applies from":
    bg = wb["Budget"]
    cats = {}
    for c in range(2, bg.max_column + 1):
        h = bg.cell(row=5, column=c).value
        if isinstance(h, str) and ("\n" in h or " " in h): cats[c] = h.split("\n", 1)[1] if "\n" in h else h.split(" ", 1)[1]
    periods = []
    for r in range(6, 6 + 20):
        f = bg[f"A{r}"].value
        if isinstance(f, (datetime.date, datetime.datetime)): f = f.strftime("%Y-%m")
        if not (isinstance(f, str) and re.fullmatch(r"\d{4}-\d{2}", f.strip())): break   # target rows end at the first non-month cell
        tg_ = {cat: bg.cell(row=r, column=c).value for c, cat in cats.items() if num(bg.cell(row=r, column=c).value)}
        periods.append({"from": f.strip(), "targets": tg_})
    periods.sort(key=lambda p: p["from"])
    if periods != sorted(data.get("target_periods", []), key=lambda p: p["from"]):
        log.append(f"Category targets: {data.get('target_periods')} -> {periods}"); data["target_periods"] = periods

# Octopus split + selected month
v = wb["Rules"]["B4"].value
if num(v) and abs(v - data.get("octopus_commute_share", 0.3)) > 1e-9:
    log.append(f"Octopus commute share {data.get('octopus_commute_share')} -> {v}"); data["octopus_commute_share"] = v
v = wb["Dashboard"]["L2"].value
if isinstance(v, str) and v != data.get("selected_month"):
    log.append(f"Dashboard month {data.get('selected_month')} -> {v}"); data["selected_month"] = v

# PayMe rows
pm = wb["PayMe"]
def pdesc(t): return f'{t["who"]} ({t["memo"]})' if t.get("memo") else t["who"]
pool = {}
for t in data["payme"]: pool.setdefault((t["date"], round(t["amount"], 2), pdesc(t)), []).append(t)
seen = Counter()
for r in range(6, pm.max_row + 1):
    d, amt = iso(pm[f"A{r}"].value), pm[f"D{r}"].value
    if d is None or not num(amt): continue
    desc = str(pm[f"C{r}"].value or "").strip(); cat = pm[f"E{r}"].value; note = pm[f"F{r}"].value or ""
    key = (d, round(amt, 2), desc); k = seen[key]; seen[key] += 1
    if key in pool and k < len(pool[key]):
        t = pool[key][k]
        if (t.get("category") or None) != (cat or None):
            log.append(f"PayMe {d} {desc} {amt}: category {t.get('category')} -> {cat}"); t["category"] = cat
        if (t.get("note") or "") != note: t["note"] = note
    else:
        data["payme"].append({"date": d, "who": desc, "memo": "", "amount": amt, "category": cat, "note": note})
        log.append(f"PayMe new row: {d} {desc} {amt} [{cat}]")
for key, lst in pool.items():
    if seen[key] < len(lst): log.append(f"NOTE PayMe row is in the data file but no longer on the sheet (kept): {key}")

# Category edits on Transactions (non-Octopus rows) and Bank
tx = wb["Transactions"]; cidx = {}
for t in data["card"]:
    if not t.get("octopus"): cidx.setdefault((t["date"], t["desc"], round(t["amount"], 2)), []).append(t)
seen = Counter()
for r in range(2, tx.max_row + 1):
    d, amt = iso(tx[f"A{r}"].value), tx[f"F{r}"].value
    if d is None or not num(amt): continue
    key = (d, tx[f"E{r}"].value, round(amt, 2)); k = seen[key]; seen[key] += 1
    if key in cidx and k < len(cidx[key]):
        t = cidx[key][k]; cat = tx[f"G{r}"].value
        if t.get("category") != cat:
            log.append(f"Card {d} {key[1]} {amt}: category {t.get('category')} -> {cat}"); t["category"] = cat
bk = wb["Bank"]; bidx = {}
for t in data["bank"]: bidx.setdefault((t["date"], t["desc"]), []).append(t)
seen = Counter()
for r in range(2, bk.max_row + 1):
    d = iso(bk[f"A{r}"].value)
    if d is None: continue
    key = (d, bk[f"D{r}"].value); k = seen[key]; seen[key] += 1
    if key in bidx and k < len(bidx[key]):
        t = bidx[key][k]; typ, cat = bk[f"G{r}"].value, bk[f"H{r}"].value
        if t.get("type") != typ or (t.get("category") or None) != (cat or None):
            log.append(f"Bank {d} {key[1]}: {t.get('type')}/{t.get('category')} -> {typ}/{cat}"); t["type"] = typ; t["category"] = cat

# Tab order (kept on every rebuild)
order = [s for s in wb.sheetnames]
if order != data.get("sheet_order"):
    log.append(f"Tab order -> {order}"); data["sheet_order"] = order

extra = [s for s in wb.sheetnames if s not in ("Dashboard", "Transactions", "Bank", "PayMe", "Budget", "Food", "Reinvest", "NetWorth", "Investments", "Holdings", "Reconciliation", "Rules", "Engine")]
for s in extra: log.append(f"NOTE extra sheet '{s}' ({wb[s].dimensions}) is not part of the build and will be dropped on rebuild. Check it is empty.")

json.dump(data, open(jpath, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("\n".join(log) if log else "no user edits found")
