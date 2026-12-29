"""Joins overlapping PayMe screenshots into one clean list. Pure logic, no internet."""
import datetime, re
from collections import Counter, defaultdict


def _n(s):
    return re.sub(r"\W", "", (s or "").upper())


def _key(r):
    return (_n(r["who"]), round(r["amount"], 2))


def _valid(d):
    try:
        return datetime.date.fromisoformat(d).isoformat()
    except (TypeError, ValueError):
        return None


def whole(rows):
    """Puts payments that were split into two categories back together, as PayMe shows them."""
    out, seen = [], {}
    for t in rows:
        if not t.get("split"): out.append(t); continue
        if t["split"] in seen: seen[t["split"]]["amount"] = round(seen[t["split"]]["amount"] + t["amount"], 2)
        else: seen[t["split"]] = dict(t); out.append(seen[t["split"]])
    return out


def total(d):
    """Everything saved that moved the PayMe balance. Top-ups before the first site upload are inside the starting balance."""
    start = min((w["from"] for w in d.get("payme_windows", [])), default="9999")
    return round(sum(t["amount"] for t in d["payme"]) + sum(t["amount"] for t in d.get("payme_topups", []) if t["date"] >= start), 2)


def balance_check(d):
    """Latest balance seen on screen against the starting balance plus every saved row. None if there is nothing to compare."""
    a, seen = d.get("payme_anchor"), d.get("payme_balances", [])
    if not a or not seen: return None
    want = round(a["balance"] + total(d) - a["total"], 2)
    return {"screen": seen[-1]["balance"], "saved": want, "gap": round(seen[-1]["balance"] - want, 2), "date": seen[-1]["date"]}


def stitch(images, existing):
    """images: list of row lists, each newest first. existing: rows already saved.
    Returns (rows, warnings). Rows at the top of an image have no date heading; they all share one date,
    which is recovered from another image, or from saved data, that shows the same row."""
    imgs, warn = [], []
    for rows in images:
        out = []
        for r in rows:
            r = dict(r, date=_valid(r["date"]), amount=round(float(r["amount"]), 2))
            if r["fully_visible"] and r["amount"]:
                out.append(r)
        imgs.append(out)

    saved = [((_n(t["who"]), round(t["amount"], 2)), t["date"]) for t in whole(existing)]
    changed = True
    while changed:
        changed = False
        for i, rows in enumerate(imgs):
            block = []
            for r in rows:
                if r["date"]: break
                block.append(r)
            if not block:
                continue
            floor = rows[len(block)]["date"] if len(block) < len(rows) else "0000"
            votes = Counter()
            keys = {_key(r) for r in block}
            for j, other in enumerate(imgs):
                if j != i:
                    votes.update({r["date"] for r in other if r["date"] and _key(r) in keys and r["date"] > floor})
            if not votes:
                votes.update({d for k, d in saved if k in keys and d > floor})
            best = votes.most_common(2)
            if best and (len(best) == 1 or best[0][1] > best[1][1]):
                for r in block: r["date"] = best[0][0]
                changed = True

    lost = {}
    for rows in imgs:
        for r in rows:
            if not r["date"]:
                lost[_key(r)] = r
    known = {_key(r) for rows in imgs for r in rows if r["date"]}
    for k, r in lost.items():
        if k not in known:
            warn.append(f"No date visible for {r['who']} {r['amount']:+,.2f}, so it was NOT added. Upload a screenshot that shows its date heading.")

    # the same row in two images is an overlap; twice in ONE image is two real payments
    best = {}
    for rows in imgs:
        per = defaultdict(list)
        for r in rows:
            if r["date"]: per[(r["date"],) + _key(r)].append(r)
        for k, v in per.items():
            if len(v) > len(best.get(k, [])): best[k] = v
    merged = [r for v in best.values() for r in v]
    merged.sort(key=lambda r: r["date"], reverse=True)
    return merged, warn


def new_only(rows, existing):
    """Drops rows already saved. Saved names may have been edited, so same date + amount also counts as the same payment."""
    have = defaultdict(list)
    for t in whole(existing): have[(t["date"], round(t["amount"], 2))].append(_n(t["who"]))
    add, second = [], []
    for r in rows:
        k = (r["date"], r["amount"]); name = _n(r["who"])
        if name in have[k]: have[k].remove(name)
        else: second.append(r)
    for r in second:
        k = (r["date"], r["amount"])
        if have[k]: have[k].pop()
        else: add.append(r)
    return add
