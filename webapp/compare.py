"""Reads every original statement again and compares each line with finance_data.json. Changes nothing.
Usage: python webapp/compare.py [finance_data.json] [Statements folder]
"""
import json, os, re, sys
from collections import Counter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from readers import ReadError, read_file, r2

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def words(s):
    return re.sub(r"[^A-Z0-9]", "", s.upper())


def ibkr_diffs(s, data):
    """Differences of half a cent or more. IBKR sometimes recalculates a past report by a tiny fraction."""
    bad = []
    iv = next((t for t in data["investments"] if t["month"] == s["key"]), {})
    for k, v in s["investment"].items():
        if k != "month" and abs(v - iv.get(k, 1e9)) > (1e-6 if k == "twr" else 0.005): bad.append(f"IBKR {s['key']}: {k} {v} vs {iv.get(k)}")
    hd = next((t["rows"] for t in data["holdings"] if t["month"] == s["key"]), [])
    x = {h["symbol"]: h for h in s["holdings"]["rows"]}; y = {h["symbol"]: h for h in hd}
    if set(x) != set(y): bad.append(f"IBKR {s['key']}: holdings differ {sorted(set(x) ^ set(y))}")
    for sym in sorted(set(x) & set(y)):
        for k in ("qty", "cost_basis", "close", "month_pl", "desc"):
            p, q = x[sym][k], y[sym].get(k)
            if (p != q) if k == "desc" else (q is None or abs(p - q) > (0.005 if k == "month_pl" else 1e-4)): bad.append(f"IBKR {s['key']}: {sym} {k} {p} vs {q}")
    return bad


def compare(data, folder):
    bad, info, seen = [], [], set()
    for base, _, files in sorted(os.walk(folder)):
        for fn in sorted(files):
            if not fn.lower().endswith((".pdf", ".csv", ".xml")):
                continue
            try:
                s = read_file(os.path.join(base, fn))
            except ReadError as e:
                bad.append(f"{fn}: {e}"); continue
            tag = (s["kind"], s["key"])
            if tag in seen:
                info.append(f"{tag[0].upper()} {tag[1]}: second copy ({fn}), ignored"); continue
            seen.add(tag); n = len(bad)
            if s["kind"] in ("boc", "hangseng"):
                name = {"boc": "BOC Visa", "hangseng": "Hang Seng"}[s["kind"]]
                led = [t for t in data["card"] if t["statement"] == s["key"] and t.get("card", "BOC Visa") == name]
                a = Counter((r["date"], r2(r["amount"])) for r in s["rows"]); b = Counter((t["date"], r2(t["amount"])) for t in led)
                bad += [f"{name} {s['key']}: only in statement {k}" for k in (a - b)] + [f"{name} {s['key']}: only in data {k}" for k in (b - a)]
                for r in s["rows"]:                       # the text must agree too, not just date and amount
                    c = [t for t in led if t["date"] == r["date"] and r2(t["amount"]) == r2(r["amount"])]
                    if c and not any(words(t["desc"])[:6] == words(r["desc"])[:6] for t in c):
                        bad.append(f"{name} {s['key']}: {r['desc']} is called {c[0]['desc']} in the data")
                st = next((t for t in data["card_statements"] if t["statement"] == s["key"] and t.get("card", "BOC Visa") == name), {})
                if (st.get("new_charges"), st.get("rebates")) != (s["new_charges"], s["rebates"]):
                    bad.append(f"{name} {s['key']}: totals {s['new_charges']}/{s['rebates']} vs {st}")
                size = len(s["rows"])
            elif s["kind"] == "hsbc":
                led = [t for t in data["bank"] if t["statement"] == s["key"]]
                net = lambda t: r2((t.get("deposit") or 0) - (t.get("withdrawal") or 0))
                # a line can be split by hand into several categories, so compare per reference number and date
                ref = lambda x: (re.findall(r"[A-Z]*\d[A-Z0-9]{5,}|\b\d{6}\b", x) or [words(x)[:9]])[0]
                a, b = Counter(), Counter()
                for r in s["rows"]: a[(r["date"], ref(r["desc"]))] += net(r)
                for t in led: b[(t["date"], ref(t["desc"]))] += net(t)
                for k in sorted(set(a) | set(b)):
                    if k not in a or k not in b or abs(a[k] - b[k]) > 0.005:
                        bad.append(f"HSBC {s['key']}: {k} statement {a.get(k)} vs data {b.get(k)}")
                st = next((t for t in data["bank_statements"] if t["statement"] == s["key"]), {})
                if (st.get("opening"), st.get("closing")) != (s["opening"], s["closing"]):
                    bad.append(f"HSBC {s['key']}: balances differ from {st}")
                nw = next((t for t in data["networth"] if t["month"] == s["networth"]["month"]), {})
                if any(abs(nw.get(k, 0) - s["networth"][k]) > 0.005 for k in ("hkd", "fcy", "mpf")):
                    bad.append(f"HSBC {s['key']}: net worth {s['networth']} vs {nw}")
                size = len(s["rows"])
            else:
                bad += ibkr_diffs(s, data)
                size = len(s["holdings"]["rows"])
            info.append(f"{s['kind'].upper()} {s['key']}: {size} lines, {'MATCH' if len(bad) == n else 'DIFFERENT'}. {s['check']}")
    want = {("hangseng" if t.get("card") == "Hang Seng" else "boc", t["statement"]) for t in data["card_statements"]} | {("hsbc", t["statement"]) for t in data["bank_statements"]} | {("ibkr", t["month"]) for t in data["investments"]}
    bad += [f"{k[0].upper()} {k[1]}: in the data but no original file was found" for k in sorted(want - seen)]
    return info, bad


if __name__ == "__main__":
    dp = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, "_pipeline", "finance_data.json")
    fo = sys.argv[2] if len(sys.argv) > 2 else os.path.join(ROOT, "Statements")
    info, bad = compare(json.load(open(dp, encoding="utf-8")), fo)
    print("\n".join(info)); print("\nDIFFERENCES:", len(bad)); print("\n".join(bad))
    sys.exit(1 if bad else 0)
