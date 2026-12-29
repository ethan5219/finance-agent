"""Accuracy test: reads the PayMe screenshots you already have and compares them with the rows already saved. Changes nothing."""
import json, os, sys
from collections import Counter
from concurrent.futures import ThreadPoolExecutor

HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
import ai, payme

ROOT = os.environ.get("FINANCE_ROOT") or os.path.dirname(HERE)


def main():
    key = ai.get_key(ROOT)
    if not key: sys.exit("No key found. Paste it into api-key.txt first.")
    with open(os.path.join(ROOT, "_pipeline", "finance_data.json"), encoding="utf-8") as f: data = json.load(f)
    paths = sorted(os.path.join(b, f) for b, _, fs in os.walk(os.path.join(ROOT, "Statements", "PayMe screenshots")) for f in fs if f.lower().endswith((".jpg", ".jpeg", ".png", ".webp")))
    data["payme"] = payme.whole(data["payme"])             # split payments count as the one payment PayMe shows
    print(f"Reading {len(paths)} screenshots with {ai.provider(key)}. This can take a few minutes.\n")

    def one(p):
        try: return ai.read_payme(key, p)["rows"]
        except ai.AIError as e: return e
    good, failed = [], 0
    with ThreadPoolExecutor(4) as ex:
        for p, r in zip(paths, ex.map(one, paths)):
            if isinstance(r, Exception): failed += 1; print(f"  FAILED {os.path.basename(p)}: {r}")
            else: good.append(r); print(f"  ok     {os.path.basename(p)}: {len(r)} rows")
    rows, warn = payme.stitch(good, [])                       # saved data is not used as a hint, so the test is fair
    rows = [r for r in rows if r["kind"] != "topup"]
    if not rows: sys.exit("\nNo rows could be read, so there is nothing to compare.")
    start, lo, hi = min(t["date"] for t in data["payme"]), min(r["date"] for r in rows), max(r["date"] for r in rows)
    a = Counter((r["date"], r["amount"]) for r in rows if r["date"] >= start)
    b = Counter((t["date"], round(float(t["amount"]), 2)) for t in data["payme"] if lo <= t["date"] <= hi)
    names = {(r["date"], r["amount"]): r["who"] for r in rows}; names.update({(t["date"], round(float(t["amount"]), 2)): t["who"] for t in data["payme"]})
    same = sum((a & b).values())
    print(f"\nRESULT: {same} of {sum(b.values())} saved payments were read with the right date and amount.")
    for title, d in (("Saved before, but not read this time", b - a), ("Read this time, but not in your saved data", a - b)):
        if d: print(f"\n{title}:")
        for k, n in sorted(d.items()): print(f"  {k[0]}  {k[1]:+,.2f}  {names[k]}" + (f"  x{n}" if n > 1 else ""))
    for w in warn: print("  " + w)
    if failed: print(f"\n{failed} screenshot(s) could not be read, so differences above may come from those.")


if __name__ == "__main__":
    main()
