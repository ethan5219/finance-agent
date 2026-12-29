"""Turns the written rules in finance_data.json into decisions. No names or amounts live in this file; they stay in the data.

Every decision is (values, sure, why). sure=False means the row is highlighted and waits on the review list.
"""
import re

CATS = ["Food", "Commute", "Gym", "Clothing", "Personal care", "Shopping", "Entertainment", "Travel",
        "Learning & Improvement", "Subscriptions", "Cash", "Fees", "Rebates & Refunds", "Other"]
ASK_PAYME = 150            # a PayMe payment this large with no real description is worth a look


def flat(s):
    """Upper case, punctuation removed, so 'CHAN, X' and 'CHAN X' are the same."""
    return re.sub(r"\s+", " ", re.sub(r"[^\w/&.+]", " ", (s or "").upper())).strip()


def _keywords(text):
    text = re.sub(r"\([^)]*\)", "", text)
    return [k for k in (flat(p) for p in text.split(" / ")) if len(k) >= 2]


def _split(data):
    card, bank, payme = [], [], []
    for r in data["rules"]:
        key, cat, note = r[0], r[1], (r[2] if len(r) > 2 else "") or ""
        if key.lower().startswith("payme:"):
            payme += [(k, cat, note) for k in _keywords(key[6:])]
        elif ":" in key or key.lower().startswith("fps to"):
            continue                                                 # written for a person to read, not a keyword
        elif cat.startswith("(") or note.lower().startswith("bank:"):
            bank += [(k, cat, note) for k in _keywords(key)]
        elif cat in CATS:
            card += [(k, cat, note) for k in _keywords(key)]
    return card, bank, payme


def _hit(rules, text):
    t = flat(text)
    hits = [r for r in rules if re.search(r"(?<![A-Z0-9])" + re.escape(r[0]) + (r"(?![A-Z0-9])" if len(r[0]) < 3 else ""), t)]   # very short ones must be a whole word
    return max(hits, key=lambda r: len(r[0])) if hits else None


def card(row, data):
    desc, amt = row["desc"], row["amount"]
    if desc == "OCTOPUS AUTO ADDING VALUE":
        return {"octopus": True}, True, ""
    if re.search(r"FEE-OVERSEAS|SWITCHING FEE|LATE CHARGE|FINANCE CHARGE|ANNUAL FEE", desc.upper()):
        return {"category": "Fees"}, True, ""
    hit = _hit(_split(data)[0], desc)
    if hit:
        rng = data.get("rule_amounts", {}).get(hit[0])
        if rng and not (rng[0] <= abs(amt) <= rng[1]):
            return {"category": "Other"}, False, f"This merchant is normally {hit[1]} at HKD {rng[0]:g} to {rng[1]:g}. This amount is different."
        v = {"category": hit[1]}
        if hit[1] == "Subscriptions" and hit[2]:
            v["note"] = hit[2]
        return v, True, ""
    if amt < 0:
        return {"category": "Rebates & Refunds"}, False, "A credit from a merchant with no rule yet."
    return {"category": "Other"}, False, "New merchant."


def bank(row, data):
    desc, dep = row["desc"], row["deposit"] is not None
    t = flat(desc)
    if t.startswith("TO PAYME"):
        return {"type": "Transfer", "category": None, "note": "PayMe top-up. The spending itself goes on the PayMe sheet."}, True, ""
    if "INTERACTIVE BROKERS" in t:
        return {"type": "Transfer", "category": None, "note": "Money moved to or from IBKR. Not spending."}, True, ""
    if "HANG SENG" in t and not dep:
        known = any(abs(c.get("balance", -1) - row["withdrawal"]) < 0.005 for c in data["card_statements"])
        note = "Credit card repayment. Already counted line by line on Transactions."
        return {"type": "Transfer", "category": None, "note": note}, known, "" if known else "Looks like a Hang Seng card repayment, but the amount matches no loaded statement."
    if "GOLD/EXCHANGE" in t:
        return {"type": "Transfer", "category": None, "note": "Your own currency exchange. Not income or spending."}, True, ""
    if "7 ELEVEN" in t or "ATM WITHDRAWAL" in t:
        return {"type": "Spending", "category": "Cash"}, False, "Cash withdrawal. What was it for?"
    hit = _hit(_split(data)[1], desc)
    if hit and hit[1] == "(transfer)":
        if dep:
            return {"type": "Transfer", "category": None}, False, "Money in from an account in your own name."
        return {"type": "Transfer", "category": None, "note": "Credit card repayment. Already counted line by line on Transactions."}, True, ""
    if hit and hit[1] == "(income)" and dep:
        v = {"type": "Income", "category": None, "note": "Family support. Counted as income." if "family" in hit[2].lower() else ""}
        if "SALARY" in t and int(row["date"][8:]) <= 10:             # pay banked early the next month belongs to the month before
            y, m = int(row["date"][:4]), int(row["date"][5:7])
            v["month_override"] = f"{y - (m == 1)}-{(m - 2) % 12 + 1:02d}"
            v["note"] = f"Salary banked early, counted as {v['month_override']} pay (your rule)."
        return v, True, ""
    if hit and hit[1] in CATS:
        return {"type": "Reimbursement" if dep else "Spending", "category": hit[1], "note": "Matched your rule."}, True, ""
    if dep:
        return {"type": "Reimbursement", "category": "Food"}, False, "Money in from a person. Treated as a repayment for food until you confirm."
    return {"type": "Spending", "category": "Other"}, False, "Payment to a person or a new payee. What was it for?"


def payme(row, data):
    """row has who, memo, amount, kind (friend | business | bank)."""
    if row.get("kind") == "bank":
        return {"category": "Transfer", "note": "PayMe balance moved to your bank. Not spending."}, True, ""
    text = f"{row['who']} {row['memo']}"
    cards, _, pm = _split(data)
    hit = _hit([r for r in pm if r[0] not in ("MONEY IN FROM A FRIEND", "PAYMENT TO A FRIEND")] + cards, text)
    if hit:
        return {"category": hit[1]}, True, ""
    if row.get("kind") == "business":
        return {"category": "Other"}, False, "New business on PayMe."
    if row["amount"] <= -ASK_PAYME and len(re.sub(r"\W", "", row["memo"] or "")) < 3:
        return {"category": "Food"}, False, "Large payment with no description."
    return {"category": "Food"}, True, ""
