"""Writes sample/finance_data.json: four months of made-up transactions for a fictional person,
and sample/demo_ibkr_2026-11.xml: an invented broker report to upload in the demo.

Every name, amount and balance is generated from a fixed random seed. Nothing here is real.
Usage: python sample/make_sample_data.py
"""
import calendar
import json
import os
import random

random.seed(7)
MONTHS = ["2026-07", "2026-08", "2026-09", "2026-10"]
FRIENDS = ["Alex Chan", "Jamie Lee", "Sam Ho", "Casey Wong"]
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "finance_data.json")


def money(low, high):
    return round(random.uniform(low, high), 1)


def next_month(month):
    y, m = map(int, month.split("-"))
    return f"{y + m // 12}-{m % 12 + 1:02d}"


def statement_for(date, close_day):
    """Statement date for a transaction, given the day of the month the statement closes."""
    month, day = date[:7], int(date[8:])
    return f"{month if day <= close_day else next_month(month)}-{close_day:02d}"


# merchant, category, low, high, visits per month
MERCHANTS = [
    ("McDonalds", "Food", 32, 68, 4),
    ("GENKI SUSHI", "Food", 95, 190, 2),
    ("FAIRWOOD", "Food", 45, 72, 4),
    ("KPAY*CORNER CAFE", "Food", 60, 130, 3),
    ("UBER TRIP", "Commute", 45, 110, 2),
    ("DEMO FITNESS", "Gym", 450, 450, 1),
    ("DEMO APPAREL", "Clothing", 150, 420, 1),
    ("DEMO HAIR STUDIO", "Personal care", 260, 260, 1),
    ("ONLINE MARKETPLACE", "Shopping", 80, 350, 2),
    ("CITY CINEMA", "Entertainment", 95, 160, 2),
    ("ONLINE COURSE", "Learning & Improvement", 180, 420, 1),
    ("CLOUD STORAGE", "Subscriptions", 23, 23, 1),
    ("MUSIC STREAMING", "Subscriptions", 68, 68, 1),
]

card, bank, payme = [], [], []
for month in MONTHS:
    last = calendar.monthrange(int(month[:4]), int(month[5:]))[1]

    def day():
        return f"{month}-{random.randint(1, last):02d}"

    for desc, category, low, high, visits in MERCHANTS:
        for _ in range(visits):
            d = day()
            card.append({"date": d, "statement": statement_for(d, 23), "desc": desc,
                         "amount": money(low, high), "category": category})
    for _ in range(2):
        d = day()
        card.append({"date": d, "statement": statement_for(d, 23), "desc": "OCTOPUS AUTO ADDING VALUE",
                     "amount": 250, "octopus": True})
    d = day()
    card.append({"date": d, "statement": statement_for(d, 23), "desc": "CASH REBATE",
                 "amount": -money(5, 25), "category": "Rebates & Refunds"})

    # One group dinner a month: paid in full, then friends pay their share back.
    d = f"{month}-15"
    card.append({"date": d, "statement": statement_for(d, 23), "desc": "KPAY*GROUP DINNER",
                 "amount": 960.0, "category": "Food"})
    for friend in random.sample(FRIENDS, 3):
        payme.append({"date": f"{month}-16", "who": friend, "memo": "Dinner split", "amount": 240.0,
                      "category": "Food", "note": ""})
    for _ in range(4):
        payme.append({"date": day(), "who": random.choice(FRIENDS), "memo": "Lunch",
                      "amount": -money(45, 95), "category": "Food", "note": ""})

    def bank_line(dd, desc, deposit=None, withdrawal=None, kind="Transfer", category="", note=""):
        date = f"{month}-{dd:02d}"
        bank.append({"date": date, "statement": statement_for(date, 5), "desc": desc, "deposit": deposit,
                     "withdrawal": withdrawal, "type": kind, "category": category, "note": note})

    bank_line(8, "TO PAYME", withdrawal=300.0, note="Top-up, not spending")
    bank_line(12, "CREDIT CARD REPAYMENT", withdrawal=round(random.uniform(4200, 5200), 2), note="Not spending")
    bank_line(18, "ATM WITHDRAWAL", withdrawal=200.0, kind="Spending", category="Food", note="Market stalls")
    if month != MONTHS[0]:
        bank_line(20, "TRANSFER TO BROKER", withdrawal=6000.0, note="Monthly reinvestment")
    bank_line(28, "DEMO COMPANY LTD SALARY", deposit=20000.0, kind="Income")
    bank_line(30, "CREDIT INTEREST", deposit=round(random.uniform(1, 4), 2), kind="Income")

# Statement totals come from the ledger, so the Reconciliation tab ties to zero.
# From October some spending moves to a second card that closes on the same day.
for i, t in enumerate(card):
    if t["date"][:7] == MONTHS[-1] and i % 2:
        t["card"] = "Hang Seng"
card_statements = []
for s, name in sorted({(t["statement"], t.get("card", "BOC Visa")) for t in card}):
    amounts = [t["amount"] for t in card if (t["statement"], t.get("card", "BOC Visa")) == (s, name)]
    card_statements.append({"statement": s, "card": name, "new_charges": round(sum(a for a in amounts if a > 0), 2),
                            "rebates": round(sum(a for a in amounts if a < 0), 2)})

bank.sort(key=lambda t: t["date"])
OPENING = 18000.0


def balance_after(rows):
    return round(OPENING + sum((t["deposit"] or 0) - (t["withdrawal"] or 0) for t in rows), 2)


bank_statements, opening = [], OPENING
for s in sorted({t["statement"] for t in bank}):
    closing = balance_after([t for t in bank if t["statement"] <= s])
    bank_statements.append({"statement": s, "opening": opening, "closing": closing})
    opening = closing

networth = [{"month": m, "hkd": balance_after([t for t in bank if t["date"][:7] <= m]),
             "fcy": 2500.0, "mpf": 9000.0 + 1500.0 * i} for i, m in enumerate(MONTHS)]

investments, holdings, nav = [], [], 30000.0
for i, (month, gain) in enumerate(zip(MONTHS, [0.021, -0.013, 0.018, 0.026])):
    deposit = 0.0 if i == 0 else 6000.0
    row = {"month": month, "start": nav, "deposits": deposit, "mtm": round(nav * gain, 2),
           "dividends": 24.0, "wht": -7.2, "interest": 0.6, "other": -3.4}
    nav = round(nav + sum(row[k] for k in ("deposits", "mtm", "dividends", "wht", "interest", "other")), 2)
    row.update(end=nav, twr=gain)
    investments.append(row)
    usd = nav / 7.8
    holdings.append({"month": month, "rows": [
        {"symbol": s, "desc": desc, "qty": round(usd * w / price, 4), "cost_basis": round(usd * w * cost, 2),
         "close": price, "month_pl": round(row["mtm"] * w, 2)}
        for s, desc, w, price, cost in [("FUNDA", "Demo World Index ETF", 0.55, 120.0, 0.94),
                                        ("FUNDB", "Demo Tech Index ETF", 0.30, 210.0, 0.90),
                                        ("FUNDC", "Demo Bond ETF", 0.15, 75.0, 1.02)]]})

# Three October lines still wait on the review list, so the demo shows what a guess looks like.
def waiting(row, why, by, kind, keyword="", remember=False):
    label = "AI guess" if by == "ai" else "Not sorted yet"
    row.update(id=f"demo{len(why)}{kind}", flag=True, note=f"{label}, CONFIRM on the upload site. {why}")
    row["review"] = {"category": row["category"], "why": why, "by": by, "kind": kind, "keyword": keyword, "remember": remember}
    if "type" in row:
        row["review"]["type"] = row["type"]


def latest(rows, text):
    return next(t for t in reversed(rows) if text in t["desc"] and t["date"][:7] == MONTHS[-1])


waiting(latest(card, "CORNER CAFE"), "New merchant. The name suggests a cafe.", "ai", "merchant", "KPAY*CORNER CAFE", True)
waiting(latest(card, "ONLINE MARKETPLACE"), "New merchant. Sells general goods.", "ai", "merchant", "ONLINE MARKETPLACE", True)
waiting(latest(bank, "ATM"), "Cash withdrawal. What was it for?", "rule", "person")

# PayMe has no statement, so saved rows are checked against the balance shown on screen.
paid = round(sum(t["amount"] for t in payme), 2)
payme_anchor = {"date": f"{MONTHS[0]}-01", "balance": 1000.0, "total": 0.0}
payme_balances = [{"date": f"{MONTHS[-1]}-31", "balance": round(1000.0 + paid, 2)}]

data = {
    "_readme": "Made-up sample data. Generated by make_sample_data.py.",
    "selected_month": MONTHS[-1],
    "octopus_commute_share": 0.3,
    "budget_targets": {m: {"reinvest": 6000} for m in MONTHS[1:]},
    "flags": ["Sample data: every name and number in this workbook is made up."],
    "card_statements": card_statements,
    "bank_statements": bank_statements,
    "investments": investments,
    "investment_notes": [],
    "holdings": holdings,
    "networth": networth,
    "networth_notes": [],
    "rules": [[m[0], m[1], ""] for m in MERCHANTS],
    "card": card,
    "bank": bank,
    "payme": payme,
    "payme_anchor": payme_anchor,
    "payme_balances": payme_balances,
    "cards_ended": {},
    "target_periods": [
        {"from": MONTHS[0], "targets": {"Food": 2600, "Commute": 400, "Gym": 450, "Clothing": 300,
                                        "Personal care": 260, "Shopping": 400, "Entertainment": 250,
                                        "Learning & Improvement": 300, "Subscriptions": 91}}],
    "budget_categories": ["Food", "Commute", "Gym", "Clothing", "Personal care", "Shopping", "Entertainment",
                          "Travel", "Learning & Improvement", "Subscriptions", "Other"],
    "sheet_order": ["Dashboard", "Budget", "Food", "Reinvest", "Investments", "Holdings", "Transactions", "Bank",
                    "PayMe", "NetWorth", "Reconciliation", "Rules", "Engine"],
}

with open(OUT, "w", encoding="utf-8") as f:
    json.dump(data, f, ensure_ascii=False, indent=1)
print(f"wrote {OUT}: {len(card)} card, {len(bank)} bank, {len(payme)} PayMe lines")

# An invented November broker report. It starts where October ended, so the site accepts it.
gain, start = 0.012, nav
parts = {"mtm": round(start * gain, 2), "depositsWithdrawals": 6000.0, "dividends": 24.0, "withholdingTax": -7.2, "interest": 0.6, "commissions": -3.4}
end = round(start + sum(parts.values()), 2)
lines = []
for i, h in enumerate(holdings[-1]["rows"], 1):
    price = round(h["close"] * (1 + gain), 2)
    lines.append((i, h["symbol"], h["desc"], h["qty"], price, h["cost_basis"], round(h["qty"] * price, 2), round(h["month_pl"] * 0.5, 2)))
xml = ['<FlexQueryResponse queryName="INVENTED SAMPLE DATA" type="AF">', ' <FlexStatements count="1">',
       '  <FlexStatement accountId="DEMO" fromDate="20261102" toDate="20261130">',
       f'   <ChangeInNAV accountId="DEMO" currency="HKD" startingValue="{start}" endingValue="{end}" twr="{gain * 100}" '
       + " ".join(f'{k}="{v}"' for k, v in parts.items()) + "/>", "   <OpenPositions>"]
xml += [f'    <OpenPosition conid="{i}" currency="USD" assetCategory="STK" symbol="{s}" description="{d}" multiplier="1" position="{q}" markPrice="{p}" '
        f'costBasisMoney="{c}" positionValue="{v}" levelOfDetail="SUMMARY"/>' for i, s, d, q, p, c, v, _ in lines]
xml += ["   </OpenPositions>", "   <MTMPerformanceSummaryInBase>"]
xml += [f'    <MTMPerformanceSummaryUnderlying conid="{i}" symbol="{s}" total="{pl}"/>' for i, s, *_, pl in lines]
xml += ["   </MTMPerformanceSummaryInBase>", "  </FlexStatement>", " </FlexStatements>", "</FlexQueryResponse>"]
with open(os.path.join(os.path.dirname(OUT), "demo_ibkr_2026-11.xml"), "w", encoding="utf-8") as f:
    f.write("\n".join(xml) + "\n")
