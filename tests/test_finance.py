"""Run with: python -m unittest discover tests
Every statement here is invented and built in code, laid out the way the PDF text reader sees a real page.
"""
import copy, json, os, subprocess, sys, tempfile, unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "webapp"))
import payme, readers, rules
from store import Store


def words(text, x=0, right=None):
    """One printed line as (text, x0, x1) words. right: {word: right edge} places amounts under their column."""
    out = []
    for w in text.split():
        x1 = (right or {}).get(w)
        out.append((w, x1 - 20 if x1 else x, x1 or x + 5)); x += 8
    return out


def hangseng():
    line = lambda d, desc, a: words(d + " " + d) + [(w, 156 + 20 * i, 170 + 20 * i) for i, w in enumerate(desc.split())] + [(a, 540, 576)]
    return [[words("NEW ACTIVITY"), words("23 NOV 2026 21 DEC 2026"),
             words("100.00 150.00 300.00 0.00 2.00 0.00 0.00 252.00"),
             line("25 OCT 2026", "DEMO CAFE", "50.00"), line("26 OCT 2026", "OCTOPUS CARDS LTD", "250.00"),
             words("OCTOPUS CARD: 000 AUTO ADD-VALUE 001"), line("27 OCT 2026", "FEE-OVERSEAS TXN", "2.00"),
             line("28 OCT 2026", "FPS - PAYMENT - THANK YOU", "100.00CR"), line("29 OCT 2026", "DEMO SHOP REFUND", "50.00CR")]]


def boc():
    line = lambda post, tran, desc, a, *cr: words(f"{post} {tran} {desc}") + [(a, 540, 570)] + [(c, 572, 581) for c in cr]
    return [[words("Statement Date 23-JAN-2027"), words("0000-0000-0000-0000 HKD 80.00 HKD 60.00 HKD 90.50 HKD 49.50"),
             line("27-DEC", "26-DEC", "##DEMO NOODLES", "40.00"), line("03-JAN", "02-JAN", "DEMO TAXI", "20.00"),
             line("05-JAN", "04-JAN", "PAYMENT THANK YOU", "80.00", "CR"), line("06-JAN", "05-JAN", "Rebate", "10.00", "CR"),
             [(w, i, i + 1) for i, w in enumerate("ODD CENTS TO NEXT BILL".split())] + [("0.50", 540, 570), ("CR", 572, 581)]]]


def hsbc():
    cols = {"Deposit": 376, "Withdrawal": 451, "Balance": 525}
    head = words("Date Transaction Details Deposit Withdrawal Balance", 58, cols)
    def tx(day, desc, **amounts):
        l = [(w, 58 + 8 * i, 63 + 8 * i) for i, w in enumerate(day.split())] + [(w, 102 + 9 * i, 108 + 9 * i) for i, w in enumerate(desc.split())]
        return l + [(v, cols[k] - 20, cols[k]) for k, v in amounts.items()]
    return [[words("5 November 2026"), words("HKD Savings 000 HKD 1,150.00 1,150.00"), words("HSBC MPF"), words("Total 500.00"),
             words("HKD Savings"), head, tx("5 Oct", "B/F BALANCE", Balance="1,000.00"),
             tx("6 Oct", "DEMO COMPANY SALARY 06OCT", Deposit="200.00", Balance="1,200.00"),
             tx("2 Nov", "DEMO PAYEE (31OCT26)", Withdrawal="50.00", Balance="1,150.00"), words("Foreign Currency Savings")]]


def sample(name, mode="r"):
    with open(os.path.join(ROOT, "sample", name), mode, encoding=None if "b" in mode else "utf-8") as f:
        return f.read()


class Readers(unittest.TestCase):
    def test_hang_seng(self):
        s = readers.read_hangseng(hangseng())
        self.assertEqual((s["key"], s["new_charges"], s["rebates"], s["balance"]), ("2026-11-23", 302.0, -50.0, 252.0))
        self.assertEqual([r["desc"] for r in s["rows"]][:2], ["DEMO CAFE", "OCTOPUS AUTO ADDING VALUE"])
        self.assertEqual([p["amount"] for p in s["payments"]], [-100.0])

    def test_boc_year_changes_in_january(self):
        s = readers.read_boc(boc())
        self.assertEqual([r["date"] for r in s["rows"]], ["2026-12-26", "2027-01-02", "2027-01-05"])

    def test_hsbc_uses_the_real_date_not_the_posting_date(self):
        s = readers.read_hsbc(hsbc())
        self.assertEqual([r["date"] for r in s["rows"]], ["2026-10-06", "2026-10-31"])
        self.assertEqual(s["networth"], {"month": "2026-10", "hkd": 1150.0, "fcy": 0.0, "mpf": 500.0})

    def test_any_missing_line_is_refused(self):
        for read, page, first in ((readers.read_hangseng, hangseng(), 3), (readers.read_boc, boc(), 2), (readers.read_hsbc, hsbc(), 7)):
            money = [i for i in range(first, len(page[0])) if any(readers.AMT.match(w[0].replace("CR", "")) for w in page[0][i])]
            self.assertGreaterEqual(len(money), 2)
            for i in money:
                broken = copy.deepcopy(page); del broken[0][i]
                with self.assertRaises(readers.ReadError, msg=f"{read.__name__} line {i}"): read(broken)

    def test_ibkr_report(self):
        raw = sample("demo_ibkr_2026-11.xml", "rb")
        self.assertEqual(readers.read_flex(raw)["key"], "2026-11")
        with self.assertRaises(readers.ReadError): readers.read_flex(raw.replace(b'dividends="24.0"', b'dividends="34.0"'))


class PayMe(unittest.TestCase):
    def row(self, date, who, amount): return dict(date=date, who=who, memo="", amount=amount, kind="friend", fully_visible=True)

    def test_overlaps_are_joined_and_hidden_dates_recovered(self):
        a = [self.row("2026-11-20", "Alex", -60), self.row("2026-11-20", "Alex", -60), self.row("2026-11-18", "Sam", 50)]
        b = [self.row(None, "Sam", 50), self.row(None, "Casey", -20), self.row("2026-11-10", "Jamie", -30)]
        rows, warnings = payme.stitch([a, b], [])
        self.assertEqual(sorted((r["date"], r["who"]) for r in rows), [("2026-11-10", "Jamie"), ("2026-11-18", "Casey"), ("2026-11-18", "Sam"), ("2026-11-20", "Alex"), ("2026-11-20", "Alex")])
        self.assertFalse(warnings)

    def test_a_row_with_no_date_is_reported_not_guessed(self):
        rows, warnings = payme.stitch([[self.row(None, "Alex", -60)]], [])
        self.assertEqual((rows, len(warnings)), ([], 1))

    def test_balance_shows_a_missing_payment(self):
        d = json.loads(sample("finance_data.json"))
        self.assertEqual(payme.balance_check(d)["gap"], 0)
        gone = d["payme"].pop()
        self.assertAlmostEqual(payme.balance_check(d)["gap"], gone["amount"])


class Rules(unittest.TestCase):
    def test_unusual_amount_asks(self):
        d = {"rules": [["DEMO AI", "Subscriptions", ""]], "rule_amounts": {"DEMO AI": [100, 200]}, "card_statements": []}
        self.assertTrue(rules.card({"desc": "DEMO AI PLAN", "amount": 150}, d)[1])
        self.assertFalse(rules.card({"desc": "DEMO AI PLAN", "amount": 900}, d)[1])

    def test_card_repayment_is_not_spending(self):
        d = {"rules": [], "card_statements": [{"balance": 252.0}]}
        pay = lambda a: rules.bank({"desc": "HANG SENG CREDIT CARD", "deposit": None, "withdrawal": a, "date": "2026-12-01"}, d)
        self.assertEqual((pay(252.0)[0]["type"], pay(252.0)[1], pay(99.0)[1]), ("Transfer", True, False))


class Summary(unittest.TestCase):
    def test_sample_months_add_up(self):
        d = json.loads(sample("finance_data.json"))
        for m in ("2026-07", "2026-10"):
            s = Store.summary(d, m)
            self.assertAlmostEqual(s["spend"], sum(c["spent"] for c in s["categories"]), places=1)


class Workbook(unittest.TestCase):
    def test_text_from_other_people_never_becomes_a_formula(self):
        from openpyxl import load_workbook
        d, evil = json.loads(sample("finance_data.json")), '=HYPERLINK("http://example.invalid","refund")'
        d["payme"][0].update(who=evil, memo="", note=evil)
        d["bank"][0].update(desc=evil, note=evil)
        d["card"][0].update(desc=evil, note=evil, category="Food")
        with tempfile.TemporaryDirectory() as tmp:
            j, x = os.path.join(tmp, "d.json"), os.path.join(tmp, "o.xlsx")
            with open(j, "w", encoding="utf-8") as f: json.dump(d, f)
            subprocess.run([sys.executable, os.path.join(ROOT, "_pipeline", "build_finance.py"), j, x], check=True, stdout=subprocess.DEVNULL, env=dict(os.environ, PYTHONUTF8="1"))
            wb = load_workbook(x)
            hits = [c for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.upper().startswith("=HYPERLINK")]
            self.assertGreaterEqual(len(hits), 6)
            self.assertEqual({c.data_type for c in hits}, {"s"})
            wb.close()


if __name__ == "__main__":
    unittest.main()
