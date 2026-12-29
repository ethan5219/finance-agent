"""Statement readers. Each one turns an original file into plain rows and proves the rows add up.

read_file(path) -> dict with "kind" (boc | hangseng | hsbc | ibkr | image), "key" (statement date or month), "check" and the rows.
Raises ReadError with a plain-English reason if a file is not recognised or its totals do not match.
Nothing here writes to disk or uses the internet.
"""
import csv, datetime, io, re

MON = {m: i + 1 for i, m in enumerate("JAN FEB MAR APR MAY JUN JUL AUG SEP OCT NOV DEC".split())}
AMT = re.compile(r"^\d{1,3}(?:,\d{3})*\.\d{2}$|^\d+\.\d{2}$")
IMAGE_MAGIC = ((b"\xff\xd8\xff", "image/jpeg"), (b"\x89PNG\r\n\x1a\n", "image/png"))


class ReadError(Exception):
    pass


def num(s):
    return float(s.replace(",", ""))


def r2(x):
    return round(x + 0.0, 2)


def money(x):
    return f"{x:,.2f}"


def image_type(head):
    for magic, mt in IMAGE_MAGIC:
        if head.startswith(magic):
            return mt
    if head[:4] == b"RIFF" and head[8:12] == b"WEBP":
        return "image/webp"
    return None


# ---------------------------------------------------------------- PDF helpers
def _pdf_lines(path):
    """List of pages; each page is a list of lines; each line is a list of (text, x0, x1), left to right."""
    import pdfplumber
    pages = []
    try:
        with pdfplumber.open(path) as pdf:
            for pg in pdf.pages:
                words = sorted(pg.extract_words(x_tolerance=1.5), key=lambda w: (w["top"], w["x0"]))
                lines, cur, top = [], [], None
                for w in words:
                    if top is None or abs(w["top"] - top) <= 2.5:
                        cur.append(w)
                        top = w["top"] if top is None else top
                    else:
                        lines.append(cur); cur = [w]; top = w["top"]
                if cur:
                    lines.append(cur)
                pages.append([[(w["text"], w["x0"], w["x1"]) for w in sorted(l, key=lambda w: w["x0"])] for l in lines])
    except Exception as e:
        raise ReadError(f"This PDF could not be opened ({type(e).__name__}). It may be damaged or password protected.")
    return pages


def _text(line):
    return " ".join(w[0] for w in line)


# ---------------------------------------------------------------- BOC credit card
def read_boc(pages):
    lines = [l for p in pages for l in p]
    sdate = None
    for l in lines:
        m = re.search(r"Statement Date\s+(\d{2})-([A-Z]{3})-(\d{4})", _text(l))
        if m:
            sdate = datetime.date(int(m[3]), MON[m[2]], int(m[1])); break
    if not sdate:
        raise ReadError("BOC statement found, but no statement date on it.")

    totals = None
    for l in lines:
        m = re.search(r"\d{4}-\d{4}-\d{4}-\d{4}\s+HKD\s+([\d,.]+)\s+HKD\s+([\d,.]+)\s+HKD\s+([\d,.]+)\s+HKD\s+([\d,.]+)", _text(l))
        if m:
            totals = [num(x) for x in m.groups()]; break
    if not totals:
        raise ReadError("BOC statement found, but its summary box could not be read.")
    bf, new_charges, credits, balance = totals

    rows, odd = [], 0.0
    for l in lines:
        t = [w[0] for w in l]
        cr = t[-1] == "CR"
        body = l[:-1] if cr else l
        if len(body) < 2 or not AMT.match(body[-1][0]):
            continue
        amt = num(body[-1][0])
        if t[:4] == ["ODD", "CENTS", "TO", "NEXT"]:
            odd += amt if cr else -amt
            continue
        if not (len(body) > 3 and re.match(r"^\d{2}-[A-Z]{3}$", t[0]) and re.match(r"^\d{2}-[A-Z]{3}$", t[1])):
            continue
        d, mon = t[1].split("-")
        y = sdate.year - 1 if MON[mon] > sdate.month else sdate.year
        words = body[2:-1]
        desc, merchant = _boc_desc(words)
        rows.append({"date": datetime.date(y, MON[mon], int(d)).isoformat(), "desc": desc, "merchant": merchant,
                     "amount": -amt if cr else amt, "payment": cr and desc.upper().startswith("PAYMENT")})
    if not rows and new_charges:
        raise ReadError("BOC statement found, but no transaction lines could be read. The layout may have changed.")
    deb = r2(sum(r["amount"] for r in rows if r["amount"] > 0))
    cre = r2(-sum(r["amount"] for r in rows if r["amount"] < 0) + odd)
    if abs(deb - new_charges) > 0.005 or abs(cre - credits) > 0.005:
        raise ReadError(f"BOC {sdate}: the lines do not add up to the statement. New charges {money(deb)} read vs {money(new_charges)} printed; "
                        f"credits {money(cre)} read vs {money(credits)} printed.")
    if abs(bf + new_charges - credits - balance) > 0.005:
        raise ReadError(f"BOC {sdate}: the summary box does not balance.")
    kept = [r for r in rows if not r["payment"]]
    return {"kind": "boc", "key": sdate.isoformat(), "rows": kept, "new_charges": new_charges, "balance": balance,
            "rebates": r2(sum(r["amount"] for r in kept if r["amount"] < 0)),
            "payments": [r for r in rows if r["payment"]],
            "check": f"{len(kept)} lines add up to {money(new_charges)} of new charges"}


def _boc_desc(words):
    """Clean description, plus the merchant part (text before the first wide gap or location column)."""
    ws = [(w[0].lstrip("#") if i == 0 else w[0], w[1], w[2]) for i, w in enumerate(words)]
    ws = [w for w in ws if w[0]]
    fx = None
    for i, w in enumerate(ws):
        m = re.match(r"^([A-Z]{3})([\d,]+\.\d{2})$", w[0])
        if m and i + 1 < len(ws) and ws[i + 1][0] == "Exchange":
            v = m[2][:-3] if m[2].endswith(".00") else m[2]
            fx = f"({m[1]} {v})"; ws = ws[:i]; break
    text = " ".join(w[0] for w in ws)
    if text.upper().startswith("OCTOPUS AUTO ADDING VALUE"):
        return "OCTOPUS AUTO ADDING VALUE", "OCTOPUS AUTO ADDING VALUE"
    cut = len(ws)
    for i in range(1, len(ws)):
        if ws[i][1] - ws[i - 1][2] > 6:
            cut = i; break
    merchant = " ".join(w[0] for w in ws[:cut])
    merchant = re.sub(r"\s+(HONG KONG|HONGKONG|KOWLOON)( HK)?$", "", merchant, flags=re.I)
    merchant = re.sub(r"[\s*]+[A-Z0-9]*\d{4,}[A-Z0-9]*(\s.*)?$", "", merchant).strip() or merchant
    return (f"{text} {fx}" if fx else text), merchant


# ---------------------------------------------------------------- Hang Seng credit card
def read_hangseng(pages):
    lines = [l for p in pages for l in p]
    cdate, box = None, None
    for l in lines:
        t = _text(l)
        m = re.search(r"(?:^|\s)(\d{2}) ([A-Z]{3}) (\d{4}) \d{2} [A-Z]{3} \d{4}$", t)
        if m and not cdate and m[2] in MON:
            cdate = datetime.date(int(m[3]), MON[m[2]], int(m[1]))
        v = [w[0].rstrip("-").replace("CR", "") for w in l]
        if len(l) == 8 and all(AMT.match(x) for x in v) and not box:
            box = [-num(x) if w[0] != x else num(x) for x, w in zip(v, l)]
    if not cdate or not box:
        raise ReadError("Hang Seng card statement found, but its closing date or summary box could not be read.")
    prev, credits, retail, cash, fee, late, fin, new = box
    charges = r2(retail + cash + fee + late + fin)

    rows = []
    for l in lines:
        t = [w[0] for w in l]
        if t[0] == "OCTOPUS" and "ADD-VALUE" in t and rows and rows[-1]["desc"].startswith("OCTOPUS CARDS"):
            rows[-1].update(desc="OCTOPUS AUTO ADDING VALUE", merchant="OCTOPUS AUTO ADDING VALUE"); continue
        if t[0] == "OCTOPUS" and "FEE" in t and rows and rows[-1]["desc"].startswith("OCTOPUS CARDS"):
            rows[-1].update(desc="OCTOPUS CARDS LTD (" + " ".join(w[0] for w in l if w[1] > 270) + ")"); continue
        if not (len(l) > 7 and re.match(r"^\d{2} [A-Z]{3} \d{4} \d{2} [A-Z]{3} \d{4} ", " ".join(t))):
            continue
        body, sign = list(l), 1
        if body[-1][0] in ("CR", "-"):
            body.pop(); sign = -1
        a = body.pop()[0]
        if a.endswith(("CR", "-")): a, sign = re.sub(r"(CR|-)$", "", a), -1
        if a.startswith("-"): a, sign = a[1:], -1
        if not AMT.match(a) or not body[6:]:
            raise ReadError(f"Hang Seng {cdate}: this line could not be read: {_text(l)}")
        words = body[6:]
        merchant = " ".join(w[0] for w in words if w[1] < 275) or words[0][0]
        rows.append({"date": datetime.date(int(t[2]), MON[t[1]], int(t[0])).isoformat(), "desc": " ".join(w[0] for w in words),
                     "merchant": re.sub(r"[\s*]+(?=[A-Z0-9]*\d)[A-Z0-9]{5,}$", "", merchant), "amount": sign * num(a), "payment": False})
    deb, cre = r2(sum(r["amount"] for r in rows if r["amount"] > 0)), r2(-sum(r["amount"] for r in rows if r["amount"] < 0))
    if abs(deb - charges) > 0.005 or abs(cre - credits) > 0.005:
        raise ReadError(f"Hang Seng {cdate}: the lines do not add up to the statement. Charges {money(deb)} read vs {money(charges)} printed; "
                        f"payments and credits {money(cre)} read vs {money(credits)} printed.")
    if abs(prev - credits + charges - new) > 0.005:
        raise ReadError(f"Hang Seng {cdate}: the summary box does not balance.")
    for r in rows:                                    # paying the card is not a refund
        r["payment"] = r["amount"] < 0 and (bool(re.search(r"PAYMENT|AUTOPAY|THANK YOU|\bFPS\b|\bPPS\b", r["desc"].upper())) or abs(r["amount"] + prev) < 0.005)
    kept = [r for r in rows if not r["payment"]]
    return {"kind": "hangseng", "key": cdate.isoformat(), "rows": kept, "new_charges": charges, "opening": prev, "balance": new,
            "rebates": r2(sum(r["amount"] for r in kept if r["amount"] < 0)), "payments": [r for r in rows if r["payment"]],
            "check": f"{len(kept)} lines add up to {money(charges)} of new charges"}


# ---------------------------------------------------------------- HSBC One
def _embedded_date(text, sdate):
    """The real transaction date printed inside an HSBC description, or None."""
    def near(y2, mon, d):
        try:
            if y2 is not None:
                return datetime.date(2000 + y2, mon, d)
            y = sdate.year - 1 if mon > sdate.month else sdate.year
            return datetime.date(y, mon, d)
        except ValueError:
            return None
    m = re.search(r"\((\d{2})([A-Z]{3})(\d{2})\)", text)
    if m and m[2] in MON:
        return near(int(m[3]), MON[m[2]], int(m[1]))
    m = re.search(r"\b(\d{2})([A-Z]{3})\b(?!\d)", text)
    if m and m[2] in MON:
        return near(None, MON[m[2]], int(m[1]))
    m = re.search(r"\bN([1-9A-C])(\d{2})\d{8}\b", text)      # reference numbers start with month (hex) and day
    if m:
        return near(None, int(m[1], 16), int(m[2]))
    return None


def read_hsbc(pages):
    sdate = None
    months = "January February March April May June July August September October November December".split()
    for l in pages[0]:
        m = re.search(r"(?:^|\s)(\d{1,2}) (" + "|".join(months) + r") (\d{4})$", _text(l))
        if m:
            sdate = datetime.date(int(m[3]), months.index(m[2]) + 1, int(m[1])); break
    if not sdate:
        raise ReadError("HSBC statement found, but no statement date on it.")

    printed_hkd, fx, mpf, in_mpf = None, {}, None, False
    for l in pages[0]:
        t = _text(l)
        if re.search(r"HKD [\d,]+\.\d{2} [\d,]+\.\d{2}$", t) and printed_hkd is None and "Card" not in t:
            printed_hkd = num(t.split()[-1])
        m = re.search(r"(?:^|\s)([A-Z]{3}) (\d+\.\d{5,}) ([\d,]+(?:\.\d+)?) ([\d,]+\.\d{2})$", t)
        if m:
            fx[m[1]] = {"rate": float(m[2]), "balance": num(m[3]), "hkd": num(m[4])}
        if t.startswith("HSBC MPF"):
            in_mpf = True
        elif in_mpf and t.startswith("Total"):
            mpf = num(t.split()[-1]); in_mpf = False

    section, cols, cur, desc = None, None, None, []
    rows, checks, opening, bal = [], 0, None, None
    fxrows = {}
    fccy = None

    def when(d, mon):
        mo = MON[mon.upper()]
        return datetime.date(sdate.year - 1 if mo > sdate.month else sdate.year, mo, int(d))

    for page in pages:
        cols = None                                   # each page prints its own header row
        for l in page:
            t = _text(l)
            if t.startswith("HKD Savings") and len(l) == 2:
                section = "hkd"; cols = None; continue
            if t.startswith("Foreign Currency Savings"):
                section = "fx"; cols = None; desc = []; continue
            if t.startswith("Total Relationship Balance"):
                section = None; continue
            if section and "Transaction Details" in t and "Withdrawal" in t:
                cols = {w[0]: w[2] for w in l if w[0] in ("Deposit", "Withdrawal", "Balance")}
                continue
            if t.startswith("The Hongkong and Shanghai Banking"):
                cols = None; continue
            if not section or not cols:
                continue
            ws = list(l)
            if section == "fx" and re.match(r"^[A-Z]{3}$", ws[0][0]) and ws[0][1] < 75:
                fccy = ws.pop(0)[0]; cur = None
            if len(ws) >= 2 and re.match(r"^\d{1,2}$", ws[0][0]) and ws[1][0].upper() in MON and ws[0][1] < 95:
                cur = when(ws[0][0], ws[1][0]); ws = ws[2:]
            pat = AMT if section == "hkd" else re.compile(r"^[\d,]+(?:\.\d{2})?$")
            vals = {}
            while ws and pat.match(ws[-1][0]) and ws[-1][2] > cols["Deposit"] - 15:
                w = ws.pop()
                col = min(cols, key=lambda c: abs(cols[c] - w[2]))
                vals[col] = num(w[0])
            desc += [w[0] for w in ws]
            if not vals:
                continue
            text = " ".join(desc)
            if "B/F BALANCE" in text:
                if section == "hkd":
                    opening = bal = vals["Balance"]
                else:
                    fxrows[fccy] = [(cur, vals["Balance"])]
                desc = []; continue
            dep, wd = vals.get("Deposit"), vals.get("Withdrawal")
            if section == "fx":
                if "Balance" in vals:
                    fxrows.setdefault(fccy, []).append((cur, vals["Balance"]))
                if dep is not None or wd is not None or "Balance" in vals:
                    desc = []
                continue
            if dep is not None or wd is not None:
                if cur is None or bal is None:
                    raise ReadError(f"HSBC {sdate}: a transaction appeared before the opening balance. The layout may have changed.")
                real = _embedded_date(text, sdate) or cur
                if not (0 <= (cur - real).days <= 10):
                    real = cur
                rows.append({"date": real.isoformat(), "posted": cur.isoformat(), "raw": text, "deposit": dep, "withdrawal": wd})
                bal = r2(bal + (dep or 0) - (wd or 0)); desc = []
            if "Balance" in vals:
                if abs(bal - vals["Balance"]) > 0.005:
                    raise ReadError(f"HSBC {sdate}: running balance is {money(bal)} but the statement prints {money(vals['Balance'])} on {cur}. A line was missed or misread.")
                checks += 1
    if opening is None:
        raise ReadError("HSBC statement found, but the HKD Savings section could not be read. The layout may have changed.")
    if printed_hkd is None or abs(printed_hkd - bal) > 0.005:
        raise ReadError(f"HSBC {sdate}: closing balance {money(bal)} does not match the summary ({money(printed_hkd or 0)}).")
    if mpf is None:
        raise ReadError(f"HSBC {sdate}: the MPF total could not be read, so net worth would be wrong.")

    for r in rows:
        r["desc"] = _hsbc_desc(r)
    first = sdate.replace(day=1)
    mend = first - datetime.timedelta(days=1)          # the month this statement completes
    hkd = r2(opening + sum((r["deposit"] or 0) - (r["withdrawal"] or 0) for r in rows if r["date"] <= mend.isoformat()))
    fcy = 0.0
    for c, v in fx.items():
        hist = [b for d, b in fxrows.get(c, []) if d and d <= mend]
        held = hist[-1] if hist else v["balance"]
        fcy += v["hkd"] if held == v["balance"] else held * v["rate"]     # the printed value uses an unrounded rate
    return {"kind": "hsbc", "key": sdate.isoformat(), "rows": rows, "opening": opening, "closing": bal,
            "networth": {"month": mend.isoformat()[:7], "hkd": hkd, "fcy": r2(fcy), "mpf": mpf},
            "check": f"{len(rows)} lines, {checks} running balances and the closing balance all match"}


def _hsbc_desc(r):
    d = re.sub(r"\s*\(\d{2}[A-Z]{3}\d{2}\)", "", r["raw"])
    d = re.sub(r"\s+\d{2}(?:" + "|".join(MON) + r")\b", "", d)
    d = re.sub(r"\s+", " ", d.replace(" - ", " ")).strip()
    return d


# ---------------------------------------------------------------- IBKR activity statement
SEC = {"nav": ("Net Asset Value", "淨資産值"), "chg": ("Change in NAV", "淨資産值變更"),
       "mtm": ("Mark-to-Market Performance Summary", "按市值計算的表現總結"), "pos": ("Open Positions", "未平倉持倉"),
       "net": ("Net Stock Position Summary", "淨股票持倉總結")}
LAB = {"start": ("Starting Value", "開始價值"), "end": ("Ending Value", "結束價值"), "mtm": ("Mark-to-Market", "按市值計價"),
       "deposits": ("Deposits & Withdrawals", "Deposits and Withdrawals", "存款和取款"), "dividends": ("Dividends", "股息"),
       "wht": ("Withholding Tax", "代扣稅款"), "interest": ("Interest", "利息")}
STOCK = ("Stocks", "股票")
BILLS = ("Treasury Bills", "短期國庫券")
CN_MON = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10, "十一": 11, "十二": 12}


def _norm(s):
    return s.replace("產", "産").strip()


def _ib_date(s):
    s = s.strip()
    m = re.match(r"^([A-Za-z]+) (\d{1,2}), (\d{4})$", s)
    if m and m[1][:3].upper() in MON:
        return datetime.date(int(m[3]), MON[m[1][:3].upper()], int(m[2]))
    m = re.match(r"^([一二三四五六七八九十]+)月 (\d{1,2}), (\d{4})$", s)
    if m and m[1] in CN_MON:
        return datetime.date(int(m[3]), CN_MON[m[1]], int(m[2]))
    return None


def read_ibkr(text):
    rows = [[_norm(c) for c in r] for r in csv.reader(io.StringIO(text)) if r]
    period = next((r[3] for r in rows if r[0] == "Statement" and r[1] == "Data" and r[2] == "Period"), "")
    title = next((r[3] for r in rows if r[0] == "Statement" and r[1] == "Data" and r[2] == "Title"), "")
    parts = [_ib_date(x) for x in period.split(" - ")]
    if len(parts) != 2 or None in parts:
        raise ReadError(f"IBKR file found, but its period could not be read ({title or 'no title'}: {period or 'no period'}). Download the Activity Statement, not PortfolioAnalyst.")
    a, b = parts
    if a.day != 1 or (a.year, a.month) != (b.year, b.month) or (b + datetime.timedelta(days=1)).day != 1:
        raise ReadError(f"IBKR statement covers {a} to {b}. The site needs one full calendar month.")
    month = a.isoformat()[:7]

    def data(sec):
        return [r[2:] for r in rows if r[0] in SEC[sec] and r[1] == "Data"]
    chg = {r[0]: float(r[1].replace(",", "")) for r in data("chg")}
    inv, used = {"month": month}, set()
    for k, names in LAB.items():
        hit = next((n for n in names if n in chg), None)
        inv[k] = chg[hit] if hit else 0
        used.add(hit)
    if not {"start", "end"} <= {k for k in LAB if any(n in chg for n in LAB[k])}:
        raise ReadError(f"IBKR {month}: the 'Change in NAV' section could not be read.")
    other = [v for k, v in chg.items() if k not in used]
    inv["other"] = round(sum(other), 8) if other else 0.0
    tot = inv["start"] + sum(inv[k] for k in ("deposits", "mtm", "dividends", "wht", "interest", "other"))
    if abs(tot - inv["end"]) > 0.01:
        raise ReadError(f"IBKR {month}: the pieces add up to {money(tot)} but the ending value is {money(inv['end'])}.")
    twr = next((r[0] for r in data("nav") if len(r) == 1 or (r[0].endswith("%"))), None)
    if not twr or not twr.endswith("%"):
        raise ReadError(f"IBKR {month}: the time-weighted return is missing.")
    inv["twr"] = float(twr.rstrip("%")) / 100

    pl = {}
    for r in data("mtm"):
        if len(r) > 10 and r[1]:
            try:
                pl[r[1]] = float(r[10])
            except ValueError:
                pass
    names = {r[2]: r[3] for r in data("net") if len(r) > 3}
    hold, notes = [], []
    for r in data("pos"):
        if r[0] != "Summary":
            continue
        cls, ccy, sym = r[1], r[2], r[3]
        qty, cost, close = float(r[4].replace(",", "")), float(r[7]), float(r[8])
        value = float(r[9].replace(",", ""))
        if ccy != "USD":
            raise ReadError(f"IBKR {month}: {sym} is held in {ccy}. The Holdings tab only handles USD, so ask Claude to extend it first.")
        if cls in BILLS:                                # face value 1,000 at 98.89 per 100, shown as 10 units of 100
            m = re.search(r"(\d{2})/(\d{2})/(\d{2})", sym)
            day = f"{m[2]} {list(MON)[int(m[1]) - 1]} 20{m[3]}" if m else ""
            hold.append({"symbol": "T-BILL", "desc": f"US TREASURY BILL {day} (USD {qty:,.0f} face)", "qty": int(qty / 100) if qty % 100 == 0 else qty / 100,
                         "cost_basis": cost, "close": close, "month_pl": pl.get(sym, 0.0)})
            check = qty / 100 * close
        else:
            hold.append({"symbol": sym, "desc": names.get(sym, sym), "qty": qty, "cost_basis": cost, "close": close, "month_pl": pl.get(sym, 0.0)})
            check = qty * close * float(r[5] or 1)
        if abs(check - value) > 0.02:
            raise ReadError(f"IBKR {month}: {sym} quantity x price is {money(check)} but the statement says {money(value)}.")
    return {"kind": "ibkr", "key": month, "investment": inv, "holdings": {"month": month, "rows": hold},
            "check": f"NAV movements add up to {money(inv['end'])}, {len(hold)} holdings match their printed value"}


# ---------------------------------------------------------------- IBKR Flex report (fetched by the site)
FLEX = {"start": "startingValue", "end": "endingValue", "mtm": "mtm", "deposits": "depositsWithdrawals",
        "dividends": "dividends", "wht": "withholdingTax", "interest": "interest"}
FLEX_INFO = {"accountId", "acctAlias", "model", "currency", "fromDate", "toDate", "twr"}


def read_flex(raw):
    import xml.etree.ElementTree as ET
    if b"<!DOCTYPE" in raw or b"<!ENTITY" in raw:
        raise ReadError("This XML file is not an IBKR report.")
    try:
        xml = ET.fromstring(raw)
    except ET.ParseError:
        raise ReadError("This XML file is damaged.")
    st = list(xml.iter("FlexStatement"))
    if len(st) != 1:
        raise ReadError(f"The IBKR report should hold one statement but has {len(st)}. Check that 'Breakout by Day' is set to No.")
    st, chg = st[0], next(st[0].iter("ChangeInNAV"), None)
    if chg is None or not chg.get("twr"):
        raise ReadError("The IBKR report has no Change in NAV section with a time-weighted return.")
    day = lambda s: datetime.datetime.strptime(s, "%Y%m%d").date()
    a, b = day(st.get("fromDate")), day(st.get("toDate"))
    last = (a.replace(day=28) + datetime.timedelta(days=4)).replace(day=1) - datetime.timedelta(days=1)
    if (a.year, a.month) != (b.year, b.month) or a.day > 5 or (last - b).days > 5:
        raise ReadError(f"The IBKR report covers {a} to {b}. The site needs one full calendar month.")
    month = a.isoformat()[:7]
    f = lambda v: float((v or "0").replace(",", ""))
    inv = {"month": month, **{k: f(chg.get(n)) for k, n in FLEX.items()}}
    inv["other"] = round(sum(f(v) for k, v in chg.attrib.items() if k not in FLEX_INFO and k not in FLEX.values()), 8) + 0.0
    tot = inv["start"] + sum(inv[k] for k in ("deposits", "mtm", "dividends", "wht", "interest", "other"))
    if abs(tot - inv["end"]) > 0.01:
        raise ReadError(f"IBKR {month}: the pieces add up to {money(tot)} but the ending value is {money(inv['end'])}. Check that Change in NAV uses Mark-to-Market mode.")
    inv["twr"] = f(chg.get("twr")) / 100

    pl = {e.get("conid"): f(e.get("total")) for e in st.iter("MTMPerformanceSummaryUnderlying") if e.get("conid")}
    hold = []
    for e in st.iter("OpenPosition"):
        if e.get("levelOfDetail") not in (None, "", "SUMMARY"): continue
        sym, cat = e.get("symbol"), e.get("assetCategory")
        if e.get("currency") != "USD":
            raise ReadError(f"IBKR {month}: {sym} is held in {e.get('currency')}. The Holdings tab only handles USD, so ask Claude to extend it first.")
        if e.get("conid") not in pl:
            raise ReadError(f"IBKR {month}: no monthly profit was found for {sym}.")
        qty, close = f(e.get("position")), f(e.get("markPrice"))
        row = {"symbol": sym, "desc": e.get("description"), "qty": qty, "cost_basis": f(e.get("costBasisMoney")), "close": close, "month_pl": pl[e.get("conid")]}
        check = qty * close * f(e.get("multiplier") or "1")
        if cat == "BILL":
            m = re.match(r"^(\d{4})(\d{2})(\d{2})$", e.get("maturity") or e.get("expiry") or "")
            ymd = (m[1], m[2], m[3]) if m else None
            if not ymd:
                m = re.search(r"(\d{2})/(\d{2})/(\d{2})", f"{sym} {e.get('description')}")
                ymd = ("20" + m[3], m[1], m[2]) if m else None
            when = f"{ymd[2]} {list(MON)[int(ymd[1]) - 1]} {ymd[0]}" if ymd else ""
            row.update(symbol="T-BILL", desc=f"US TREASURY BILL {when} (USD {qty:,.0f} face)", qty=int(qty / 100) if qty % 100 == 0 else qty / 100)
            check = qty / 100 * close
        if abs(check - f(e.get("positionValue"))) > 0.02:
            raise ReadError(f"IBKR {month}: {sym} quantity x price is {money(check)} but the report says {money(f(e.get('positionValue')))}.")
        hold.append(row)
    return {"kind": "ibkr", "ext": "xml", "key": month, "investment": inv, "holdings": {"month": month, "rows": hold},
            "check": f"NAV movements add up to {money(inv['end'])}, {len(hold)} holdings match their printed value"}


# ---------------------------------------------------------------- front door
def read_file(path):
    with open(path, "rb") as f:
        head = f.read(4096)
    if not head:
        raise ReadError("This file is empty.")
    if image_type(head):
        return {"kind": "image", "media_type": image_type(head)}
    if head.startswith(b"%PDF"):
        pages = _pdf_lines(path)
        first = "\n".join(_text(l) for l in pages[0]) if pages else ""
        everything = first + "\n".join(_text(l) for p in pages[1:] for l in p)
        if len(first) < 50:
            raise ReadError("This PDF has no readable text, so it is probably a scan. Download the original e-statement instead.")
        if "BOC" in first and "Card Type" in first and "Statement Date" in first:
            return read_boc(pages)
        if "NEW ACTIVITY" in first and "HANG SENG" in first.upper() and "MINIMUM PAYMENT" in first:
            return read_hangseng(pages)
        if "HSBC One" in everything and "HKD Savings" in everything:
            return read_hsbc(pages)
        raise ReadError("This PDF is not a BOC card, Hang Seng card or HSBC One statement.")
    raw = open(path, "rb").read()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        raise ReadError("This file type is not supported. Use PDF statements, the IBKR CSV, or PayMe screenshots (JPG, PNG, WebP).")
    if text.lstrip().startswith("<") and "<FlexQueryResponse" in text[:500]:
        return read_flex(raw)
    if text.startswith("Statement,Header") and "Interactive Brokers" in text[:2000]:
        return read_ibkr(text)
    raise ReadError("This file type is not supported. Only the IBKR Activity Statement may be a CSV.")
