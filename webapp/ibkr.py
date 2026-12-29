"""Downloads monthly reports from IBKR's Flex Web Service. Read-only: it can only fetch reports.

The token and query ID come from ibkr-token.txt in the project folder (never committed).
Run directly, it downloads test months to _site_data/ibkr_test and changes nothing else.
"""
import calendar, datetime, json, os, re, sys, time, urllib.error, urllib.parse, urllib.request
import xml.etree.ElementTree as ET

BASE = "https://ndcdyn.interactivebrokers.com/AccountManagement/FlexWebService"
WAIT = {"1001", "1004", "1005", "1006", "1007", "1008", "1009", "1018", "1019", "1021"}      # not ready yet, ask again
WHY = {"1003": "IBKR has no report for this month yet", "1011": "The Flex Web Service is switched off in Client Portal",
       "1012": "Your IBKR token has expired. Create a new one in Client Portal and update ibkr-token.txt",
       "1013": "Your IBKR token is limited to another internet address. Leave the IP box blank when you create it",
       "1014": "IBKR does not recognise the query ID in ibkr-token.txt", "1015": "IBKR does not accept the token in ibkr-token.txt",
       "1016": "The token and the query ID belong to different accounts"}


class IBKRError(Exception):
    pass


class NoReport(IBKRError):
    pass


def settings(root):
    """(token, query id), or None if the file is not filled in."""
    got, p = {}, os.path.join(root, "ibkr-token.txt")
    if os.path.exists(p):
        with open(p, encoding="utf-8-sig") as f:
            for line in f:
                m = re.match(r"^\s*(token|query id)\s*[=:]\s*(\d+)\s*$", line, re.I)
                if m: got[m[1].lower()] = m[2]
    return (got["token"], got["query id"]) if len(got) == 2 else None


def _get(step, params):
    # the token has to travel in the address, so no message may ever include the address
    req = urllib.request.Request(f"{BASE}/{step}?{urllib.parse.urlencode(params)}", headers={"User-Agent": "finance-agent/1.0"})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            raw = r.read()
    except urllib.error.HTTPError as e:
        raise IBKRError(f"IBKR returned an error ({e.code}). Try again later.") from None
    except OSError:
        raise IBKRError("Could not reach IBKR. Check your internet connection.") from None
    if b"<!DOCTYPE" in raw[:2000] or b"<!ENTITY" in raw[:2000]:
        raise IBKRError("IBKR sent a web page instead of a report. It may be down for maintenance. Try again later.")
    try:
        return raw, ET.fromstring(raw)
    except ET.ParseError:
        raise IBKRError("IBKR sent something that could not be read. Try again later.") from None


def _problem(xml):
    if xml.tag != "FlexStatementResponse" or (xml.findtext("Status") or "").strip() == "Success": return None
    return (xml.findtext("ErrorCode") or "").strip(), (xml.findtext("ErrorMessage") or "no reason given").strip()


def _patient(step, params):
    for wait in (3, 7, 10, 15, 20, 30, 0):
        raw, xml = _get(step, params)
        bad = _problem(xml)
        if not bad: return raw, xml
        if bad[0] == "1003": raise NoReport(WHY["1003"] + ". Try again tomorrow.")
        if bad[0] not in WAIT: raise IBKRError(WHY.get(bad[0], f"IBKR refused the request: {bad[1]}") + ".")
        time.sleep(wait)
    raise IBKRError("IBKR is still preparing the report. Try again in a few minutes.")


def fetch(conf, month, today=None):
    """Raw XML bytes for one calendar month, such as 2026-10. IBKR refuses a period that ends on a day without trading."""
    y, m = map(int, month.split("-"))
    end = last = datetime.date(y, m, calendar.monthrange(y, m)[1])
    while end.weekday() > 4: end -= datetime.timedelta(days=1)
    settled = ((today or datetime.date.today()) - last).days >= 5          # by then a missing last day means a holiday, not a late report
    while True:
        try:
            return _fetch(conf, f"{y}{m:02d}01", end.strftime("%Y%m%d"))
        except NoReport:
            end -= datetime.timedelta(days=1)
            while end.weekday() > 4: end -= datetime.timedelta(days=1)
            if not settled or (last - end).days > 5: raise
            time.sleep(6)


def _fetch(conf, start, end):
    token, query = conf
    _, xml = _patient("SendRequest", {"t": token, "q": query, "v": 3, "fd": start, "td": end})
    code = (xml.findtext("ReferenceCode") or "").strip()
    if not code: raise IBKRError("IBKR accepted the request but gave no reference number. Try again.")
    time.sleep(3)
    raw, xml = _patient("GetStatement", {"t": token, "q": code, "v": 3})
    if xml.tag != "FlexQueryResponse": raise IBKRError("IBKR sent an unexpected type of report.")
    return raw


NEED = {"ChangeInNAV": ("Change in NAV", ("startingValue", "endingValue", "mtm", "depositsWithdrawals", "twr")),
        "OpenPosition": ("Open Positions", ("symbol", "description", "position", "costBasisMoney", "markPrice")),
        "MTMPerformanceSummaryUnderlying": ("Mark-to-Market Performance Summary in Base", ("symbol", "total"))}


def missing(raw):
    """What the report still lacks, in the words used on IBKR's setup page."""
    xml, out = ET.fromstring(raw), []
    for tag, (label, fields) in NEED.items():
        el = next(xml.iter(tag), None)
        if el is None: out.append(f"section '{label}' was not found")
        else:
            gone = [f for f in fields if f not in el.attrib]
            if gone: out.append(f"section '{label}' has no {', '.join(gone)}")
    return out


def passed(root):
    return os.path.exists(os.path.join(root, "_site_data", "ibkr_test", "passed.txt"))


def main():
    """The gate: IBKR's reports must match months that are already saved before the site may use them."""
    from compare import ibkr_diffs
    from readers import ReadError, read_flex
    root = os.environ.get("FINANCE_ROOT") or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    conf = settings(root)
    if not conf: sys.exit("\n  ibkr-token.txt is not filled in yet. It needs the token and the query ID, both numbers.\n")
    with open(os.path.join(root, "_pipeline", "finance_data.json"), encoding="utf-8") as f: data = json.load(f)
    out = os.path.join(root, "_site_data", "ibkr_test"); os.makedirs(out, exist_ok=True)
    months = sorted(t["month"] for t in data["investments"])[-4:]; ok = 0
    if not months: sys.exit("\n  Upload at least one IBKR statement first, so there is something to compare with.\n")
    for i, month in enumerate(months):
        if i: time.sleep(12)                                   # IBKR allows 10 requests a minute
        print(f"  {month}: asking IBKR...", flush=True)
        try: raw = fetch(conf, month)
        except IBKRError as e:
            print(f"  {month}: FAILED. {e}")
            continue
        with open(os.path.join(out, f"{month}.xml"), "wb") as f: f.write(raw)
        try:
            s = read_flex(raw)
            bad = ibkr_diffs(s, data) if s["key"] == month else [f"the report is for {s['key']}"]
        except ReadError as e: bad = [str(e)]
        ok += not bad
        print(f"  {month}: " + ("MATCH" if not bad else "DIFFERENT"))
        for b in bad: print(f"      {b}")
    if ok == len(months):
        with open(os.path.join(out, "passed.txt"), "w") as f: f.write(datetime.datetime.now().isoformat(timespec="seconds"))
    print(f"\n  RESULT: {ok} of {len(months)} months match your saved data."
          + ("\n  Restart the site. The Fetch from IBKR button is now switched on." if ok == len(months) else "\n  The button stays off. Send this window's text to Claude.")
          + "\n  Your workbook was not changed.")


if __name__ == "__main__":
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    main()
