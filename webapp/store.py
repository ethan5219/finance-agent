"""Safe saving. Every change goes through commit(): your Excel edits are read back first, a backup is taken,
the workbook is rebuilt and checked in a work folder, and only then are the live files replaced. Any failure puts everything back."""
import calendar, datetime, hashlib, json, os, re, shutil, subprocess, sys, tempfile, threading, uuid

import ai, ibkr, payme, rules
from readers import ReadError, read_file

CARDS = {"boc": "BOC Visa", "hangseng": "Hang Seng"}          # kind -> name used in the workbook
FOLDERS = {"boc": "Credit Card (BOC)", "hangseng": "Credit Card (Hang Seng)", "hsbc": "Saving (HSBC)", "ibkr": "IBKR", "image": "PayMe screenshots"}
KEEP_BACKUPS = 30
MN = calendar.month_abbr


class SaveError(Exception):
    pass


def card_of(t):
    return t.get("card", "BOC Visa")               # rows saved before the second card have no name


def nice(iso):
    y, m, d = map(int, iso.split("-"))
    return f"{d} {MN[m]} {y}"


def add_month(ym, k=1):
    y, m = map(int, ym.split("-")); n = y * 12 + m - 1 + k
    return f"{n // 12}-{n % 12 + 1:02d}"


class Store:
    def __init__(self, root, today=None):
        self.root = root
        self.json = os.path.join(root, "_pipeline", "finance_data.json")
        self.xlsx = os.path.join(root, "Finance.xlsx")
        self.statements = os.path.join(root, "Statements")
        self.private = os.path.join(root, "_site_data")
        self.lock = threading.RLock()
        self._today = today

    def today(self):
        return self._today or datetime.date.today()

    def load(self):
        with open(self.json, encoding="utf-8") as f:
            return json.load(f)

    # ------------------------------------------------------------ saving
    def excel_open(self):
        if not os.path.exists(self.xlsx):
            return False
        if os.path.exists(os.path.join(self.root, "~$Finance.xlsx")):
            return True
        try:
            with open(self.xlsx, "r+b"):
                return False
        except PermissionError:
            return True

    def _run(self, script, *args):
        env = dict(os.environ, PYTHONUTF8="1", PYTHONIOENCODING="utf-8")
        p = subprocess.run([sys.executable, os.path.join(self.root, "_pipeline", script), *args], capture_output=True, env=env)
        if p.returncode:
            last = (p.stderr.decode("utf-8", "replace").strip().splitlines() or ["no details"])[-1]
            raise SaveError(f"{script} failed, so nothing was changed. {last}")
        return p.stdout.decode("utf-8", "replace")

    def commit(self, label, change, files=()):
        """change(data) edits the data in place. files: [(source path, final path)] copied in with the save."""
        with self.lock:
            if self.excel_open():
                raise SaveError("Finance.xlsx is open in Excel. Close it, then try again. Nothing was changed.")
            stamp = datetime.datetime.now().strftime("%Y-%m-%d %H%M%S") + " " + uuid.uuid4().hex[:4]
            work = os.path.join(self.private, "work", stamp); os.makedirs(work)
            backup = os.path.join(self.private, "backups", stamp)
            wj, wx = os.path.join(work, "finance_data.json"), os.path.join(work, "Finance.xlsx")
            copied = []
            try:
                shutil.copyfile(self.json, wj)
                if os.path.exists(self.xlsx):
                    self._run("sync_user_edits.py", self.xlsx, wj)
                with open(wj, encoding="utf-8") as f:
                    data = json.load(f)
                self._settle_excel_edits(data)
                change(data)
                self._refresh_notes(data)
                with open(wj, "w", encoding="utf-8") as f:
                    json.dump(data, f, ensure_ascii=False, indent=1)
                self._run("build_finance.py", wj, wx)
                from openpyxl import load_workbook
                wb = load_workbook(wx, read_only=True); ok = "Dashboard" in wb.sheetnames; wb.close()
                if not ok:
                    raise SaveError("The rebuilt workbook failed its check, so nothing was changed.")

                os.makedirs(backup)
                shutil.copy2(self.json, backup)
                if os.path.exists(self.xlsx): shutil.copy2(self.xlsx, backup)
                with open(os.path.join(backup, "about.txt"), "w", encoding="utf-8") as f:
                    f.write(f"State before: {label}\n")
                try:
                    for src, dst in files:
                        os.makedirs(os.path.dirname(dst), exist_ok=True)
                        shutil.copyfile(src, dst); copied.append(dst)
                    os.replace(wx, self.xlsx)              # Excel first: it is the one that can be locked
                    os.replace(wj, self.json)
                except OSError as e:
                    for f in copied:
                        if os.path.exists(f): os.remove(f)
                    for name, live in (("finance_data.json", self.json), ("Finance.xlsx", self.xlsx)):
                        b = os.path.join(backup, name)
                        try:
                            if os.path.exists(b): shutil.copyfile(b, live)
                        except OSError:
                            pass
                    if isinstance(e, PermissionError):
                        raise SaveError("Finance.xlsx was opened while saving. Close it and try again. Everything was put back.")
                    raise SaveError(f"Saving failed and everything was put back. {e}")
                self._trim_backups()
                return data
            finally:
                shutil.rmtree(work, ignore_errors=True)

    def _trim_backups(self):
        b = os.path.join(self.private, "backups")
        for old in sorted(os.listdir(b))[:-KEEP_BACKUPS]:
            shutil.rmtree(os.path.join(b, old), ignore_errors=True)

    @staticmethod
    def pending(data):
        return [(src, t) for src in ("bank", "card", "payme") for t in data[src] if t.get("review")]

    def _settle_excel_edits(self, data):
        """If you already corrected a highlighted row in Excel, that counts as confirmed."""
        for src, t in self.pending(data):
            g = t["review"]
            if t.get("category") != g["category"] or (src == "bank" and t.get("type") != g.get("type")):
                self._settle(src, t, "Corrected by you in Excel.")

    @staticmethod
    def _settle(src, t, note):
        t.pop("review", None); t.pop("flag", None); t["note"] = note

    def _refresh_notes(self, data):
        cov = self.coverage(data)
        data["flags"] = ["Loaded so far: " + ", ".join(f"{k} to {v}" for k, v in cov if v) + "."]
        n = len(self.pending(data))
        if n:
            data["flags"].append(f"{n} item{'s are' if n > 1 else ' is'} a guess and still need{'' if n > 1 else 's'} your check on the upload site.")
        b = payme.balance_check(data)
        if b and b["gap"]: data["flags"].append(f"PayMe rows are off by HKD {abs(b['gap']):,.2f} against the balance on your screen. A payment is missing or misread.")
        if data["payme"] and data.get("uploads") and any(f["kind"] == "image" for u in data["uploads"] for f in u["files"]):
            d = sorted(t["date"] for t in data["payme"])
            data["payme_note"] = f"Rows read from PayMe screenshots, {nice(d[0])} to {nice(d[-1])}. Top-ups are left out: they are on the Bank sheet as transfers."

    @staticmethod
    def coverage(data):
        def last(lst, k): return max((t[k] for t in lst), default=None)
        iv = last(data["investments"], "month")
        f = lambda x: nice(x) if x else None
        cards = [(n, f(last([t for t in data["card_statements"] if card_of(t) == n], "statement"))) for n in CARDS.values()]
        return cards + [("HSBC", f(last(data["bank_statements"], "statement"))),
                ("IBKR", f"{MN[int(iv[5:])]} {iv[:4]}" if iv else None), ("PayMe", f(last(data["payme"], "date")))]

    # ------------------------------------------------------------ uploading
    def upload(self, files):
        """files: [(original name, temp path)]. Good files are saved even if others fail. Returns a result per file."""
        with self.lock:
            if self.excel_open():
                raise SaveError("Finance.xlsx is open in Excel. Close it, then upload again. Nothing was changed.")
            data = self.load(); uid = uuid.uuid4().hex[:8]
            results, good, images, seen = [], [], [], set()
            old_images = self._image_hashes()
            for name, path in files:
                res = {"name": name, "status": "error", "message": ""}; results.append(res)
                try:
                    s = read_file(path)
                    res["kind"] = s["kind"]
                    if s["kind"] == "image":
                        h = _hash(path)
                        if h in old_images or h in seen:
                            res.update(status="duplicate", message="This screenshot was already uploaded."); continue
                        seen.add(h); images.append((res, path)); continue
                    res["key"] = s["key"]
                    if self._loaded(data, s) or (s["kind"], s["key"]) in seen:
                        res.update(status="duplicate", message=f"{self._label(s)} is already loaded, so it was skipped."); continue
                    self._continuity(data, s, [g[2] for g in good])
                    seen.add((s["kind"], s["key"])); good.append((res, path, s))
                except ReadError as e:
                    res["message"] = str(e)
                except Exception as e:                        # an unexpected layout must never reach the workbook
                    res["message"] = f"This file could not be read safely, so it was not used. ({type(e).__name__})"
            notes = []
            key = ai.get_key(self.root)
            pm_rows, topups, balance = self._read_images(key, images, data, notes)
            ok_images = [(r, p) for r, p in images if r["status"] == "added"]
            if not good and not ok_images:
                return {"results": results, "notes": notes, "saved": False}

            moves, log = [], []
            for res, path, s in good:
                dst = self._free(os.path.join(self.statements, FOLDERS[s["kind"]], self._filename(s)), moves)
                moves.append((path, dst)); log.append(self._logline(res, dst))
                res.update(status="added", message=f"{self._label(s)}: {s['check']}.")
            now = self.today()
            for res, path in ok_images:
                safe = re.sub(r"[^\w .()-]", "_", os.path.basename(res["name"]))
                dst = self._free(os.path.join(self.statements, FOLDERS["image"], f"{calendar.month_name[now.month]} {now.year}", safe), moves)
                moves.append((path, dst)); log.append(self._logline(res, dst))

            info = {}

            def change(d):
                before = d.get("selected_month"); fresh = []
                for _, _, s in sorted(good, key=lambda g: g[2]["kind"] == "hsbc"):      # cards first, so repayments can be matched
                    fresh += self._merge(d, s, uid)
                fresh += self._merge_payme(d, pm_rows, topups, uid)
                if balance is not None: d.setdefault("payme_balances", []).append({"date": now.isoformat(), "balance": balance, "upload": uid})
                self._guess(key, d, fresh, notes)
                for src, t in fresh:
                    if t.get("review"):
                        t["flag"] = True
                        t["note"] = f"{'AI guess' if t['review']['by'] == 'ai' else 'Not sorted yet'}, CONFIRM on the upload site. {t['review']['why']}"
                m = max([x["month"] for x in d["networth"]] + [x["month"] for x in d["investments"]], default=before)
                if before and m and m > before: d["selected_month"] = m
                d.setdefault("uploads", []).append({"id": uid, "when": datetime.datetime.now().isoformat(timespec="seconds"),
                                                    "files": log, "month_before": before})
                bc = payme.balance_check(d) if ok_images else None
                if bc and balance is not None:
                    notes.append(f"PayMe balance checked: the rows add up to HKD {bc['screen']:,.2f}, the same as your screen." if not bc["gap"] else self._gap_text(bc))
                info["to_check"] = sum(1 for _, t in fresh if t.get("review")); info["rows"] = len(fresh)
            try:
                self.commit(f"upload of {len(log)} file(s)", change, moves)
            except SaveError:
                for r in results:
                    if r["status"] == "added": r.update(status="error", message="Read correctly, but not saved.")
                raise
            return {"results": results, "notes": notes, "saved": True, **info}

    @staticmethod
    def _gap_text(b):
        return (f"PayMe does not add up. Your screen showed HKD {b['screen']:,.2f} but the saved rows give HKD {b['saved']:,.2f}, a gap of HKD {abs(b['gap']):,.2f}. "
                "A payment is missing or was misread. Check that the screenshots start at the newest payment and overlap.")

    def _logline(self, res, dst):
        return {"name": res["name"], "kind": res["kind"], "key": res.get("key"), "file": os.path.relpath(dst, self.root).replace("\\", "/")}

    @staticmethod
    def _label(s):
        return {"boc": "BOC card statement ", "hangseng": "Hang Seng card statement ", "hsbc": "HSBC statement ", "ibkr": "IBKR "}[s["kind"]] + (nice(s["key"]) if s["kind"] != "ibkr" else f"{calendar.month_name[int(s['key'][5:])]} {s['key'][:4]}")

    @staticmethod
    def _filename(s):
        return {"boc": f"{s['key']} BOC card.pdf", "hangseng": f"{s['key']} Hang Seng card.pdf", "hsbc": f"{s['key']} HSBC bank.pdf", "ibkr": f"{s['key']} IBKR activity.{s.get('ext', 'csv')}"}[s["kind"]]

    @staticmethod
    def _free(path, moves):
        base, ext = os.path.splitext(path); n = 2; taken = {d for _, d in moves}
        while os.path.exists(path) or path in taken:
            path = f"{base} ({n}){ext}"; n += 1
        return path

    def _image_hashes(self):
        out = set()
        for b, _, fs in os.walk(os.path.join(self.statements, FOLDERS["image"])):
            out |= {_hash(os.path.join(b, f)) for f in fs}
        return out

    @staticmethod
    def _loaded(data, s):
        if s["kind"] == "ibkr": return any(t["month"] == s["key"] for t in data["investments"])
        if s["kind"] in CARDS: return any(t["statement"] == s["key"] and card_of(t) == CARDS[s["kind"]] for t in data["card_statements"])
        return any(t["statement"] == s["key"] for t in data["bank_statements"])

    def _continuity(self, data, s, batch):
        """This statement must start exactly where the previous one ended."""
        if s["kind"] == "hsbc":
            ends = {t["statement"][:7]: t["closing"] for t in data["bank_statements"]}
            ends.update({b["key"][:7]: b["closing"] for b in batch if b["kind"] == "hsbc"})
            starts = {t["statement"][:7]: t["opening"] for t in data["bank_statements"]}
            starts.update({b["key"][:7]: b["opening"] for b in batch if b["kind"] == "hsbc"})
            a, z, ym = s["opening"], s["closing"], s["key"][:7]
        elif s["kind"] == "hangseng":
            hs = [t for t in data["card_statements"] if card_of(t) == "Hang Seng"]
            ends = {t["statement"][:7]: t["balance"] for t in hs}; ends.update({b["key"][:7]: b["balance"] for b in batch if b["kind"] == "hangseng"})
            starts = {t["statement"][:7]: t["opening"] for t in hs}; starts.update({b["key"][:7]: b["opening"] for b in batch if b["kind"] == "hangseng"})
            a, z, ym = s["opening"], s["balance"], s["key"][:7]
        elif s["kind"] == "ibkr":
            ends = {t["month"]: t["end"] for t in data["investments"]}; ends.update({b["key"]: b["investment"]["end"] for b in batch if b["kind"] == "ibkr"})
            starts = {t["month"]: t["start"] for t in data["investments"]}; starts.update({b["key"]: b["investment"]["start"] for b in batch if b["kind"] == "ibkr"})
            a, z, ym = s["investment"]["start"], s["investment"]["end"], s["key"]
        else:
            return
        p, n = add_month(ym, -1), add_month(ym)
        if p in ends and abs(ends[p] - a) > 0.01:
            raise ReadError(f"{self._label(s)} starts at {a:,.2f}, but the month before ended at {ends[p]:,.2f}. Not saved.")
        if n in starts and abs(starts[n] - z) > 0.01:
            raise ReadError(f"{self._label(s)} ends at {z:,.2f}, but the month after starts at {starts[n]:,.2f}. Not saved.")

    def ibkr_missing(self, d):
        return [c["month"] for r in self.tracker(d)["rows"] if r["name"] == "IBKR" for c in r["missing"]]

    def fetch_ibkr(self):
        """Downloads every finished month that is missing, then treats the reports like any other upload."""
        with self.lock:
            conf, months = ibkr.settings(self.root), self.ibkr_missing(self.load())
            if not conf or not ibkr.passed(self.root): raise SaveError("The IBKR connection is not set up yet. Run Test IBKR Download first.")
            if not months: raise SaveError("Every finished IBKR month is already loaded.")
            if self.excel_open(): raise SaveError("Finance.xlsx is open in Excel. Close it, then try again. Nothing was changed.")
            with tempfile.TemporaryDirectory() as tmp:
                files = []
                for m in months[:3]:                               # stays under IBKR's request limit
                    p = os.path.join(tmp, m)
                    try: raw = ibkr.fetch(conf, m, self.today())
                    except ibkr.IBKRError as e: raise SaveError(f"IBKR {m}: {e} Nothing was changed.")
                    with open(p, "wb") as f: f.write(raw)
                    files.append((f"IBKR {calendar.month_name[int(m[5:])]} {m[:4]}", p))
                return self.upload(files)

    # ---- merging
    @staticmethod
    def _review(t, sure, why, kind, keyword="", remember=False):
        if not sure:
            t["review"] = {"category": t.get("category"), "why": why, "by": "rule", "kind": kind, "keyword": keyword, "remember": remember}
            if "type" in t: t["review"]["type"] = t["type"]

    def _merge(self, d, s, uid):
        fresh, tag = [], {"upload": uid}
        if s["kind"] in CARDS:
            tag["card"] = CARDS[s["kind"]]
            d["card_statements"].append({"statement": s["key"], "new_charges": s["new_charges"], "rebates": s["rebates"], "balance": s["balance"],
                                         **({"opening": s["opening"]} if "opening" in s else {}), **tag})
            for r in s["rows"]:
                v, sure, why = rules.card(r, d)
                a = int(r["amount"]) if v.get("octopus") and r["amount"] == int(r["amount"]) else r["amount"]
                t = {"id": uuid.uuid4().hex[:10], "date": r["date"], "statement": s["key"], "desc": r["desc"], "amount": a, **v, **tag}
                self._review(t, sure, why, "merchant", r["merchant"], why == "New merchant.")
                d["card"].append(t); fresh.append(("card", t))
        elif s["kind"] == "hsbc":
            d["bank_statements"].append({"statement": s["key"], "opening": s["opening"], "closing": s["closing"], **tag})
            d["networth"] = [t for t in d["networth"] if t["month"] != s["networth"]["month"]] + [{**s["networth"], **tag}]
            for r in s["rows"]:
                v, sure, why = rules.bank(r, d)
                t = {"id": uuid.uuid4().hex[:10], "date": r["date"], "statement": s["key"], "desc": r["desc"],
                     "deposit": r["deposit"], "withdrawal": r["withdrawal"], "note": "", **v, **tag}
                self._review(t, sure, why, "person", re.sub(r"\s+[A-Z]*\d[\w-]{5,}$", "", r["desc"]))
                d["bank"].append(t); fresh.append(("bank", t))
        else:
            d["investments"].append({**s["investment"], **tag}); d["holdings"].append({**s["holdings"], **tag})
        return fresh

    def _merge_payme(self, d, rows, topups, uid):
        fresh = []
        for r in payme.new_only(rows, d["payme"]):
            v, sure, why = rules.payme(r, d)
            a = int(r["amount"]) if r["amount"] == int(r["amount"]) else r["amount"]
            t = {"id": uuid.uuid4().hex[:10], "date": r["date"], "who": r["who"], "memo": r["memo"], "amount": a, "note": "", **v, "upload": uid}
            self._review(t, sure, why, "merchant" if r["kind"] == "business" else "person", r["who"], r["kind"] == "business")
            d["payme"].append(t); fresh.append(("payme", t))
        dates = sorted(r["date"] for r in rows + topups)
        if dates:
            d.setdefault("payme_windows", []).append({"from": dates[0], "to": dates[-1], "upload": uid})
            have = [(t["date"], t["amount"]) for t in d.get("payme_topups", [])]
            for t in topups:
                k = (t["date"], t["amount"])
                if k in have: have.remove(k)
                else: d.setdefault("payme_topups", []).append({"date": t["date"], "amount": t["amount"], "upload": uid})
        return fresh

    def _read_images(self, key, images, data, notes):
        if not images: return [], [], None
        if not key:
            for r, _ in images: r["message"] = "PayMe screenshots need an AI key. Add it to api-key.txt, then upload again."
            return [], [], None
        read, balances = [], []
        from concurrent.futures import ThreadPoolExecutor

        def one(p):
            try: return ai.read_payme(key, p)
            except ai.AIError as e: return e
        with ThreadPoolExecutor(4) as ex:
            for (res, _), out in zip(images, ex.map(one, [p for _, p in images])):
                if isinstance(out, Exception): res["message"] = str(out)
                else:
                    read.append(out["rows"]); balances.append(out["balance"]); res.update(status="added", message=f"{len(out['rows'])} rows read.")
        # saved top-ups help to date the top rows as well
        known = data["payme"] + [{"who": "Top up", "date": t["date"], "amount": t["amount"]} for t in data.get("payme_topups", [])]
        rows, warn = payme.stitch(read, known)
        notes += warn
        seen = {round(b, 2) for b in balances if b is not None}
        if read and len(seen) != 1:
            notes.append("The PayMe balance was not checked, because the screenshots show " + ("no balance." if not seen else "different balances. Take them all in one go."))
        return [r for r in rows if r["kind"] != "topup"], [r for r in rows if r["kind"] == "topup"], (seen.pop() if len(seen) == 1 else None)

    def _guess(self, key, d, fresh, notes):
        items = []
        for src, t in fresh:
            sig = t["amount"] if src == "payme" else -t["amount"] if src == "card" else (t["deposit"] or 0) - (t["withdrawal"] or 0)
            memo = src == "payme" and not t.get("review") and t["category"] == "Food" and len(re.sub(r"\W", "", t["memo"])) >= 3
            if t.get("review") or memo:
                items.append({"id": t["id"], "source": {"card": "credit card", "bank": "bank transfer", "payme": "PayMe"}[src],
                              "text": t["desc"] if src != "payme" else f"{t['who']}: {t['memo']}", "amount": sig, "date": t["date"]})
        if not items: return
        if not key:
            if any(t.get("review") for _, t in fresh): notes.append("No AI key yet, so unknown items were not guessed. Sort them in the list below.")
            return
        hints = [(k, c) for k, c, _ in rules._split(d)[0]]
        try:
            ans = ai.guess(key, items, hints)
        except ai.AIError as e:
            notes.append(f"Unknown items were not guessed: {e}"); return
        for src, t in fresh:
            if t["id"] not in ans: continue
            cat, why = ans[t["id"]]
            if not t.get("review"):
                if cat in ("Food", "Other"): continue           # agrees with your friend = Food rule
                t["category"] = cat; self._review(t, False, "", "person", t["who"])
            if src == "bank" and t["type"] not in ("Spending", "Reimbursement"): continue
            t["category"] = t["review"]["category"] = cat
            t["review"].update(by="ai", why=f"{t['review']['why']} {why}".strip())

    # ------------------------------------------------------------ review
    def confirm(self, answers):
        """answers: [{id, choice, remember, keyword}]. choice is a category, 'Transfer' or 'Income'."""
        by = {a["id"]: a for a in answers}; done = []

        def change(d):
            learn = []                                               # your own choices first, rules after
            for src, t in self.pending(d):
                a = by.get(t.get("id"))
                if not a: continue
                c = a["choice"]; allowed = rules.CATS + {"card": [], "payme": ["Transfer"], "bank": ["Transfer", "Income"]}[src]
                if c not in allowed: raise SaveError("That category does not exist.")
                rv = t["review"]
                if src == "bank":
                    if c in ("Transfer", "Income"): t["type"], t["category"] = c, None
                    else: t["type"], t["category"] = ("Reimbursement" if t.get("deposit") is not None else "Spending"), c
                else: t["category"] = c
                self._settle(src, t, "Confirmed by you."); done.append(t["id"])
                if a.get("remember") and c in rules.CATS:
                    learn.append((src, t, (a.get("keyword") or rv.get("keyword") or "").strip(), c))
            for x in learn: self._learn(d, *x)
            if not done: raise SaveError("Those items were already sorted.")
        self.commit(f"checking {len(by)} item(s)", change)
        return len(done)

    def _learn(self, d, src, t, kw, cat):
        text = t["desc"] if src != "payme" else f"{t['who']} {t['memo']}"
        if len(rules.flat(kw)) < 3 or rules.flat(kw) not in rules.flat(text):
            raise SaveError(f"'{kw}' must be at least 3 characters and appear in '{text}'.")
        name = f"PayMe: {kw}" if src == "payme" else kw
        note = ("Bank: " if src == "bank" else "") + f"Confirmed by you on {nice(self.today().isoformat())}"
        d["rules"] = [r for r in d["rules"] if rules.flat(r[0]) != rules.flat(name)] + [[name, cat, note]]
        fn = {"card": rules.card, "bank": rules.bank, "payme": rules.payme}[src]
        for s, o in self.pending(d):                              # the same merchant elsewhere in the list
            if s != src: continue
            v, sure, _ = fn(o, d)
            if sure and v.get("category") == cat:
                o.update({k: x for k, x in v.items() if k in ("category", "type")}); self._settle(s, o, "Matched the rule you just confirmed.")

    # ------------------------------------------------------------ undo
    def undo(self):
        with self.lock:
            ups = self.load().get("uploads", [])
            if not ups: raise SaveError("There is no upload to undo.")
            u = ups[-1]; uid = u["id"]

            def change(d):
                for k in ("card", "bank", "payme", "card_statements", "bank_statements", "investments", "holdings", "networth", "payme_windows", "payme_topups", "payme_balances"):
                    if k in d: d[k] = [t for t in d[k] if t.get("upload") != uid]
                d["uploads"] = [x for x in d["uploads"] if x["id"] != uid]
                if u.get("month_before"): d["selected_month"] = u["month_before"]
            self.commit(f"undo of upload {uid}", change)
            aside = os.path.join(self.private, "undone", uid); os.makedirs(aside, exist_ok=True)
            for f in u["files"]:                                     # set aside, not deleted
                p = os.path.join(self.root, *f["file"].split("/"))
                if os.path.exists(p): shutil.move(p, self._free(os.path.join(aside, os.path.basename(p)), []))
            return len(u["files"])

    # ------------------------------------------------------------ what the page shows
    def state(self, month=None):
        d = self.load()
        months = sorted({x["month"] for x in d["networth"]} | {x["month"] for x in d["investments"]} | {t["date"][:7] for k in ("card", "payme") for t in d[k]}, reverse=True)
        first = min((x["month"] for x in d["networth"]), default=None)
        months = [m for m in months if not first or m >= first]
        month = month if month in months else d.get("selected_month") if d.get("selected_month") in months else (months[0] if months else None)
        ups = d.get("uploads", [])
        return {"months": months, "month": month, "summary": self.summary(d, month) if month else None, "tracker": self.tracker(d),
                "ibkr_fetch": self.ibkr_missing(d) if ibkr.settings(self.root) and ibkr.passed(self.root) else [],
                "payme_balance": self._balance_state(d), "gaps": self.payme_gaps(d), "review": self._review_list(d), "categories": rules.CATS, "excel_open": self.excel_open(),
                "ai": ai.provider(ai.get_key(self.root)) if ai.get_key(self.root) else None, "last_upload": {"when": ups[-1]["when"], "files": [f["name"] for f in ups[-1]["files"]]} if ups else None}

    def _balance_state(self, d):
        b = payme.balance_check(d)
        return b and {"ok": not b["gap"], "text": f"PayMe balance matches your screen: HKD {b['screen']:,.2f} on {nice(b['date'])}." if not b["gap"] else self._gap_text(b)}

    def _review_list(self, d):
        out = []
        for src, t in self.pending(d):
            amt = t["amount"] if src == "payme" else -t["amount"] if src == "card" else (t["deposit"] or 0) - (t["withdrawal"] or 0)
            rv = t["review"]
            out.append({"id": t["id"], "src": src, "date": t["date"], "text": t["desc"] if src != "payme" else t["who"] + (f" ({t['memo']})" if t["memo"] else ""),
                        "amount": amt, "choice": t["category"] if t.get("category") else t.get("type"), "why": rv["why"], "by": rv["by"],
                        "kind": rv["kind"], "keyword": rv.get("keyword", ""), "remember": rv.get("remember", False)})
        return sorted(out, key=lambda x: (x["kind"] != "person", -abs(x["amount"])))

    def tracker(self, d):
        today, out = self.today(), []
        cur = today.isoformat()[:7]

        def track(name, have, day, lag, ended=None):
            if not have: return
            m, cells = min(have), []
            while m <= cur and not (ended and m > add_month(ended)):
                y, mo = map(int, m.split("-"))
                due = datetime.date(y, mo, min(day, calendar.monthrange(y, mo)[1])) if lag == 0 else datetime.date(*map(int, add_month(m).split("-")), 1)
                cells.append({"month": m, "status": "loaded" if m in have else "optional" if ended and m > ended else "missing" if today >= due + datetime.timedelta(days=1) else "later",
                              "due": nice(due.isoformat())})
                m = add_month(m)
            out.append({"name": name, "cells": [c for c in cells if c["month"] > add_month(cur, -6)], "missing": [c for c in cells if c["status"] == "missing"]})
        cs, bs = d["card_statements"], d["bank_statements"]
        for n in CARDS.values():
            mine = [t["statement"] for t in cs if card_of(t) == n]
            track(n + " card", {x[:7] for x in mine}, int(max(mine)[8:]) if mine else 1, 0, d.get("cards_ended", {}).get(n))
        track("HSBC bank", {t["statement"][:7] for t in bs}, int(max(t["statement"] for t in bs)[8:]) if bs else 1, 0)
        track("IBKR", {t["month"] for t in d["investments"]}, 1, 1)
        last = max([t["date"] for t in d["payme"]] + [w["to"] for w in d.get("payme_windows", [])], default=None)
        if last:                                                   # PayMe has no statement, so each month is judged by how far the rows reach
            days, m, cells = (today - datetime.date.fromisoformat(last)).days, min(t["date"] for t in d["payme"])[:7], []
            while m <= cur:
                y, mo = map(int, m.split("-")); end = datetime.date(y, mo, calendar.monthrange(y, mo)[1])
                if last >= (end - datetime.timedelta(days=2)).isoformat(): st, lab = "loaded", None
                elif last[:7] == m: st, lab = ("missing" if m < cur or days > 14 else "partial"), f"To {int(last[8:])} {MN[mo]}"
                else: st, lab = ("missing", None) if m < cur or days > 14 else ("later", "Not yet")
                cells.append({"month": m, "status": st, "label": lab, "due": ""}); m = add_month(m)
            out.append({"name": "PayMe", "cells": [c for c in cells if c["month"] > add_month(cur, -6)], "missing": [c for c in cells if c["status"] == "missing"]})
        return {"rows": out, "payme_to": nice(last) if last else None, "payme_days": (today - datetime.date.fromisoformat(last)).days if last else None}

    @staticmethod
    def payme_gaps(d):
        """Top-ups the bank shows inside a screenshot period, but the screenshots do not. Usually a missed screenshot."""
        left = [(t["date"], round(t["amount"], 2)) for t in d.get("payme_topups", [])]; gaps = []
        near = lambda a, b: abs((datetime.date.fromisoformat(a) - datetime.date.fromisoformat(b)).days) <= 1
        for t in d["bank"]:
            if not t["desc"].upper().startswith("TO PAYME") or not any(w["from"] < t["date"] < w["to"] for w in d.get("payme_windows", [])): continue
            hit = next((x for x in left if x[1] == round(t["withdrawal"], 2) and near(x[0], t["date"])), None)
            if hit: left.remove(hit)
            else: gaps.append({"date": nice(t["date"]), "amount": t["withdrawal"]})
        return gaps

    @staticmethod
    def summary(d, month):
        """Same arithmetic as the workbook's Dashboard."""
        cat = dict.fromkeys(rules.CATS, 0.0); spend = income = 0.0
        share = d.get("octopus_commute_share", 0.3)

        def add(c, a):
            nonlocal spend
            spend += a
            if c in cat: cat[c] += a
        for t in d["card"]:
            if t["date"][:7] != month: continue
            if t.get("octopus"): add("Commute", t["amount"] * share); add("Food", t["amount"] * (1 - share))
            else: add(t.get("category"), t["amount"])
        for t in d["payme"]:
            if t["date"][:7] == month and t.get("category") != "Transfer": add(t.get("category"), -t["amount"])
        for t in d["bank"]:
            if (t.get("month_override") or t["date"][:7]) != month: continue
            if t["type"] == "Income": income += t.get("deposit") or 0
            elif t["type"] == "Spending": add(t.get("category"), (t.get("withdrawal") or 0) - (t.get("deposit") or 0))
            elif t["type"] == "Reimbursement": add(t.get("category"), -(t.get("deposit") or 0))
        target = {}
        for p in sorted(d.get("target_periods", []), key=lambda p: p["from"]):
            if p["from"] <= month: target.update({k: v for k, v in p["targets"].items() if v is not None})
        shown = [c for c in d.get("budget_categories", rules.CATS)]
        budget = sum(target.get(c, 0) for c in shown); inb = sum(cat[c] for c in shown if target.get(c, 0) > 0)

        def worth(m):
            n = next((t for t in d["networth"] if t["month"] == m), None); i = next((t for t in d["investments"] if t["month"] == m), None)
            return None if not n or not i else n["hkd"] + n["fcy"] + n["mpf"] + i["end"]
        now, prev = worth(month), worth(add_month(month, -1))
        iv = next((t for t in d["investments"] if t["month"] == month), None)
        full, after = bool(d["card_statements"]), add_month(month)     # every card in use must have the statement that closes the month
        for n in {card_of(t) for t in d["card_statements"]}:
            got = {t["statement"][:7] for t in d["card_statements"] if card_of(t) == n}; end = d.get("cards_ended", {}).get(n)
            if after >= min(got) and not (end and after > end) and after not in got: full = False
        return {"spend": round(spend, 2), "income": round(income, 2), "budget": budget, "left": round(budget - inb, 2) if budget else None,
                "networth": round(now, 2) if now else None, "networth_change": round(now - prev, 2) if now and prev else None,
                "portfolio": round(iv["end"], 2) if iv else None, "twr": iv["twr"] if iv else None, "reinvest": d.get("budget_targets", {}).get(month, {}).get("reinvest"),
                "deposits": iv["deposits"] if iv else 0, "card_complete": full,
                "categories": [{"name": c, "spent": round(v, 2), "target": target.get(c)} for c, v in cat.items() if abs(v) > 0.004 or target.get(c)]}


def _hash(path):
    with open(path, "rb") as f:
        return hashlib.sha256(f.read()).hexdigest()
