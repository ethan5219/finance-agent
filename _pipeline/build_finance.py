"""Rebuilds Finance.xlsx from finance_data.json.
Usage: python build_finance.py [finance_data.json] [output.xlsx]
Never edit the workbook by hand for data that lives in the JSON; change the JSON and rebuild.
"""
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter as L

F = "Arial"
base = Font(name=F, size=10)
bold = Font(name=F, size=10, bold=True)
title = Font(name=F, size=14, bold=True)
hdr = Font(name=F, size=10, bold=True, color="FFFFFF")
inp = Font(name=F, size=10, color="0000FF")
hfill = PatternFill("solid", fgColor="1F3864")
sfill = PatternFill("solid", fgColor="D9E1F2")
ifill = PatternFill("solid", fgColor="F2F2F2")
yfill = PatternFill("solid", fgColor="FFFF00")
NUM = '#,##0.00;(#,##0.00);-'
PCT = '0.0%;(0.0%);-'
thin = Side(style="thin", color="BFBFBF")

import json, os, sys
HERE = os.path.dirname(os.path.abspath(__file__))
DATA_PATH = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "finance_data.json")
OUT_PATH = sys.argv[2] if len(sys.argv) > 2 else os.path.join(HERE, "Finance.xlsx")
DATA = json.load(open(DATA_PATH, encoding="utf-8"))
def D(x):
    y, m, d = map(int, x.split("-")); return date(y, m, d)
MONTHNAME = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
PMEND = 1505   # last usable row on the PayMe sheet

wb = Workbook()

def setup(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[L(i)].width = w
    ws.sheet_view.showGridLines = False

def header(ws, row, labels, col=1):
    for i, t in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=t)
        c.font = hdr; c.fill = hfill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

def put(ws, ref, v, font=base, fmt=None, fill=None):
    c = ws[ref]; c.value = v; c.font = font
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    return c

def plain(ws, *refs):
    """Text that came from a statement or another person must never run as a formula, even if it starts with '='."""
    for ref in refs:
        c = ws[ref]
        if isinstance(c.value, str) and c.value.startswith("="):
            c.data_type = "s"; c.quotePrefix = True

def flag(ws, ref, text):
    c = ws[ref]; c.value = text
    c.font = Font(name=F, size=10, bold=True); c.fill = yfill

MONTHF = '=IF(A{r}="","",YEAR(A{r})&"-"&TEXT(MONTH(A{r}),"00"))'
CATS = ["Food", "Commute", "Gym", "Clothing", "Personal care", "Shopping", "Entertainment", "Travel",
        "Learning & Improvement", "Subscriptions", "Cash", "Fees", "Rebates & Refunds", "Other"]

# ---------------- Rules ----------------
ru = wb.active; ru.title = "Rules"
setup(ru, [26, 12, 3, 26, 3, 30, 26, 46])
put(ru, "A1", "Rules & settings", title)
put(ru, "A3", "Octopus split", bold, fill=sfill); put(ru, "B3", None, fill=sfill)
put(ru, "A4", "Commute share"); put(ru, "B4", DATA.get("octopus_commute_share", 0.3), inp, '0%', ifill)
put(ru, "A5", "Food share"); put(ru, "B5", "=1-B4", base, '0%')
put(ru, "A6", "Source: your estimate. Change B4 and every Octopus row updates.", Font(name=F, size=9, italic=True))
header(ru, 3, ["Categories"], 4)
for i, c in enumerate(CATS):
    put(ru, f"D{4+i}", c)
header(ru, 3, ["Keyword in description", "Category", "Note"], 6)
rules = [tuple(x) for x in DATA["rules"]]
for i, r in enumerate(rules):
    for j, v in enumerate(r):
        put(ru, f"{L(6+j)}{4+i}", v); plain(ru, f"{L(6+j)}{4+i}")


# ---------------- Transactions ----------------
tx = wb.create_sheet("Transactions")
setup(tx, [12, 10, 12, 12, 44, 14, 24, 40])
header(tx, 1, ["Date", "Month", "Source", "Statement", "Description", "Amount (HKD)", "Category", "Note"])
tx.freeze_panes = "A2"
r = 2
def txrow(d, stm, desc, amt, cat, note="", fg=False, card="BOC Visa"):
    global r
    put(tx, f"A{r}", d, base, "dd-mmm-yy"); put(tx, f"B{r}", MONTHF.format(r=r))
    put(tx, f"C{r}", card); put(tx, f"D{r}", stm); put(tx, f"E{r}", desc)
    put(tx, f"F{r}", amt, base, NUM); put(tx, f"G{r}", cat); put(tx, f"H{r}", note)
    if fg: flag(tx, f"H{r}", note)
    plain(tx, f"E{r}", f"G{r}", f"H{r}")
    r += 1
for t in sorted(DATA["card"], key=lambda t: t["date"], reverse=True):
    dt = D(t["date"])
    if t.get("octopus"):
        a = f'{t["amount"]:g}'
        txrow(dt, t["statement"], "OCTOPUS AUTO ADDING VALUE (commute share)", f"={a}*Rules!$B$4", "Commute", f"HKD {a} top-up x commute share", card=t.get("card", "BOC Visa"))
        txrow(dt, t["statement"], "OCTOPUS AUTO ADDING VALUE (food share)", f"={a}*Rules!$B$5", "Food", f"HKD {a} top-up x food share", card=t.get("card", "BOC Visa"))
    else:
        txrow(dt, t["statement"], t["desc"], t["amount"], t.get("category"), t.get("note", ""), t.get("flag", False), t.get("card", "BOC Visa"))
TXN = r - 1
dvc = DataValidation(type="list", formula1=f"=Rules!$D$4:$D${3+len(CATS)}", allow_blank=True)
tx.add_data_validation(dvc); dvc.add(f"G2:G2000")
tx.auto_filter.ref = f"A1:H{TXN}"

# ---------------- PayMe ----------------
pm = wb.create_sheet("PayMe")
setup(pm, [12, 10, 40, 14, 24, 40])
put(pm, "A1", "PayMe manual entries", title)
put(pm, "A2", "Fill in the grey cells. Positive amount = you paid. Negative amount = a friend paid you back (use the category of the bill they are repaying, so it nets off).")
put(pm, "A3", "Format example: 18-Sep-26 | Genki split from Alex | -290.00 | Food", Font(name=F, size=9, italic=True))
header(pm, 5, ["Date", "Month", "Description", "Amount (HKD)", "Category", "Note"])
pm.freeze_panes = "A6"
for rr in range(6, PMEND + 1):
    put(pm, f"A{rr}", None, inp, "dd-mmm-yy", ifill)
    put(pm, f"B{rr}", MONTHF.format(r=rr))
    put(pm, f"C{rr}", None, inp, None, ifill)
    put(pm, f"D{rr}", None, inp, NUM, ifill)
    put(pm, f"E{rr}", None, inp, None, ifill)
    put(pm, f"F{rr}", None, inp, None, ifill)
dv2 = DataValidation(type="list", formula1=f"=Rules!$D$4:$D${3+len(CATS)}", allow_blank=True)
pm.add_data_validation(dv2); dv2.add(f"E6:E{PMEND}")

TXA, TXM, TXC, TXS = "Transactions!$F:$F", "Transactions!$B:$B", "Transactions!$G:$G", "Transactions!$D:$D"
PMA, PMM, PMC = "PayMe!$D$6:$D$1505", "PayMe!$B$6:$B$1505", "PayMe!$E$6:$E$1505"
BKA, BKM, BKC = "Bank!$I$2:$I$500", "Bank!$B$2:$B$500", "Bank!$H$2:$H$500"

# ---------------- Reinvest (was Budget) ----------------
bu = wb.create_sheet("Reinvest")
setup(bu, [12, 16, 18, 16, 16, 22])
put(bu, "A1", "Monthly reinvest target", title)
put(bu, "A2", "Income fills itself in from the Bank sheet (salary + interest + family support). You only type the grey cell: how much you commit to reinvest. Spendable is what is left.")
header(bu, 4, ["Month", "Income (HKD)", "Reinvest target", "Spendable", "Actual spend", "Income minus actual spend"])
bu.row_dimensions[4].height = 30
months = [f"{y}-{m:02d}" for y, m in [(2026, k) for k in range(7, 13)] + [(2027, k) for k in range(1, 13)]]
for i, mth in enumerate(months):
    rr = 5 + i
    put(bu, f"A{rr}", mth)
    put(bu, f"B{rr}", f'=SUMIFS(Bank!$E$2:$E$500,{BKM},A{rr},Bank!$G$2:$G$500,"Income")', base, NUM)
    put(bu, f"C{rr}", None, inp, NUM, ifill)
    put(bu, f"D{rr}", f'=IF(B{rr}=0,"",B{rr}-C{rr})', base, NUM)
    put(bu, f"E{rr}", f'=SUMIFS({TXA},{TXM},A{rr})-SUMIFS({PMA},{PMM},A{rr})+SUMIFS({PMA},{PMM},A{rr},{PMC},"Transfer")+SUMIFS({BKA},{BKM},A{rr})', base, NUM)
    put(bu, f"F{rr}", f'=IF(B{rr}=0,"",B{rr}-E{rr})', base, NUM)
BUL = 4 + len(months)
for mth, t in DATA.get("budget_targets", {}).items():
    if mth in months and t.get("reinvest") is not None:
        bu[f"C{5 + months.index(mth)}"].value = t["reinvest"]
put(bu, f"A{BUL+2}", "Income minus actual spend = the most you could have reinvested that month. Use it to pick a realistic target.", Font(name=F, size=9, italic=True))
bu.freeze_panes = "B5"

# ---------------- Investments ----------------
iv = wb.create_sheet("Investments")
setup(iv, [12, 15, 15, 15, 15, 13, 13, 12, 14, 12, 11, 14])
put(iv, "A1", "IBKR monthly performance (HKD, base currency)", title)
put(iv, "A2", "Source: IBKR Activity Statement CSV, sections Net Asset Value and Change in NAV. One row is appended each month.", Font(name=F, size=9, italic=True))
header(iv, 4, ["Month", "Start NAV", "End NAV", "Deposits / withdrawals", "Mark-to-market", "Dividends", "Withholding tax", "Interest", "Other (FX, accruals)", "Check (should be 0)", "TWR (IBKR)", "Net investment gain"])
iv.row_dimensions[4].height = 30
INV = sorted(DATA["investments"], key=lambda t: t["month"], reverse=True)
IVN = len(INV); IVROW = {}
for k, t in enumerate(INV):
    rr = 5 + k; IVROW[t["month"]] = rr
    vv = [t["month"], t["start"], t["end"], t["deposits"], t["mtm"], t["dividends"], t["wht"], t["interest"], t["other"]]
    for j, v in enumerate(vv):
        put(iv, f"{L(1+j)}{rr}", v, base, NUM if j else None)
    put(iv, f"J{rr}", f"=ROUND(B{rr}+SUM(D{rr}:I{rr})-C{rr},2)", base, NUM)
    put(iv, f"K{rr}", t["twr"], base, '0.00%;(0.00%);-')
    put(iv, f"L{rr}", f"=SUM(E{rr}:I{rr})", base, NUM)
for k, t in enumerate(DATA.get("investment_notes", [])):
    put(iv, f"A{5 + IVN + 1 + k}", t, Font(name=F, size=9, italic=True))
iv.freeze_panes = "B5"

# ---------------- Holdings ----------------
ho = wb.create_sheet("Holdings")
setup(ho, [10, 9, 32, 10, 13, 13, 12, 13, 13, 10, 10, 16])
put(ho, "A1", "IBKR holdings at month end", title)
put(ho, "A2", "Source: IBKR Activity Statement CSV, sections Open Positions and Mark-to-Market Performance Summary. Prices in USD; month P/L in HKD.", Font(name=F, size=9, italic=True))
header(ho, 4, ["Month", "Symbol", "Description", "Quantity", "Cost basis (USD)", "Close price (USD)", "Value (USD)", "Unrealised P/L (USD)", "Unrealised P/L %", "Weight", "", "Month P/L (HKD)"])
ho.row_dimensions[4].height = 30
HOLD = sorted(DATA["holdings"], key=lambda t: t["month"], reverse=True)
GRH = '[Color10]+#,##0.00;[Red]-#,##0.00;-'
rr = 5; h0 = h1 = 5
for bi, blk in enumerate(HOLD):
    if bi == 0: h0 = rr
    for x in blk["rows"]:
        put(ho, f"A{rr}", blk["month"]); put(ho, f"B{rr}", x["symbol"], bold); put(ho, f"C{rr}", x["desc"]); plain(ho, f"B{rr}", f"C{rr}")
        put(ho, f"D{rr}", x["qty"], base, '0.0000'); put(ho, f"E{rr}", x["cost_basis"], base, NUM); put(ho, f"F{rr}", x["close"], base, NUM)
        put(ho, f"G{rr}", f"=D{rr}*F{rr}", base, NUM); put(ho, f"H{rr}", f"=G{rr}-E{rr}", base, GRH)
        put(ho, f"I{rr}", f"=IF(E{rr}=0,0,H{rr}/E{rr})", base, '[Color10]+0.0%;[Red]-0.0%;-')
        put(ho, f"J{rr}", f"=G{rr}/SUMIFS($G:$G,$A:$A,A{rr})", base, PCT)
        if "month_pl" in x:
            put(ho, f"L{rr}", x["month_pl"], base, GRH)
        else:   # estimate: IBKR contribution % x that month's start NAV
            put(ho, f"L{rr}", f'={x["contribution_pct"]}/100*Investments!$B${IVROW[blk["month"]]}', base, GRH)
        rr += 1
    if bi == 0: h1 = rr - 1
if DATA.get("holdings_note"): flag(ho, "A3", DATA["holdings_note"])
ho.freeze_panes = "A5"
_y, _m = HOLD[0]["month"].split("-")
ch = BarChart(); ch.type = "bar"; ch.title = f"Holdings by value (USD), {MONTHNAME[int(_m) - 1]} {_y}"; ch.legend = None
ch.add_data(Reference(ho, min_col=7, min_row=h0, max_row=h1), titles_from_data=False)
ch.set_categories(Reference(ho, min_col=2, min_row=h0, max_row=h1))
ch.height = 9; ch.width = 16
ho.add_chart(ch, "N4")

# ---------------- Reconciliation ----------------
rc = wb.create_sheet("Reconciliation")
setup(rc, [14, 12, 18, 18, 18, 18, 12])
put(rc, "A1", "Statement reconciliation", title)
put(rc, "A2", "Ledger totals must match the statement. Any non-zero difference means a line was missed or mis-keyed.", Font(name=F, size=9, italic=True))
header(rc, 4, ["Statement date", "Source", "New charges (statement)", "Rebates (statement)", "Debits in ledger", "Credits in ledger", "Difference"])
rc.row_dimensions[4].height = 30
CST = sorted(DATA["card_statements"], key=lambda t: (t["statement"], t.get("card", "BOC Visa")), reverse=True)
TXK = "Transactions!$C:$C"   # which card
for k, t in enumerate(CST):
    rr = 5 + k
    put(rc, f"A{rr}", t["statement"]); put(rc, f"B{rr}", t.get("card", "BOC Visa"))
    put(rc, f"C{rr}", t["new_charges"], inp, NUM); put(rc, f"D{rr}", t["rebates"], inp, NUM)
    put(rc, f"E{rr}", f'=SUMIFS({TXA},{TXS},A{rr},{TXK},B{rr},{TXA},">0")', base, NUM)
    put(rc, f"F{rr}", f'=SUMIFS({TXA},{TXS},A{rr},{TXK},B{rr},{TXA},"<0")', base, NUM)
    put(rc, f"G{rr}", f"=ROUND(E{rr}-C{rr}+F{rr}-D{rr},2)", base, NUM)
RCR = 5 + len(CST) + 1
put(rc, f"A{RCR}", "Source: card statements. BOC: 'New Charges' box. Hang Seng: retail purchase, cash advance, fees and charges. Plus rebate and gift-point credit lines. Card repayments and odd cents are not spending and are excluded.", Font(name=F, size=9, italic=True))
RCR += 2


from openpyxl.chart import DoughnutChart
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import FormulaRule

INK = "2D3436"
def fnt(size=10, b=False, color=INK, i=False):
    return Font(name=F, size=size, bold=b, color=color, italic=i)
def fl(c): return PatternFill("solid", fgColor=c)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center")

# ---- icons + colours for categories
ICONS = ["🍜", "🚇", "🏋️", "👕", "💈", "🛍️", "🎉", "✈️", "📚", "📱", "💵", "🧾", "💸", "📦"]
CCOL = ["FF6B6B", "4D96FF", "6BCB77", "F9A826", "C77DFF", "FF8FAB", "E84393", "0984E3", "1ABC9C", "5C7AEA", "00B894", "95A5A6", "2ECC71", "B2BEC3"]
ru.column_dimensions["E"].width = 6
header(ru, 3, ["Icon"], 5)
for i, ic in enumerate(ICONS):
    c = put(ru, f"E{4+i}", ic); c.alignment = CENTER

# ---- theme the data sheets
THEME = {"Transactions": ("FF6B6B", "🧾 "), "PayMe": ("1ABC9C", "📲 "), "Reinvest": ("F9A826", "📥 "),
         "Investments": ("6C5CE7", "📈 "), "Holdings": ("4D96FF", "💼 "), "Reconciliation": ("636E72", "✅ "), "Rules": ("2D3436", "⚙️ ")}
for name, (col, ic) in THEME.items():
    ws = wb[name]; ws.sheet_properties.tabColor = col
    for row in ws.iter_rows():
        for c in row:
            if c.fill is not None and c.fill.fgColor is not None and c.fill.fgColor.rgb == "001F3864":
                c.fill = fl(col)
    if name != "Transactions":
        ws["A1"].value = ic + ws["A1"].value
        ws["A1"].font = fnt(16, True, col)
        ws.row_dimensions[1].height = 26
band = fl("FFF5F5")
for rr in range(2, TXN + 1):
    if rr % 2 == 0:
        for col in "ABCDEFGH":
            c = tx[f"{col}{rr}"]
            if c.fill.fgColor.rgb != "00FFFF00": c.fill = band
GR = '[Color10]+#,##0.00;[Red]-#,##0.00;-'
for rr in range(h0, h1 + 1):
    ho[f"H{rr}"].number_format = GR; ho[f"L{rr}"].number_format = GR
    ho[f"I{rr}"].number_format = '[Color10]+0.0%;[Red]-0.0%;-'
for rr in range(5, 5 + IVN):
    for col in "EL":
        iv[f"{col}{rr}"].number_format = GR
    iv[f"K{rr}"].number_format = '[Color10]+0.00%;[Red]-0.00%;-'
ch.series[0].graphicalProperties.solidFill = "4D96FF"


# ---------------- Budget (category targets) ----------------
# Months are rows (newest first), categories are columns. Targets sit in up to 4 "effective from" rows at the top:
# a month uses, per category, the latest target row whose month is <= it and that has a value in that column.
bg = wb.create_sheet("Budget"); bg.sheet_properties.tabColor = "E17055"; bg.sheet_view.showGridLines = False
ORANGE = "E17055"
def _months_with_data():
    ms = {t["date"][:7] for t in DATA["card"]} | {t["date"][:7] for t in DATA["payme"]} | {(t.get("month_override") or t["date"][:7]) for t in DATA["bank"]}
    sel = DATA.get("selected_month", max(ms))
    return sorted([m for m in ms if m in months and m <= sel], reverse=True)
BMONTHS = _months_with_data(); NB = len(BMONTHS)
BCATS = [c for c in CATS if c in DATA.get("budget_categories", CATS)]   # categories shown on the Budget tab
BICON = {c: ICONS[i] for i, c in enumerate(CATS)}
NC = len(BCATS); CC0 = 2                      # first category column (B)
TOTC, BUDC, BSPC, LEFTC = CC0 + NC, CC0 + NC + 1, CC0 + NC + 2, CC0 + NC + 3
HLP0 = LEFTC + 2                              # hidden helper block: effective target per month and category
TPS = sorted(DATA.get("target_periods", []), key=lambda t: t["from"]) or [{"from": months[0], "targets": {}}]
TP0, NTP = 6, len(TPS)                        # one row per target period
AR0 = TP0 + NTP + 4                           # first month row
bg.column_dimensions["A"].width = 13
for k in range(NC): bg.column_dimensions[L(CC0 + k)].width = 12.5
for c in (TOTC, BUDC, BSPC, LEFTC): bg.column_dimensions[L(c)].width = 12
put(bg, "A1", "🎯 Spending budget by category", fnt(16, True, ORANGE)); bg.row_dimensions[1].height = 26
put(bg, "A2", "Targets: type a monthly amount per category in the grey rows. Each row starts applying from the month in column A (type it as 2027-02); a blank cell keeps the target from the row above. Actuals below: green = within target, red = over.", Font(name=F, size=9, italic=True))
def sec(row, text):
    for k in range(1, LEFTC + 1): bg.cell(row=row, column=k).fill = fl("2D3436")
    put(bg, f"A{row}", text, fnt(10, True, "FFFFFF"))
def cathead(row, first):
    labels = [first] + [f"{BICON[c]}\n{c}" for c in BCATS] + ["Total", "Budget", "Spent in budgeted categories", "Left"]
    for i, t in enumerate(labels):
        c = bg.cell(row=row, column=1 + i, value=t); c.font = hdr; c.fill = fl(ORANGE)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    bg.row_dimensions[row].height = 48
sec(4, "  TARGETS (HKD per month)")
cathead(5, "Applies from")
for k in range(TOTC + 1, LEFTC + 1): bg.cell(row=5, column=k).value = None
for k in range(NTP):
    rr = TP0 + k; tp = TPS[k]
    c = put(bg, f"A{rr}", tp["from"], inp, '@', ifill); c.alignment = CENTER
    for i, cat in enumerate(BCATS):
        put(bg, f"{L(CC0 + i)}{rr}", tp["targets"].get(cat), inp, '#,##0;-#,##0;-', ifill)
    put(bg, f"{L(TOTC)}{rr}", f'=IF(A{rr}="","",SUM({L(CC0)}{rr}:{L(CC0 + NC - 1)}{rr}))', fnt(10, True, "636E72"), '#,##0;-#,##0;-')
put(bg, f"A{TP0 + NTP}", "To change a target from a future month (for example a price rise), ask Claude to add a row 'Applies from' that month; blank cells in it keep the earlier target.", Font(name=F, size=8, italic=True, color="636E72"))
sec(AR0 - 2, "  ACTUAL SPENDING (newest month first)")
cathead(AR0 - 1, "Month")
TPA = f"$A${TP0}:$A${TP0 + NTP - 1}"
for j, m in enumerate(BMONTHS):
    rr = AR0 + j
    c = put(bg, f"A{rr}", m, bold); c.alignment = CENTER
    for i, cat in enumerate(BCATS):
        col = L(CC0 + i); h = L(HLP0 + i)
        f = "SUMIFS({TXA},{TXM},$A{r},{TXC},{c})-SUMIFS({PMA},{PMM},$A{r},{PMC},{c})+SUMIFS({BKA},{BKM},$A{r},{BKC},{c})".format(
            TXA=TXA, TXM=TXM, TXC=TXC, PMA=PMA, PMM=PMM, PMC=PMC, BKA=BKA, BKM=BKM, BKC=BKC, r=rr, c=f"{col}${AR0 - 1}_CAT")
        f = f.replace(f"{col}${AR0 - 1}_CAT", f'"{cat}"')
        put(bg, f"{col}{rr}", "=" + f, base, '#,##0;-#,##0;-')
        tgt = f"{col}${TP0}:{col}${TP0 + NTP - 1}"
        put(bg, f"{h}{rr}", f'=IFERROR(LOOKUP(2,1/(({TPA}<=$A{rr})*({TPA}<>"")*({tgt}<>"")),{tgt}),"")', fnt(8, color="B2BEC3"), '#,##0')
    put(bg, f"{L(TOTC)}{rr}", f"=SUM({L(CC0)}{rr}:{L(CC0 + NC - 1)}{rr})", bold, '#,##0;-#,##0;-')
    put(bg, f"{L(BUDC)}{rr}", f"=SUM({L(HLP0)}{rr}:{L(HLP0 + NC - 1)}{rr})", base, '#,##0;-#,##0;-')
    put(bg, f"{L(BSPC)}{rr}", f'=SUMIFS({L(CC0)}{rr}:{L(CC0 + NC - 1)}{rr},{L(HLP0)}{rr}:{L(HLP0 + NC - 1)}{rr},">0")', base, '#,##0;-#,##0;-')
    put(bg, f"{L(LEFTC)}{rr}", f'=IF({L(BUDC)}{rr}=0,"",{L(BUDC)}{rr}-{L(BSPC)}{rr})', bold, '[Color10]+#,##0;[Red]-#,##0;0')
    if j % 2 == 1:
        for k in range(1, LEFTC + 1): bg.cell(row=rr, column=k).fill = fl("FDF2EE")
AL = AR0 + NB                                 # average row
if NB:
    put(bg, f"A{AL}", "Average", bold)
    for k in range(CC0, TOTC + 1):
        col = L(k); put(bg, f"{col}{AL}", f"=AVERAGE({col}{AR0}:{col}{AL - 1})", bold, '#,##0;-#,##0;-')
        bg[f"{col}{AL}"].border = Border(top=Side(style="medium", color=INK))
    bg[f"A{AL}"].border = Border(top=Side(style="medium", color=INK))
    rng = f"{L(CC0)}{AR0}:{L(CC0 + NC - 1)}{AL - 1}"; h0c = L(HLP0)
    bg.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(N({h0c}{AR0})>0,{L(CC0)}{AR0}>{h0c}{AR0})"], fill=fl("FADBD8"), font=Font(color="C0392B", bold=True)))
    bg.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(N({h0c}{AR0})>0,{L(CC0)}{AR0}<={h0c}{AR0})"], fill=fl("D5F5E3"), font=Font(color="1E8449")))
put(bg, f"A{AL + 2}", "Total adds only the categories shown here, so it can differ slightly from Actual spend on the Reinvest tab (which also counts fees and rebates). Travel swings a lot; leave it blank or use a yearly-average figure.", Font(name=F, size=9, italic=True))
put(bg, f"{L(HLP0)}{AR0 - 1}", "helper: effective target", fnt(8, True, "B2BEC3"))
for k in range(NC): bg.column_dimensions[L(HLP0 + k)].hidden = True
bg.freeze_panes = f"B{AR0}"
BUDGET_MONTHS = f"Budget!$A${AR0}:$A${max(AR0, AL - 1)}"; BUDGET_TOTAL = f"Budget!${L(BUDC)}${AR0}:${L(BUDC)}${max(AR0, AL - 1)}"; BUDGET_SPENT = f"Budget!${L(BSPC)}${AR0}:${L(BSPC)}${max(AR0, AL - 1)}"

def chead(ws, row, labels, color):
    for i, t in enumerate(labels):
        c = ws.cell(row=row, column=1 + i, value=t)
        c.font = hdr; c.fill = fl(color); c.alignment = CENTER
    ws.row_dimensions[row].height = 30

# ---------------- Bank ----------------
bk = wb.create_sheet("Bank"); bk.sheet_properties.tabColor = "00B894"; bk.sheet_view.showGridLines = False
for col, w in {"A": 12, "B": 10, "C": 12, "D": 46, "E": 14, "F": 14, "G": 15, "H": 24, "I": 16, "J": 62}.items(): bk.column_dimensions[col].width = w
chead(bk, 1, ["Date", "Month", "Statement", "Description", "Deposit (HKD)", "Withdrawal (HKD)", "Type", "Category", "Counts as spending (HKD)", "Note"], "00B894")
bk.freeze_panes = "A2"
bank = sorted(DATA["bank"], key=lambda t: t["date"], reverse=True)
for i, t in enumerate(bank):
    rr = 2 + i
    put(bk, f"A{rr}", D(t["date"]), base, "dd-mmm-yy"); put(bk, f"B{rr}", MONTHF.format(r=rr)); put(bk, f"C{rr}", t["statement"])
    put(bk, f"D{rr}", t["desc"]); put(bk, f"E{rr}", t.get("deposit"), base, NUM); put(bk, f"F{rr}", t.get("withdrawal"), base, NUM)
    put(bk, f"G{rr}", t["type"], bold); put(bk, f"H{rr}", t.get("category"))
    put(bk, f"I{rr}", f'=IF(G{rr}="Spending",N(F{rr})-N(E{rr}),IF(G{rr}="Reimbursement",-N(E{rr}),0))', base, NUM)
    put(bk, f"J{rr}", t.get("note", ""))
    if t.get("flag"): flag(bk, f"J{rr}", t.get("note", ""))
    plain(bk, f"D{rr}", f"H{rr}", f"J{rr}")
    if t.get("month_override"): put(bk, f"B{rr}", t["month_override"], inp)   # e.g. salary banked the month after it was earned
    if rr % 2 == 0:
        for col in "ABCDEFGHI": bk[f"{col}{rr}"].fill = fl("EFFBF7")
BKN = 1 + len(bank)
dvt = DataValidation(type="list", formula1='"Income,Spending,Transfer,Reimbursement"', allow_blank=True)
bk.add_data_validation(dvt); dvt.add("G2:G500")
dvb = DataValidation(type="list", formula1=f"=Rules!$D$4:$D${3+len(CATS)}", allow_blank=True)
bk.add_data_validation(dvb); dvb.add("H2:H500")
put(bk, f"A{BKN+2}", "Type decides the treatment. Income feeds the Reinvest sheet. Spending counts under its Category. Transfer is ignored: money moving between your own pockets (card repayment, PayMe top-up, IBKR deposit) or money you front for others and get back. Reimbursement nets against spending.", Font(name=F, size=9, italic=True))

# ---------------- NetWorth ----------------
nw = wb.create_sheet("NetWorth"); nw.sheet_properties.tabColor = "0984E3"; nw.sheet_view.showGridLines = False
for col, w in {"A": 12, "B": 18, "C": 20, "D": 16, "E": 16, "F": 18, "G": 22, "H": 18}.items(): nw.column_dimensions[col].width = w
put(nw, "A1", "🏦 Net worth by month (HKD)", fnt(16, True, "0984E3")); nw.row_dimensions[1].height = 26
put(nw, "A2", "One row per month, newest first. Bank and MPF figures come from the HSBC statement; IBKR pulls itself from the Investments sheet.", Font(name=F, size=9, italic=True))
chead(nw, 4, ["Month", "HSBC HKD savings", "HSBC foreign currency (HKD eq.)", "IBKR NAV", "MPF", "Total net worth", "Liquid (excl. MPF)", "Change vs prev month"], "0984E3")
NWL = sorted(DATA["networth"], key=lambda t: t["month"], reverse=True)
for k, t in enumerate(NWL):
    rr = 5 + k
    put(nw, f"A{rr}", t["month"]); put(nw, f"B{rr}", t["hkd"], inp, NUM); put(nw, f"C{rr}", t["fcy"], inp, NUM)
    put(nw, f"D{rr}", f'=IFERROR(INDEX(Investments!$C$5:$C$200,MATCH(A{rr},Investments!$A$5:$A$200,0)),0)', base, NUM)
    put(nw, f"E{rr}", t["mpf"], inp, NUM)
    put(nw, f"F{rr}", f"=SUM(B{rr}:E{rr})", bold, NUM); put(nw, f"G{rr}", f"=SUM(B{rr}:D{rr})", base, NUM)
    if k == len(NWL) - 1: put(nw, f"H{rr}", "first month", Font(name=F, size=9, italic=True))
    else: put(nw, f"H{rr}", f"=F{rr}-F{rr+1}", base, '[Color10]+#,##0.00;[Red]-#,##0.00;-')
for k, t in enumerate(DATA.get("networth_notes", [])):
    put(nw, f"A{5 + len(NWL) + 2 + k}", t, Font(name=F, size=9, italic=True))
nw.freeze_panes = "B5"

# ---------------- Reconciliation: bank ----------------
header(rc, RCR, ["Statement date", "Account", "Opening balance", "Deposits in ledger", "Withdrawals in ledger", "Closing balance (statement)", "Difference"])
for c in rc[RCR]:
    if c.value: c.fill = fl("636E72")
rc.row_dimensions[RCR].height = 30
BST = sorted(DATA["bank_statements"], key=lambda t: t["statement"], reverse=True)
for k, t in enumerate(BST):
    rr = RCR + 1 + k
    put(rc, f"A{rr}", t["statement"]); put(rc, f"B{rr}", "HSBC HKD")
    put(rc, f"C{rr}", t["opening"], inp, NUM)
    put(rc, f"D{rr}", f'=SUMIFS(Bank!$E$2:$E$500,Bank!$C$2:$C$500,A{rr})', base, NUM)
    put(rc, f"E{rr}", f'=SUMIFS(Bank!$F$2:$F$500,Bank!$C$2:$C$500,A{rr})', base, NUM)
    put(rc, f"F{rr}", t["closing"], inp, NUM)
    put(rc, f"G{rr}", f"=ROUND(C{rr}+D{rr}-E{rr}-F{rr},2)", base, NUM)
RCR = RCR + 1 + len(BST) + 1
put(rc, f"A{RCR}", "Source: HSBC One statements, HKD Savings B/F balance and closing balance.", Font(name=F, size=9, italic=True))
RCR += 2
header(rc, RCR, ["Month", "PayMe top-ups from bank", "Net spend on PayMe sheet", "Gap"])
for c in rc[RCR]:
    if c.value: c.fill = fl("636E72")
rc.row_dimensions[RCR].height = 30
PMMONTHS = sorted({t["date"][:7] for t in DATA["payme"]} | {(t.get("month_override") or t["date"][:7]) for t in DATA["bank"] if t["desc"].upper().startswith("TO PAYME")}, reverse=True)
for k, m in enumerate(PMMONTHS):
    rr = RCR + 1 + k
    put(rc, f"A{rr}", m)
    put(rc, f"B{rr}", f'=SUMIFS(Bank!$F$2:$F$500,Bank!$D$2:$D$500,"TO PAYME*",Bank!$B$2:$B$500,A{rr})', base, NUM)
    put(rc, f"C{rr}", f'=-SUMIFS(PayMe!$D$6:$D$1505,PayMe!$B$6:$B$1505,A{rr})+SUMIFS(PayMe!$D$6:$D$1505,PayMe!$B$6:$B$1505,A{rr},PayMe!$E$6:$E$1505,"Transfer")', base, NUM)
    put(rc, f"D{rr}", f"=B{rr}-C{rr}", base, NUM)
put(rc, f"A{RCR + 1 + len(PMMONTHS) + 1}", "Net spend is negative in a month where friends repaid you more through PayMe than you paid out. The gap is then top-ups plus repayments you spent or still hold as PayMe balance.", Font(name=F, size=9, italic=True))

# ---------------- Dashboard ----------------
da = wb.create_sheet("Dashboard", 0)
da.sheet_properties.tabColor = "FF6B6B"
da.sheet_view.showGridLines = False
da.sheet_view.zoomScale = 110
widths = {"A": 2, "B": 6, "N": 2}
for col in "CDEFGHIJKLM": widths[col] = 10.5
for k, v in widths.items(): da.column_dimensions[k].width = v
BG = fl("FAF8F3")
for row in da.iter_rows(min_row=1, max_row=72, min_col=1, max_col=14):
    for c in row: c.fill = BG
for rr, h in {1: 8, 2: 24, 3: 24, 4: 30, 5: 8, 6: 20, 7: 24, 8: 24, 9: 20, 10: 10, 11: 22, 12: 28, 13: 20, 14: 10, 15: 22, 16: 18}.items():
    da.row_dimensions[rr].height = h
for rr in range(17, 32): da.row_dimensions[rr].height = 21

def block(rng, value=None, font=None, fill=None, align=CENTER, fmt=None):
    cells = da[rng]
    if not isinstance(cells, tuple): cells = ((cells,),)
    for row in cells:
        for c in row:
            if fill: c.fill = fill
    if ":" in rng: da.merge_cells(rng)
    a = da[rng.split(":")[0]]
    if value is not None: a.value = value
    if font: a.font = font
    a.alignment = align
    if fmt: a.number_format = fmt
    return a

SEL = "Dashboard!$L$2"
en = wb.create_sheet("Engine")
# engine room
E = {}
def eng(row, label, formula, fmt=None):
    c = en[f"A{row}"]; c.value = label; c.font = fnt(9, color="636E72")
    q = en[f"B{row}"]; q.value = formula; q.font = fnt(9, color="636E72")
    if fmt: q.number_format = fmt
    return f"Engine!$B${row}"
en["A1"].value = "Engine room: formulas feeding the Dashboard tiles and charts. Leave alone."; en["A1"].font = fnt(11, True, "636E72")
def bud(col): return f'=IFERROR(INDEX(Reinvest!${col}$5:${col}${BUL},MATCH({SEL},Reinvest!$A$5:$A${BUL},0)),0)'
def inv(col): return f'=IFERROR(INDEX(Investments!${col}$5:${col}$200,MATCH({SEL},Investments!$A$5:$A$200,0)),0)'
PREV = eng(3, "previous month", f'=YEAR(EDATE(DATE(VALUE(LEFT({SEL},4)),VALUE(RIGHT({SEL},2)),1),-1))&"-"&TEXT(MONTH(EDATE(DATE(VALUE(LEFT({SEL},4)),VALUE(RIGHT({SEL},2)),1),-1)),"00")')
INC = eng(5, "income", bud("B"), NUM); REI = eng(6, "reinvest target", bud("C"), NUM); BGT = eng(7, "category budget for the month", f"=IFERROR(INDEX({BUDGET_TOTAL},MATCH({SEL},{BUDGET_MONTHS},0)),0)", NUM)
SPB = eng(8, "spendable (income minus reinvest)", f"={INC}-{REI}", NUM)
SPD = eng(9, "actual spend", bud("E"), NUM)
BSP = eng(38, "spent in budgeted categories", f"=IFERROR(INDEX({BUDGET_SPENT},MATCH({SEL},{BUDGET_MONTHS},0)),0)", NUM)
LFT = eng(10, "left in category budget", f"={BGT}-{BSP}", NUM)
PSP = eng(11, "previous month spend", f'=IFERROR(INDEX(Reinvest!$E$5:$E${BUL},MATCH({PREV},Reinvest!$A$5:$A${BUL},0)),0)', NUM)
NAV = eng(12, "end NAV", inv("C"), NUM); eng(13, "start NAV", inv("B"), NUM)
DEP = eng(14, "deposits / withdrawals", inv("D"), NUM); GAIN = eng(15, "net investment gain", inv("L"), NUM)
TWR = eng(16, "time-weighted return", inv("K"), '0.00%'); DIV = eng(17, "dividends", inv("F"), NUM); WHT = eng(18, "withholding tax", inv("G"), NUM)
HASI = eng(19, "has IBKR data", f'=ISNUMBER(MATCH({SEL},Investments!$A$5:$A$200,0))')
HA, HB, HL = "Holdings!$A$5:$A$500", "Holdings!$B$5:$B$500", "Holdings!$L$5:$L$500"
BV = eng(20, "best holding P/L", f"=_xlfn.MAXIFS({HL},{HA},{SEL})", NUM)
BS = eng(21, "best holding", f'=IFERROR(INDEX({HB},SUMPRODUCT(MAX(({HA}={SEL})*({HL}={BV})*ROW({HL})))-4),"n/a")')
WV = eng(22, "worst holding P/L", f"=_xlfn.MINIFS({HL},{HA},{SEL})", NUM)
WS = eng(23, "worst holding", f'=IFERROR(INDEX({HB},SUMPRODUCT(MAX(({HA}={SEL})*({HL}={WV})*ROW({HL})))-4),"n/a")')
TOPV = eng(24, "top category amount", "=MAX(Dashboard!$E$17:$E$30)", NUM)
TOPN = eng(25, "top category", '=IFERROR(INDEX(Dashboard!$C$17:$C$30,MATCH($B$24,Dashboard!$E$17:$E$30,0)),"")')
TB, TE, TF, TA = "Transactions!$B$2:$B$2000", "Transactions!$E$2:$E$2000", "Transactions!$F$2:$F$2000", "Transactions!$A$2:$A$2000"
SPLV = eng(26, "biggest single charge", f"=_xlfn.MAXIFS({TF},{TB},{SEL})", NUM)
SPLD = eng(27, "biggest charge merchant", f'=IFERROR(INDEX({TE},SUMPRODUCT(MAX(({TB}={SEL})*({TF}={SPLV})*ROW({TF})))-1),"n/a")')
MCD = eng(28, "McDonald's visits", f'=COUNTIFS({TE},"McDonalds*",{TB},{SEL})', '0')
SWP = eng(29, "card charges", f'=COUNTIFS({TB},{SEL},{TF},">0")-COUNTIFS({TB},{SEL},{TE},"OCTOPUS*food share*")', '0')
DAYS = eng(30, "days with card activity", f'=SUMPRODUCT((Transactions!$B$2:$B${TXN}={SEL})/COUNTIFS(Transactions!$A$2:$A${TXN},Transactions!$A$2:$A${TXN}))', '0')
KEPT = eng(31, "share of income kept (not spent)", f"=IF({INC}<=0,0,MAX(0,({INC}-{SPD})/{INC}))", '0%')
RPROG = eng(39, "reinvest progress (IBKR deposits / target)", f"=IF({REI}<=0,0,MAX(0,{DEP})/{REI})", '0%')
eng(32, "uncategorised (should be 0)", f"=ROUND({SPD}-Dashboard!$E$31,2)", NUM)

def nwf(col): return f'=IFERROR(INDEX(NetWorth!${col}$5:${col}$200,MATCH({SEL},NetWorth!$A$5:$A$200,0)),0)'
NWT = eng(33, "net worth total", nwf("F"), NUM); NWB = eng(34, "bank HKD", nwf("B"), NUM); NWF = eng(35, "bank foreign currency", nwf("C"), NUM)
NWI = eng(36, "IBKR", nwf("D"), NUM); NWM = eng(37, "MPF", nwf("E"), NUM)
# banner
NAVY = fl("1E272E")
block("B2:E3", "💸  MONEY HQ", fnt(22, True, "FFFFFF"), NAVY, LEFT)
block("F2:I2", "NET WORTH (HKD)", fnt(9, True, "F9A826"), NAVY, CENTER)
block("F3:I3", f'=IF({NWT}=0,"add balances",{NWT})', fnt(18, True, "FFFFFF"), NAVY, CENTER, '#,##0')
block("J2:K3", "MONTH  ▶", fnt(11, True, "F9A826"), NAVY, RIGHT)
block("L2:M3", DATA.get("selected_month", months[0]), fnt(18, True, "1E272E"), fl("FFD93D"))
dvm = DataValidation(type="list", formula1=f"=Reinvest!$A$5:$A${BUL}", allow_blank=False)
da.add_data_validation(dvm); dvm.add("L2")
block("B4:M4", f'=IF({SPD}=0,"😴 Nothing loaded for this month yet.",IF({BGT}=0,"👀 HKD "&TEXT({SPD},"#,##0")&" spent. Set category targets on the Budget tab to unlock the scoreboard.",IF({LFT}>=0,"🟢 Within budget. HKD "&TEXT({LFT},"#,##0")&" left on budgeted categories. Could reinvest HKD "&TEXT({INC}-{SPD},"#,##0")&" (target "&TEXT({REI},"#,##0")&").","🔴 Over budget by HKD "&TEXT(-{LFT},"#,##0")&". See the Budget tab for which category.")))',
      fnt(12, True, INK, True), BG, LEFT)

# tiles
W = "FFFFFF"
tiles = [
 ("B", "D", "FF6B6B", "🔥  SPENT (HKD)", f"={SPD}", '#,##0', f'=IF({SPD}=0,"",IF({PSP}=0,"Biggest bite: "&{TOPN},"Biggest bite: "&{TOPN}&" ("&TEXT({TOPV}/{SPD},"0%")&")"))'),
 ("E", "G", "1ABC9C", "🎯  BUDGET LEFT (HKD)", f'=IF({BGT}=0,"set budget",{LFT})', '#,##0;-#,##0;0', f'=IF({BGT}=0,"👉 Budget tab","of HKD "&TEXT({BGT},"#,##0")&" budget")'),
 ("H", "J", "6C5CE7", "💼  PORTFOLIO (HKD)", f'=IF({HASI},{NAV},"no data")', '#,##0', f'=IF({HASI},"Net gain HKD "&TEXT({GAIN},"+#,##0.00;-#,##0.00"),"")'),
 ("K", "M", "F9A826", "🚀  MONTH RETURN", f'=IF({HASI},{TWR},"no data")', '+0.00%;-0.00%;0.00%', f'=IF({HASI},IF({TWR}>=0,"🟢 Green month","🔴 Red month. Zoom out."),"")'),
]
for a, b, col, lab, val, fmt, sub in tiles:
    block(f"{a}6:{b}6", lab, fnt(9, True, W), fl(col))
    block(f"{a}7:{b}8", val, fnt(24, True, W), fl(col), fmt=fmt)
    block(f"{a}9:{b}9", sub, fnt(9, False, W), fl(col))

# fuel gauge
SEC = fl("2D3436")
block("B11:M11", "⛽  MONTH AT A GLANCE", fnt(10, True, W), SEC, LEFT)
da.row_dimensions[13].height = 28
n1 = f"MIN(30,ROUND({KEPT}*30,0))"; n2 = f"MIN(30,ROUND({RPROG}*30,0))"
block("B12:H12", f'=IF({INC}=0,REPT("░",30),REPT("█",{n1})&REPT("░",30-{n1}))', fnt(13, True, "1ABC9C"), BG, LEFT)
block("I12:M12", f'=IF({INC}=0,"💰 no income loaded","💰 "&TEXT({KEPT},"0%")&" of income kept (HKD "&TEXT({INC}-{SPD},"#,##0")&")")', fnt(11, True, INK), BG, LEFT)
block("B13:H13", f'=IF({REI}=0,REPT("░",30),REPT("█",{n2})&REPT("░",30-{n2}))', fnt(13, True, "6C5CE7"), BG, LEFT)
block("I13:M13", f'=IF({REI}=0,"📥 set a reinvest target on the Reinvest tab","📥 HKD "&TEXT(MAX(0,{DEP}),"#,##0")&" of "&TEXT({REI},"#,##0")&" moved to IBKR ("&TEXT({RPROG},"0%")&")")', fnt(11, True, INK), BG, LEFT)
da.conditional_formatting.add("B13:H13", FormulaRule(formula=[f"{RPROG}>=1"], font=Font(color="1E8449")))

# where it went
block("B15:I15", "🧭  WHERE IT WENT", fnt(10, True, W), SEC, LEFT)
for rng, t, al in [("B16", "", CENTER), ("C16:D16", "Category", LEFT), ("E16", "HKD", RIGHT), ("F16", "Share", RIGHT), ("G16:H16", "", LEFT), ("I16", "vs prev", RIGHT)]:
    block(rng, t, fnt(8, True, "636E72"), BG, al)
en["D16"].value = "prev month by category"; en["E16"].value = "chart value"
en["D16"].font = en["E16"].font = fnt(9, True, "636E72")
for i in range(len(CATS)):
    rr = 17 + i
    block(f"B{rr}", f"=Rules!E{4+i}", fnt(12), BG, CENTER)
    block(f"C{rr}:D{rr}", f"=Rules!D{4+i}", fnt(10, True), BG, Alignment(horizontal="left", vertical="center", shrink_to_fit=True))
    block(f"E{rr}", f"=SUMIFS({TXA},{TXM},{SEL},{TXC},$C{rr})-SUMIFS({PMA},{PMM},{SEL},{PMC},$C{rr})+SUMIFS({BKA},{BKM},{SEL},{BKC},$C{rr})", fnt(10), BG, RIGHT, '#,##0.00;-#,##0.00;-')
    block(f"F{rr}", f"=IF($E$31<=0,0,E{rr}/$E$31)", fnt(10, color="636E72"), BG, RIGHT, '0%;-0%;-')
    block(f"G{rr}:H{rr}", f'=REPT("█",MAX(0,ROUND(IF({TOPV}<=0,0,E{rr}/{TOPV})*14,0)))', fnt(10, color=CCOL[i]), BG, LEFT)
    block(f"I{rr}", f"=E{rr}-Engine!D{rr}", fnt(9, color="636E72"), BG, RIGHT, '"▲ "#,##0;"▼ "#,##0;"–"')
    s = en[f"D{rr}"]; s.value = f"=SUMIFS({TXA},{TXM},{PREV},{TXC},Dashboard!$C{rr})-SUMIFS({PMA},{PMM},{PREV},{PMC},Dashboard!$C{rr})+SUMIFS({BKA},{BKM},{PREV},{BKC},Dashboard!$C{rr})"; s.font = fnt(9, color="636E72"); s.number_format = NUM
    t = en[f"E{rr}"]; t.value = f"=MAX(0,Dashboard!E{rr})"; t.font = fnt(9, color="636E72"); t.number_format = NUM
block("C31:D31", "TOTAL", fnt(10, True), BG, LEFT)
block("E31", "=SUM(E17:E30)", fnt(11, True), BG, RIGHT, '#,##0.00')
block("F31", "=SUM(F17:F30)", fnt(10, True), BG, RIGHT, '0%')
block("I31", "=E31-SUM(Engine!D17:D30)", fnt(9, True, "636E72"), BG, RIGHT, '"▲ "#,##0;"▼ "#,##0;"–"')
for col in "BCDEFGHI": da[f"{col}31"].border = Border(top=Side(style="medium", color=INK))

# portfolio pulse + fun stats
def kv(rr, label, formula, fmt=None, vfont=None):
    block(f"K{rr}:L{rr}", label, fnt(10), BG, LEFT)
    block(f"M{rr}", formula, vfont or fnt(10, True), BG, RIGHT, fmt)
block("K15:M15", "📈  PORTFOLIO PULSE", fnt(10, True, W), SEC, LEFT)
PL = '[Color10]+#,##0.00;[Red]-#,##0.00;0.00'
kv(17, f'="🏆 Best: "&{BS}', f"={BV}", PL)
kv(18, f'="💀 Worst: "&{WS}', f"={WV}", PL)
kv(19, "💵 Dividends", f"={DIV}", '#,##0.00')
kv(20, "🧾 Withholding tax", f"={WHT}", PL)
kv(21, "🏦 Deposits", f"={DEP}", '#,##0.00;-#,##0.00;"none"')
block("K23:M23", "🎲  FUN STATS", fnt(10, True, W), SEC, LEFT)
kv(24, "🍟 McDonald's runs", f"={MCD}", '0')
kv(25, "💳 Card charges", f"={SWP}", '0')
kv(26, "📅 Card avg per active day", f"=IF({DAYS}=0,0,SUMIFS({TXA},{TXM},{SEL})/{DAYS})", '#,##0')
kv(27, "🍣 Biggest splurge", f"={SPLV}", '#,##0.00')
block("K28:M28", f"={SPLD}", fnt(8, False, "636E72", True), BG, RIGHT)

block("B33:M33", "🏦  NET WORTH BREAKDOWN", fnt(10, True, W), SEC, LEFT)
for (a, b), lab, ref in [(("B", "D"), "🏦 Bank HKD", NWB), (("E", "G"), "💴 Bank foreign currency", NWF), (("H", "J"), "📈 IBKR", NWI), (("K", "M"), "🧓 MPF (locked)", NWM)]:
    block(f"{a}34:{b}34", lab, fnt(9, color="636E72"), BG, CENTER)
    block(f"{a}35:{b}35", f"={ref}", fnt(14, True), BG, CENTER, '#,##0;-#,##0;"-"')
da.row_dimensions[33].height = 22; da.row_dimensions[35].height = 24
# data-quality flags (yellow + bold)
flags = DATA.get("flags", [])[:4]   # room for four lines above the charts
for k, t in enumerate(flags):
    block(f"B{37+k}:M{37+k}", t, Font(name=F, size=9, bold=True), yfill, LEFT)

# charts
dc = DoughnutChart(); dc.title = "Where it went"; dc.holeSize = 58; dc.style = 10
dc.add_data(Reference(en, min_col=5, min_row=17, max_row=30), titles_from_data=False)
dc.set_categories(Reference(da, min_col=3, min_row=17, max_row=30))
for i, col in enumerate(CCOL):
    pt = DataPoint(idx=i); pt.graphicalProperties.solidFill = col; pt.graphicalProperties.line.solidFill = "FAF8F3"
    dc.series[0].dPt.append(pt)
dc.height = 8.5; dc.width = 11.3
da.add_chart(dc, "B42")
bc = BarChart(); bc.type = "col"; bc.title = "Spend by month (HKD)"; bc.legend = None
bc.add_data(Reference(bu, min_col=5, min_row=5, max_row=16), titles_from_data=False)
bc.set_categories(Reference(bu, min_col=1, min_row=5, max_row=16))
bc.series[0].graphicalProperties.solidFill = "6C5CE7"
bc.height = 8.5; bc.width = 10.6
da.add_chart(bc, "H42")


for col, w in {"A": 30, "B": 30, "C": 3, "D": 24, "E": 14}.items(): en.column_dimensions[col].width = w
en.sheet_properties.tabColor = "B2BEC3"

# ---- PayMe restyle: a proper bordered table
TEAL = "1ABC9C"
line = Side(style="thin", color="CFE9E3")
pm["A2"].value = "Type one PayMe transaction per row. Negative = you paid. Positive = a friend paid you back (pick the category of the bill they are repaying, so it nets off)."
dv2.showErrorMessage = False
pm["A3"].value = "Category Transfer = money that is not spending (repaying a loan, swapping cash). It is ignored.   Example:  18-Sep-26  |  Lunch  |  -85.00  |  Food.     18-Sep-26  |  Genki split from Alex  |  +290.00  |  Food.    Month fills itself in. Category is a dropdown."
for col, w in {"A": 13, "B": 11, "C": 40, "D": 15, "E": 26, "F": 38}.items(): pm.column_dimensions[col].width = w
pm.row_dimensions[5].height = 22
for rr in range(6, PMEND + 1):
    pm.row_dimensions[rr].height = 18
    for col in "ABCDEF":
        c = pm[f"{col}{rr}"]
        c.fill = fl("F1FAF8") if rr % 2 else fl("FFFFFF")
        c.border = Border(left=line, right=line, top=line, bottom=line)
        c.font = fnt(10, color="95A5A6", i=True) if col == "B" else fnt(10)
        if col == "D": c.number_format = '[Color10]+#,##0.00;[Red]-#,##0.00;0.00'
        c.alignment = Alignment(horizontal="right" if col == "D" else ("center" if col in "AB" else "left"), vertical="center")
put(pm, "H5", "Net spent via PayMe", fnt(9, True, "FFFFFF"), None, fl(TEAL)); pm["H5"].alignment = CENTER
put(pm, "H6", '=-SUM(D6:D1505)+SUMIFS(D6:D1505,E6:E1505,"Transfer")', fnt(14, True, TEAL), NUM); pm["H6"].alignment = CENTER
put(pm, "H8", "Entries", fnt(9, True, "FFFFFF"), None, fl(TEAL)); pm["H8"].alignment = CENTER
put(pm, "H9", "=COUNT(D6:D1505)", fnt(14, True, TEAL), '0'); pm["H9"].alignment = CENTER
pm.column_dimensions["G"].width = 3; pm.column_dimensions["H"].width = 20


# ---------------- PayMe entries ----------------
PME = sorted(DATA["payme"], key=lambda t: t["date"], reverse=True)
assert len(PME) <= PMEND - 5, "PayMe sheet is full: raise PMEND"
for i, t in enumerate(PME):
    rr = 6 + i
    pm[f"A{rr}"].value = D(t["date"])
    pm[f"C{rr}"].value = f'{t["who"]} ({t["memo"]})' if t.get("memo") else t["who"]
    pm[f"D{rr}"].value = t["amount"]; pm[f"E{rr}"].value = t.get("category"); pm[f"F{rr}"].value = t.get("note") or None
    plain(pm, f"C{rr}", f"E{rr}", f"F{rr}")
    if "CONFIRM" in (t.get("note") or ""):
        pm[f"F{rr}"].fill = yfill; pm[f"F{rr}"].font = Font(name=F, size=10, bold=True)
pm["A4"].value = DATA.get("payme_note", "")
pm["A4"].font = Font(name=F, size=9, italic=True)


# ---------------- Food (where the food money goes) ----------------
# Transactions column I tags every Food line with a group by formula, so re-categorising a row in Excel moves it too.
JP_KEYS = ["GENKI", "TOKUMI", "SUSHI", "DONDONYA", "ZAGIN"]
FF_KEYS = ["FAIRWOOD", "KFC", "CAFE DE CORAL", "MAXIM", "ALLWAYS", "7-ELEVEN", "CIRCLE K", "BURGER KING"]
def _arr(keys): return "{" + ",".join(f'"{k}"' for k in keys) + "}"
tx.column_dimensions["I"].width = 22
c = tx.cell(row=1, column=9, value="Food group"); c.font = hdr; c.fill = hfill; c.alignment = CENTER
for rr in range(2, TXN + 1):
    put(tx, f"I{rr}", f'=IF(G{rr}<>"Food","",IF(ISNUMBER(SEARCH("food share",E{rr})),"Octopus (meals)",'
        f'IF(ISNUMBER(SEARCH("McDonalds",E{rr})),"McDonald\'s",'
        f'IF(SUMPRODUCT(--ISNUMBER(SEARCH({_arr(JP_KEYS)},E{rr})))>0,"Japanese & sushi",'
        f'IF(SUMPRODUCT(--ISNUMBER(SEARCH({_arr(FF_KEYS)},E{rr})))>0,"Other fast food & snacks","Restaurants & cafes")))))',
        fnt(9, color="636E72"))
tx.auto_filter.ref = f"A1:I{TXN}"
TXE, TXI = "Transactions!$E:$E", "Transactions!$I:$I"

fo = wb.create_sheet("Food"); FOODC = "FF6B6B"
fo.sheet_properties.tabColor = FOODC; fo.sheet_view.showGridLines = False
put(fo, "A1", "🍜 Where the food money goes", fnt(16, True, FOODC)); fo.row_dimensions[1].height = 26
put(fo, "A2", "Food spending by month, split by where it was spent. Card lines are grouped automatically (Transactions column I). Shared meals = what you paid friends minus what they paid you back. Total matches Food on the Budget tab.", Font(name=F, size=9, italic=True))
FG = [("🍔\nMcDonald's", "card", "McDonald's"), ("🍣\nJapanese & sushi", "card", "Japanese & sushi"),
      ("🍟\nOther fast food & snacks", "card", "Other fast food & snacks"), ("🍽️\nRestaurants & cafes", "card", "Restaurants & cafes"),
      ("🚇\nOctopus (meals share)", "card", "Octopus (meals)"),
      ("📲\nPaid friends (PayMe)", "pm_out", None), ("💵\nCash & FPS (bank)", "bank", None),
      ("↩️\nRepaid by friends (PayMe)", "pm_in", None)]
FHDR = ["Month"] + [g[0] for g in FG] + ["Total Food", "Target", "Over (+) / under (-)", "McDonald's visits", "Card meals", "Avg card meal"]
FR0 = 5
for i, t in enumerate(FHDR):
    c = fo.cell(row=FR0 - 1, column=1 + i, value=t); c.font = hdr; c.fill = fl(FOODC); c.alignment = CENTER
fo.row_dimensions[FR0 - 1].height = 44
fo.column_dimensions["A"].width = 11
for k in range(2, len(FHDR) + 1): fo.column_dimensions[L(k)].width = 13.5
FTOT = 2 + len(FG)
for j, m in enumerate(BMONTHS):
    rr = FR0 + j
    put(fo, f"A{rr}", m, bold)
    for i, (_, kind, grp) in enumerate(FG):
        col = L(2 + i)
        if kind == "card": f = f'=SUMIFS({TXA},{TXM},$A{rr},{TXC},"Food",{TXI},"{grp}")'
        elif kind == "pm_out": f = f'=-SUMIFS({PMA},{PMM},$A{rr},{PMC},"Food",{PMA},"<0")'
        elif kind == "pm_in": f = f'=-SUMIFS({PMA},{PMM},$A{rr},{PMC},"Food",{PMA},">0")'
        else: f = f'=SUMIFS({BKA},{BKM},$A{rr},{BKC},"Food")'
        put(fo, f"{col}{rr}", f, base, '#,##0;-#,##0;-')
    put(fo, f"{L(FTOT)}{rr}", f"=SUM(B{rr}:{L(FTOT - 1)}{rr})", bold, '#,##0;-#,##0;-', fl("FFF5F5"))
    put(fo, f"{L(FTOT + 1)}{rr}", f'=IFERROR(INDEX(Budget!${L(HLP0)}${AR0}:${L(HLP0)}$300,MATCH($A{rr},Budget!$A${AR0}:$A$300,0)),0)', base, '#,##0;-#,##0;-')
    put(fo, f"{L(FTOT + 2)}{rr}", f"=IF({L(FTOT + 1)}{rr}=0,0,{L(FTOT)}{rr}-{L(FTOT + 1)}{rr})", bold, '[Red]+#,##0;[Color10]-#,##0;-')
    put(fo, f"{L(FTOT + 3)}{rr}", f'=COUNTIFS({TXM},$A{rr},{TXI},"McDonald\'s")', base, '0')
    put(fo, f"{L(FTOT + 4)}{rr}", f'=COUNTIFS({TXM},$A{rr},{TXC},"Food")-COUNTIFS({TXM},$A{rr},{TXI},"Octopus (meals)")', base, '0')
    put(fo, f"{L(FTOT + 5)}{rr}", f'=IFERROR(SUM(B{rr}:E{rr})/{L(FTOT + 4)}{rr},0)', base, '#,##0;-#,##0;-')
FRL = FR0 + max(len(BMONTHS), 1) - 1
fo.freeze_panes = f"B{FR0}"

# share of food spend by group (gross = before friends repay you)
SR = FRL + 3
for k in range(1, 5): fo.cell(row=SR, column=k).fill = fl("2D3436")
put(fo, f"A{SR}", "  SHARE OF GROSS FOOD SPEND", fnt(10, True, "FFFFFF"), None, fl("2D3436"))
NG = len(FG) - 1   # groups before the repaid column
GROSS = f"SUM($C${SR + 1}:$C${SR + NG})"
for i, (lab, _, _) in enumerate(FG):
    rr = SR + 1 + i; col = L(2 + i)
    put(fo, f"A{rr}", lab.replace("\n", " ")); fo.merge_cells(f"A{rr}:B{rr}")
    put(fo, f"C{rr}", f"=SUM({col}{FR0}:{col}{FRL})", base, '#,##0;-#,##0;-')
    put(fo, f"D{rr}", f"=IFERROR(C{rr}/{GROSS},0)", base, PCT)
put(fo, f"E{SR + len(FG)}", "share of gross that friends paid back", fnt(9, color="636E72", i=True))
SE = SR + len(FG)

# top food merchants on the card
def _mkey(desc):
    u = desc.replace("##", "").strip()
    for k, lab in (("McDonalds", "McDonald's"), ("GENKI", "Genki Sushi / Kousoku"), ("TOKUMI", "Tokumi Sushi")):
        if k.lower() in u.lower(): return k, lab
    w = u.split()
    k = " ".join(w[:2]) if len(w) > 1 and (len(w[0]) <= 3 or w[0].upper().endswith("*THE")) else w[0]
    lab = k
    for pre in ("2C2P*", "KPAYHKG*", "KPAY*", "KPay*", "BBMSL"):
        if lab.upper().startswith(pre.upper()):
            rest = lab[len(pre):].strip(" *") or " ".join(w[1:3]).strip(" *")
            lab = f"{rest.title()} ({'KPay' if 'KPAY' in pre.upper() else pre.strip('*')})"
            break
    else:
        lab = lab.title()
    return k, lab
_mk = {}
for t in DATA["card"]:
    if t.get("category") == "Food" and t["date"][:7] in BMONTHS:
        k, lab = _mkey(t["desc"]); e = _mk.setdefault(k, [lab, 0.0]); e[1] += t["amount"]
MR = SE + 3
for k in range(1, 4 + len(BMONTHS)): fo.cell(row=MR, column=k).fill = fl("2D3436")
put(fo, f"A{MR}", "  TOP FOOD MERCHANTS ON THE CARD", fnt(10, True, "FFFFFF"), None, fl("2D3436"))
mh = ["Merchant", "", "Visits"] + BMONTHS + ["Total"]
for i, t in enumerate(mh):
    c = fo.cell(row=MR + 1, column=1 + i, value=t); c.font = hdr; c.fill = fl(FOODC); c.alignment = CENTER
for i, (k, (lab, tot)) in enumerate(sorted(_mk.items(), key=lambda x: -x[1][1])):
    rr = MR + 2 + i
    put(fo, f"A{rr}", lab, bold); plain(fo, f"A{rr}"); fo.merge_cells(f"A{rr}:B{rr}")
    pat = "*" + k.replace("~", "~~").replace("?", "~?").replace("*", "~*").replace('"', '""') + "*"
    put(fo, f"C{rr}", f'=SUM(COUNTIFS({TXE},"{pat}",{TXC},"Food",{TXM},{_arr(BMONTHS)}))', base, '0')
    for j, m in enumerate(BMONTHS):
        put(fo, f"{L(4 + j)}{rr}", f'=SUMIFS({TXA},{TXE},"{pat}",{TXC},"Food",{TXM},"{m}")', base, '#,##0;-#,##0;-')
    put(fo, f"{L(4 + len(BMONTHS))}{rr}", f"=SUM(D{rr}:{L(3 + len(BMONTHS))}{rr})", bold, '#,##0;-#,##0;-')

# stacked chart: food by group per month
if BMONTHS:
    fc = BarChart(); fc.type = "col"; fc.grouping = "stacked"; fc.overlap = 100
    fc.y_axis.scaling.min = 0; fc.y_axis.delete = False; fc.x_axis.delete = False; fc.y_axis.numFmt = "#,##0"
    fc.title = "Gross food spend by month (before friends repay you), HKD"; fc.height = 9; fc.width = 22
    fc.add_data(Reference(fo, min_col=2, max_col=FTOT - 2, min_row=FR0 - 1, max_row=FRL), titles_from_data=True)
    fc.set_categories(Reference(fo, min_col=1, min_row=FR0, max_row=FRL))
    for s, colr in zip(fc.series, ["FF6B6B", "F9A826", "E84393", "6C5CE7", "4D96FF", "1ABC9C", "00B894"]):
        s.graphicalProperties.solidFill = colr; s.graphicalProperties.line.solidFill = colr
    fo.add_chart(fc, f"A{MR + len(_mk) + 4}")

DEFAULT_ORDER = ["Dashboard", "Budget", "Food", "Reinvest", "Transactions", "Bank", "PayMe", "NetWorth", "Investments", "Holdings", "Reconciliation", "Rules", "Engine"]
# keep his tab order (saved by sync_user_edits.py); any tab he has never seen goes at the end in default order
_order = [n for n in DATA.get("sheet_order", []) if n in wb.sheetnames]
_order += [n for n in DEFAULT_ORDER if n not in _order]
wb._sheets = [wb[n] for n in _order]
wb.active = 0
wb.save(OUT_PATH)
print("built", OUT_PATH)
