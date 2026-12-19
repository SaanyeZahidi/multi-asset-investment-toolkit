"""Build models/COST_Valuation_Model.xlsx: an integrated, formula-driven
three-statement model, DCF and trading comps for Costco Wholesale.

Every calculated cell is a live Excel formula; only historical data and
assumptions are hard-coded (blue font). Inputs come from data/ (fetch_data.py).
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from finkit.valuation import BASE_DRIVERS, N_PROJ, DCFInputs  # noqa: E402

DEFAULTS = DCFInputs(risk_free=0.0, beta=0.0)

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "models" / "COST_Valuation_Model.xlsx"

HIST = ["C", "D", "E", "F"]
PROJ = [get_column_letter(7 + i) for i in range(N_PROJ)]   # G..P
LAST = PROJ[-1]
NOTE_COL = 8 + N_PROJ + 1                                     # column after the last projection
ALL = HIST + PROJ

NAVY = "1F3864"
F_TITLE = Font(name="Calibri", size=16, bold=True, color=NAVY)
F_HEAD = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
F_SECTION = Font(name="Calibri", size=11, bold=True, color=NAVY)
F_INPUT = Font(name="Calibri", size=10, color="0000FF")
F_LINK = Font(name="Calibri", size=10, color="008000")
F_CALC = Font(name="Calibri", size=10, color="000000")
F_BOLD = Font(name="Calibri", size=10, bold=True)
F_NOTE = Font(name="Calibri", size=9, italic=True, color="7F7F7F")
FILL_HEAD = PatternFill("solid", fgColor=NAVY)
FILL_PROJ = PatternFill("solid", fgColor="F2F2F2")
FILL_INPUT = PatternFill("solid", fgColor="FFF2CC")
FILL_KEY = PatternFill("solid", fgColor="DDEBF7")
THIN = Side(style="thin", color="808080")
TOP = Border(top=THIN)

FMT_M = '#,##0;(#,##0);"–"'
FMT_M1 = '#,##0.0;(#,##0.0);"–"'
FMT_PCT = '0.0%;(0.0%);"–"'
FMT_PCT2 = '0.00%'
FMT_X = '0.0"x"'
FMT_USD = '$#,##0.00'
FMT_DAYS = '0.0'


class Sheet:
    """Thin wrapper that tracks row numbers of named line items."""

    def __init__(self, ws, years: list[str] | None = None):
        self.ws, self.rows, self.r = ws, {}, 1
        self.years = years

    def title(self, text: str, sub: str = "") -> None:
        self.ws["A1"] = text
        self.ws["A1"].font = F_TITLE
        if sub:
            self.ws["A2"] = sub
            self.ws["A2"].font = F_NOTE
        self.r = 4

    def header(self, label: str = "USD millions, FYE late Aug/early Sep") -> None:
        ws, r = self.ws, self.r
        ws.cell(r, 1, label)
        for c in range(1, 7 + N_PROJ):
            ws.cell(r, c).fill = FILL_HEAD
            ws.cell(r, c).font = F_HEAD
        for col, y in zip(ALL, self.years if self.ws.title != "Historicals" else self.years[:len(HIST)]):
            cell = ws[f"{col}{r}"]
            cell.value = y
            cell.alignment = Alignment(horizontal="right")
        ws.cell(r + 1, 3, "Historical").font = F_NOTE
        ws.cell(r + 1, 7, "Projected  →").font = F_NOTE
        self.r += 2

    def section(self, text: str) -> None:
        self.r += 1
        self.ws.cell(self.r, 1, text).font = F_SECTION
        self.r += 1

    def line(self, key: str, label: str, hist=None, proj=None, fmt=FMT_M, bold=False,
             total=False, hist_font=F_CALC, proj_font=F_CALC, note: str = "") -> int:
        """hist/proj: callables (col, prev_col) -> value/formula, or None to leave blank."""
        ws, r = self.ws, self.r
        self.rows[key] = r
        ws.cell(r, 1, label).font = F_BOLD if bold else F_CALC
        if note:
            ws.cell(r, NOTE_COL, note).font = F_NOTE
        for i, col in enumerate(ALL):
            prev = ALL[i - 1] if i else None
            fn, font = (hist, hist_font) if col in HIST else (proj, proj_font)
            if fn is None:
                continue
            v = fn(col, prev)
            if v is None:
                continue
            cell = ws[f"{col}{r}"]
            cell.value = v
            cell.number_format = fmt
            cell.font = Font(name="Calibri", size=10, bold=bold, color=font.color)
            if col in PROJ:
                cell.fill = FILL_PROJ
            if total:
                cell.border = TOP
        self.r += 1
        return r

    def __getitem__(self, key: str) -> int:
        return self.rows[key]


def build() -> None:
    fin = pd.read_csv(ROOT / "data" / "cost_financials.csv", index_col=0)
    comps = pd.read_csv(ROOT / "data" / "comps.csv", index_col=0)
    mkt = json.loads((ROOT / "data" / "market.json").read_text())
    last_fy = int(fin.columns[-1][2:])
    years = list(fin.columns) + [f"FY{last_fy + i}E" for i in range(1, N_PROJ + 1)]

    wb = Workbook()
    cover = wb.active
    cover.title = "Cover"
    ws_h = wb.create_sheet("Historicals")
    ws_a = wb.create_sheet("Assumptions")
    ws_m = wb.create_sheet("Model")
    ws_d = wb.create_sheet("DCF")
    ws_c = wb.create_sheet("Comps")

    # ---------------------------------------------------------------- Historicals
    H = Sheet(ws_h, years)
    H.title("Historical Financial Data — Costco Wholesale (COST)",
            f"Source: company filings via Yahoo Finance, snapshot {mkt['as_of']}. USD millions except shares (millions).")
    H.header()
    hist_keys = {}
    for item in fin.index:
        key = item
        hist_keys[item] = H.line(key, item, hist=lambda c, p, it=item: float(fin.loc[it, fin.columns[HIST.index(c)]]),
                                 hist_font=F_INPUT, fmt=FMT_M)
    def h(item: str, col: str) -> str:
        return f"Historicals!{col}{H[item]}"

    # ---------------------------------------------------------------- Model skeleton rows
    # Rows on Model are needed by Assumptions (historical ratios) and vice versa; build Model row map first.
    M = Sheet(ws_m, years)
    A = Sheet(ws_a, years)

    # ---------------------------------------------------------------- Assumptions
    A.title("Operating Assumptions",
            "Historical columns are calculated from reported data; projected inputs (blue, yellow) drive the model.")
    A.header("Driver")
    proj_inputs = BASE_DRIVERS

    def proj_input(key, fmt):
        return lambda c, p: proj_inputs[key][PROJ.index(c)]

    def styled_inputs(r):
        for col in PROJ:
            ws_a[f"{col}{r}"].fill = FILL_INPUT
            ws_a[f"{col}{r}"].font = F_INPUT

    A.section("Growth & margins")
    rows_a = {}
    rows_a["growth"] = A.line("growth", "Revenue growth",
        hist=lambda c, p: f"={h('Revenue', c)}/{h('Revenue', p)}-1" if p else None,
        proj=proj_input("growth", FMT_PCT), fmt=FMT_PCT)
    rows_a["gm"] = A.line("gm", "Gross margin",
        hist=lambda c, p: f"=1-{h('COGS', c)}/{h('Revenue', c)}", proj=proj_input("gm", FMT_PCT), fmt=FMT_PCT2)
    rows_a["sga"] = A.line("sga", "SG&A % of revenue",
        hist=lambda c, p: f"={h('SG&A', c)}/{h('Revenue', c)}", proj=proj_input("sga", FMT_PCT), fmt=FMT_PCT2)
    rows_a["da"] = A.line("da", "D&A % of revenue (embedded in COGS/SG&A)",
        hist=lambda c, p: f"={h('D&A', c)}/{h('Revenue', c)}", proj=proj_input("da", FMT_PCT), fmt=FMT_PCT2)
    rows_a["capex"] = A.line("capex", "Capex % of revenue",
        hist=lambda c, p: f"=-{h('Capex', c)}/{h('Revenue', c)}", proj=proj_input("capex", FMT_PCT), fmt=FMT_PCT2)
    rows_a["sbc"] = A.line("sbc", "Stock-based comp % of revenue",
        hist=lambda c, p: f"={h('Stock-Based Compensation', c)}/{h('Revenue', c)}", proj=proj_input("sbc", FMT_PCT), fmt=FMT_PCT2)
    rows_a["tax"] = A.line("tax", "Effective tax rate",
        hist=lambda c, p: f"={h('Tax Provision', c)}/{h('Pretax Income', c)}", proj=proj_input("tax", FMT_PCT), fmt=FMT_PCT)

    A.section("Working capital (days)")
    rows_a["dso"] = A.line("dso", "Receivable days (on revenue)",
        hist=lambda c, p: f"={h('Receivables', c)}/{h('Revenue', c)}*365", proj=proj_input("dso", FMT_DAYS), fmt=FMT_DAYS)
    rows_a["dio"] = A.line("dio", "Inventory days (on COGS)",
        hist=lambda c, p: f"={h('Inventory', c)}/{h('COGS', c)}*365", proj=proj_input("dio", FMT_DAYS), fmt=FMT_DAYS)
    rows_a["dpo"] = A.line("dpo", "Payable days (on COGS)",
        hist=lambda c, p: f"={h('Accounts Payable', c)}/{h('COGS', c)}*365", proj=proj_input("dpo", FMT_DAYS), fmt=FMT_DAYS)

    A.section("Financing & capital return")
    rows_a["cash_yld"] = A.line("cash_yld", "Yield on opening cash (interest & other income)",
        hist=lambda c, p: (f"=({h('Pretax Income', c)}-{h('Operating Income', c)}+{h('Interest Expense', c)})"
                           f"/{h('Cash & ST Investments', p)}") if p else None,
        proj=proj_input("cash_yld", FMT_PCT), fmt=FMT_PCT2)
    rows_a["debt_rate"] = A.line("debt_rate", "Interest rate on opening debt",
        hist=lambda c, p: f"={h('Interest Expense', c)}/{h('Total Debt', p)}" if p else None,
        proj=proj_input("debt_rate", FMT_PCT), fmt=FMT_PCT2)
    rows_a["payout"] = A.line("payout", "Dividend payout ratio",
        hist=lambda c, p: f"=-{h('Dividends Paid', c)}/{h('Net Income', c)}", proj=proj_input("payout", FMT_PCT), fmt=FMT_PCT,
        note="FY2024 includes the $15/share special dividend")
    rows_a["buyback"] = A.line("buyback", "Buybacks % of net income",
        hist=lambda c, p: f"=-{h('Share Repurchases', c)}/{h('Net Income', c)}", proj=proj_input("buyback", FMT_PCT), fmt=FMT_PCT)
    rows_a["share_chg"] = A.line("share_chg", "Change in share count",
        hist=lambda c, p: f"={h('Shares Outstanding', c)}/{h('Shares Outstanding', p)}-1" if p else None,
        proj=proj_input("share_chg", FMT_PCT), fmt=FMT_PCT2)
    rows_a["debt_chg"] = A.line("debt_chg", "Net debt issuance / (repayment), $m",
        hist=None, proj=proj_input("debt_chg", FMT_M), fmt=FMT_M)
    for r in rows_a.values():
        styled_inputs(r)

    def a(key: str, col: str) -> str:
        return f"Assumptions!{col}{A[key]}"

    # ---------------------------------------------------------------- Model: IS / BS / CF
    M.title("Integrated Three-Statement Model — Costco Wholesale (COST)",
            "Income statement, balance sheet and cash flow are fully linked; the balance check must equal zero in every year.")
    M.header()

    # Pre-compute row positions that BS/CF formulas reference before the rows exist.
    # Layout is deterministic, so we write IS, then BS, then CF, and patch forward references with a second pass.
    fwd: dict[str, int] = {}

    def m(key: str, col: str) -> str:
        return f"{col}{M[key] if key in M.rows else fwd[key]}"

    def link(item):  # historical link from Historicals sheet (green)
        return lambda c, p: f"={h(item, c)}"

    def neg_link(item):
        return lambda c, p: f"=-{h(item, c)}"

    def write_statements():
        M.r = 7
        M.rows.clear()
        M.section("INCOME STATEMENT")
        M.line("rev", "Revenue", hist=link("Revenue"), hist_font=F_LINK,
               proj=lambda c, p: f"={p}{M['rev']}*(1+{a('growth', c)})", bold=True)
        M.line("cogs", "Cost of goods sold", hist=neg_link("COGS"), hist_font=F_LINK,
               proj=lambda c, p: f"=-{c}{M['rev']}*(1-{a('gm', c)})")
        M.line("gp", "Gross profit", hist=lambda c, p: f"={c}{M['rev']}+{c}{M['cogs']}",
               proj=lambda c, p: f"={c}{M['rev']}+{c}{M['cogs']}", bold=True, total=True)
        M.line("sga", "SG&A", hist=neg_link("SG&A"), hist_font=F_LINK,
               proj=lambda c, p: f"=-{c}{M['rev']}*{a('sga', c)}")
        M.line("ebit", "Operating income (EBIT)", hist=lambda c, p: f"={c}{M['gp']}+{c}{M['sga']}",
               proj=lambda c, p: f"={c}{M['gp']}+{c}{M['sga']}", bold=True, total=True)
        M.line("int", "Interest expense", hist=neg_link("Interest Expense"), hist_font=F_LINK,
               proj=lambda c, p: f"=-{a('debt_rate', c)}*{m('debt', p)}")
        M.line("oth", "Interest & other income",
               hist=lambda c, p: f"={h('Pretax Income', c)}-{h('Operating Income', c)}+{h('Interest Expense', c)}",
               proj=lambda c, p: f"={a('cash_yld', c)}*{m('cash', p)}")
        M.line("ebt", "Pre-tax income", hist=lambda c, p: f"=SUM({c}{M['ebit']}:{c}{M['oth']})",
               proj=lambda c, p: f"=SUM({c}{M['ebit']}:{c}{M['oth']})", bold=True, total=True)
        M.line("tax", "Income tax", hist=neg_link("Tax Provision"), hist_font=F_LINK,
               proj=lambda c, p: f"=-{c}{M['ebt']}*{a('tax', c)}")
        M.line("ni", "Net income", hist=lambda c, p: f"={c}{M['ebt']}+{c}{M['tax']}",
               proj=lambda c, p: f"={c}{M['ebt']}+{c}{M['tax']}", bold=True, total=True)
        M.line("shares", "Shares outstanding (m)", hist=link("Shares Outstanding"), hist_font=F_LINK,
               proj=lambda c, p: f"={p}{M['shares']}*(1+{a('share_chg', c)})", fmt=FMT_M1)
        M.line("eps", "EPS ($)", hist=lambda c, p: f"={c}{M['ni']}/{c}{M['shares']}",
               proj=lambda c, p: f"={c}{M['ni']}/{c}{M['shares']}", fmt=FMT_USD)
        M.line("dps", "Dividends per share ($)", hist=lambda c, p: f"=-{m('div', c)}/{c}{M['shares']}",
               proj=lambda c, p: f"=-{m('div', c)}/{c}{M['shares']}", fmt=FMT_USD)
        M.r += 1
        M.line("da", "Memo: D&A", hist=link("D&A"), hist_font=F_LINK,
               proj=lambda c, p: f"={c}{M['rev']}*{a('da', c)}")
        M.line("ebitda", "Memo: EBITDA", hist=lambda c, p: f"={c}{M['ebit']}+{c}{M['da']}",
               proj=lambda c, p: f"={c}{M['ebit']}+{c}{M['da']}", bold=True)
        M.line("sbc", "Memo: stock-based comp", hist=link("Stock-Based Compensation"), hist_font=F_LINK,
               proj=lambda c, p: f"={c}{M['rev']}*{a('sbc', c)}")
        M.line("gm_pct", "Gross margin", hist=lambda c, p: f"={c}{M['gp']}/{c}{M['rev']}",
               proj=lambda c, p: f"={c}{M['gp']}/{c}{M['rev']}", fmt=FMT_PCT2)
        M.line("ebit_pct", "EBIT margin", hist=lambda c, p: f"={c}{M['ebit']}/{c}{M['rev']}",
               proj=lambda c, p: f"={c}{M['ebit']}/{c}{M['rev']}", fmt=FMT_PCT2)
        M.line("ni_pct", "Net margin", hist=lambda c, p: f"={c}{M['ni']}/{c}{M['rev']}",
               proj=lambda c, p: f"={c}{M['ni']}/{c}{M['rev']}", fmt=FMT_PCT2)

        M.section("BALANCE SHEET")
        M.line("cash", "Cash & short-term investments", hist=link("Cash & ST Investments"), hist_font=F_LINK,
               proj=lambda c, p: f"={m('cash_end', c)}")
        M.line("ar", "Receivables", hist=link("Receivables"), hist_font=F_LINK,
               proj=lambda c, p: f"={c}{M['rev']}*{a('dso', c)}/365")
        M.line("inv", "Merchandise inventories", hist=link("Inventory"), hist_font=F_LINK,
               proj=lambda c, p: f"=-{c}{M['cogs']}*{a('dio', c)}/365")
        M.line("oca", "Other current assets",
               hist=lambda c, p: f"={h('Total Current Assets', c)}-{h('Cash & ST Investments', c)}-{h('Receivables', c)}-{h('Inventory', c)}",
               proj=lambda c, p: f"={p}{M['oca']}*(1+{a('growth', c)})")
        M.line("ppe", "Net property & equipment", hist=link("Net PP&E"), hist_font=F_LINK,
               proj=lambda c, p: f"={p}{M['ppe']}-{m('capex_cf', c)}-{c}{M['da']}")
        M.line("onca", "Other non-current assets (incl. leases)",
               hist=lambda c, p: f"={h('Total Assets', c)}-{h('Total Current Assets', c)}-{h('Net PP&E', c)}",
               proj=lambda c, p: f"={p}{M['onca']}*(1+{a('growth', c)})")
        M.line("ta", "Total assets", hist=lambda c, p: f"=SUM({c}{M['cash']}:{c}{M['onca']})",
               proj=lambda c, p: f"=SUM({c}{M['cash']}:{c}{M['onca']})", bold=True, total=True)
        M.r += 1
        M.line("ap", "Accounts payable", hist=link("Accounts Payable"), hist_font=F_LINK,
               proj=lambda c, p: f"=-{c}{M['cogs']}*{a('dpo', c)}/365")
        M.line("debt", "Total debt (incl. finance leases)", hist=link("Total Debt"), hist_font=F_LINK,
               proj=lambda c, p: f"={p}{M['debt']}+{a('debt_chg', c)}")
        M.line("ol", "Other liabilities",
               hist=lambda c, p: f"={h('Total Liabilities', c)}-{h('Accounts Payable', c)}-{h('Total Debt', c)}",
               proj=lambda c, p: f"={p}{M['ol']}*(1+{a('growth', c)})")
        M.line("tl", "Total liabilities", hist=lambda c, p: f"=SUM({c}{M['ap']}:{c}{M['ol']})",
               proj=lambda c, p: f"=SUM({c}{M['ap']}:{c}{M['ol']})", bold=True, total=True)
        M.line("eq", "Total equity", hist=link("Total Equity"), hist_font=F_LINK,
               proj=lambda c, p: f"={p}{M['eq']}+{c}{M['ni']}+{c}{M['sbc']}+{m('div', c)}+{m('bb', c)}")
        M.line("tle", "Total liabilities & equity", hist=lambda c, p: f"={c}{M['tl']}+{c}{M['eq']}",
               proj=lambda c, p: f"={c}{M['tl']}+{c}{M['eq']}", bold=True, total=True)
        M.line("check", "Balance check (should be 0)", hist=lambda c, p: f"=ROUND({c}{M['ta']}-{c}{M['tle']},3)",
               proj=lambda c, p: f"=ROUND({c}{M['ta']}-{c}{M['tle']},3)", fmt='0.000')

        M.section("CASH FLOW STATEMENT")
        M.line("ni_cf", "Net income", proj=lambda c, p: f"={c}{M['ni']}")
        M.line("da_cf", "Depreciation & amortisation", proj=lambda c, p: f"={c}{M['da']}")
        M.line("sbc_cf", "Stock-based compensation", proj=lambda c, p: f"={c}{M['sbc']}")
        M.line("d_ar", "(Increase) / decrease in receivables", proj=lambda c, p: f"={p}{M['ar']}-{c}{M['ar']}")
        M.line("d_inv", "(Increase) / decrease in inventory", proj=lambda c, p: f"={p}{M['inv']}-{c}{M['inv']}")
        M.line("d_ap", "Increase / (decrease) in payables", proj=lambda c, p: f"={c}{M['ap']}-{p}{M['ap']}")
        M.line("d_oth", "Change in other operating assets & liabilities",
               proj=lambda c, p: (f"=({p}{M['oca']}-{c}{M['oca']})+({p}{M['onca']}-{c}{M['onca']})"
                                  f"+({c}{M['ol']}-{p}{M['ol']})"),
               note="Deferred membership fees, accrued liabilities etc. scale with revenue")
        M.line("cfo", "Cash from operations", hist=link("Operating Cash Flow"), hist_font=F_LINK,
               proj=lambda c, p: f"=SUM({c}{M['ni_cf']}:{c}{M['d_oth']})", bold=True, total=True)
        M.line("capex_cf", "Capital expenditure", hist=link("Capex"), hist_font=F_LINK,
               proj=lambda c, p: f"=-{c}{M['rev']}*{a('capex', c)}")
        M.line("div", "Dividends paid", hist=link("Dividends Paid"), hist_font=F_LINK,
               proj=lambda c, p: f"=-{c}{M['ni']}*{a('payout', c)}")
        M.line("bb", "Share repurchases", hist=link("Share Repurchases"), hist_font=F_LINK,
               proj=lambda c, p: f"=-{c}{M['ni']}*{a('buyback', c)}")
        M.line("debt_cf", "Net debt issuance / (repayment)", proj=lambda c, p: f"={a('debt_chg', c)}")
        M.line("net_cf", "Net change in cash",
               proj=lambda c, p: f"={c}{M['cfo']}+{c}{M['capex_cf']}+{c}{M['div']}+{c}{M['bb']}+{c}{M['debt_cf']}",
               bold=True, total=True)
        M.line("cash_beg", "Beginning cash", proj=lambda c, p: f"={p}{M['cash']}")
        M.line("cash_end", "Ending cash", proj=lambda c, p: f"={c}{M['cash_beg']}+{c}{M['net_cf']}", bold=True)
        M.r += 1
        M.line("fcf", "Free cash flow (CFO – capex)", hist=lambda c, p: f"={c}{M['cfo']}+{c}{M['capex_cf']}",
               proj=lambda c, p: f"={c}{M['cfo']}+{c}{M['capex_cf']}", bold=True)
        M.line("fcf_ps", "FCF per share ($)", hist=lambda c, p: f"={c}{M['fcf']}/{c}{M['shares']}",
               proj=lambda c, p: f"={c}{M['fcf']}/{c}{M['shares']}", fmt=FMT_USD)

    # Pass 1 discovers row numbers; pass 2 writes formulas with all forward references resolved.
    import openpyxl
    ws_tmp = openpyxl.Workbook().active
    real_ws, M.ws = M.ws, ws_tmp
    fwd.update({"debt": 0, "cash": 0, "cash_end": 0, "capex_cf": 0, "div": 0, "bb": 0})
    write_statements()
    fwd.update(M.rows)
    M.ws = real_ws
    write_statements()
    ws_m.conditional_formatting.add(
        f"C{M['check']}:{LAST}{M['check']}",
        CellIsRule(operator="notEqual", formula=["0"], fill=PatternFill("solid", fgColor="FFC7CE")))

    # ---------------------------------------------------------------- Comps
    C = ws_c
    C["A1"], C["A1"].font = "Trading Comparables — Warehouse Clubs & Discount Retail", F_TITLE
    C["A2"], C["A2"].font = f"Market data snapshot {mkt['as_of']} (Yahoo Finance). LTM = last twelve months; NTM = next twelve months consensus.", F_NOTE
    heads = ["Ticker", "Company", "Price", "Market Cap", "EV", "Revenue LTM", "EBITDA LTM", "EPS LTM", "EPS NTM",
             "Rev Growth", "EBITDA Mgn", "EV / Revenue", "EV / EBITDA", "P/E LTM", "P/E NTM"]
    for j, t in enumerate(heads, 1):
        cell = C.cell(4, j, t)
        cell.font, cell.fill = F_HEAD, FILL_HEAD
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    peers = [t for t in comps.index if t != "COST"]
    p0, p1 = 5, 4 + len(peers)
    cr = p1 + 8                      # subject company row, below the peer statistics
    comp_row = {tk: p0 + i for i, tk in enumerate(peers)} | {"COST": cr}
    for tk in peers + ["COST"]:
        row = comps.loc[tk]
        r = comp_row[tk]
        vals = [tk, row["Company"], row["Price"], row["Market Cap ($m)"], row["Enterprise Value ($m)"],
                row["Revenue LTM ($m)"], row["EBITDA LTM ($m)"], row["EPS LTM"], row["EPS NTM"],
                row["Revenue Growth"], row["EBITDA Margin"]]
        fmts = [None, None, FMT_USD, FMT_M, FMT_M, FMT_M, FMT_M, FMT_USD, FMT_USD, FMT_PCT, FMT_PCT]
        for j, (v, f) in enumerate(zip(vals, fmts), 1):
            cell = C.cell(r, j, v)
            cell.font = F_INPUT if j > 2 else (F_BOLD if tk == "COST" else F_CALC)
            if f:
                cell.number_format = f
        C.cell(r, 12, f"=E{r}/F{r}").number_format = FMT_X
        C.cell(r, 13, f"=E{r}/G{r}").number_format = FMT_X
        C.cell(r, 14, f"=C{r}/H{r}").number_format = FMT_X
        C.cell(r, 15, f"=C{r}/I{r}").number_format = FMT_X
        if tk == "COST":
            for j in range(1, 16):
                C.cell(r, j).fill = FILL_KEY
    stats_row = {}
    r = p1 + 1
    for label, fn in [("Peer max", "MAX"), ("Peer 75th pct", "QUARTILE|3"), ("Peer median", "MEDIAN"),
                      ("Peer 25th pct", "QUARTILE|1"), ("Peer min", "MIN")]:
        C.cell(r, 2, label).font = F_BOLD
        for j in range(10, 16):
            col = get_column_letter(j)
            f, *arg = fn.split("|")
            formula = f"={f}({col}{p0}:{col}{p1}{',' + arg[0] if arg else ''})"
            cell = C.cell(r, j, formula)
            cell.number_format = FMT_PCT if j < 12 else FMT_X
            cell.font = F_BOLD if label == "Peer median" else F_CALC
        stats_row[label] = r
        r += 1
    C.cell(cr - 1, 1, "Subject company").font = F_SECTION

    r = cr + 3
    C.cell(r, 1, "Implied COST share price").font = F_SECTION
    C.cell(r + 1, 2, "Method").font = F_BOLD
    for j, t in enumerate(["25th pct", "Median", "75th pct"], 3):
        C.cell(r + 1, j, t).font = F_BOLD
    net_debt = f"(E{cr}-D{cr})"
    shares = f"(D{cr}/C{cr})"
    implied = {}
    for i, (label, col, base) in enumerate([
        ("EV / EBITDA (LTM)", "M", f"G{cr}"),
        ("P/E (NTM)", "O", f"I{cr}"),
    ]):
        rr = r + 2 + i
        C.cell(rr, 2, label)
        for j, stat in enumerate(["Peer 25th pct", "Peer median", "Peer 75th pct"], 3):
            mult = f"{col}{stats_row[stat]}"
            f = (f"=({mult}*{base}-{net_debt})/{shares}" if col == "M" else f"={mult}*{base}")
            C.cell(rr, j, f).number_format = FMT_USD
        implied[label] = rr
    rr = r + 4
    C.cell(rr, 2, "COST premium to peer median EV/EBITDA")
    C.cell(rr, 4, f"=M{cr}/M{stats_row['Peer median']}-1").number_format = FMT_PCT
    C.cell(rr + 1, 2, "COST premium to peer median P/E (NTM)")
    C.cell(rr + 1, 4, f"=O{cr}/O{stats_row['Peer median']}-1").number_format = FMT_PCT
    C.column_dimensions["A"].width = 9
    C.column_dimensions["B"].width = 34
    for j in range(3, 16):
        C.column_dimensions[get_column_letter(j)].width = 12
    C.row_dimensions[4].height = 30
    C.freeze_panes = "C5"

    # ---------------------------------------------------------------- DCF
    D = ws_d
    D["A1"], D["A1"].font = "Discounted Cash Flow Valuation — Costco Wholesale (COST)", F_TITLE
    D["A2"], D["A2"].font = (f"{N_PROJ}-year unlevered FCF, mid-year discounting. Terminal value by value-driver perpetuity "
                            "(NOPAT x (1 - g/RONIC) / (WACC - g)) and exit multiple. SBC treated as a real cost (not added back)."), F_NOTE
    last = HIST[-1]
    inputs = [
        ("price", "Current share price", f"=Comps!C{cr}", FMT_USD, F_LINK),
        ("shares", "Shares outstanding (m)", f"=Model!{last}{M['shares']}", FMT_M1, F_LINK),
        ("mcap", "Market capitalisation", "=C5*C6", FMT_M, F_CALC),
        ("debt", "Total debt (latest FY)", f"=Model!{last}{M['debt']}", FMT_M, F_LINK),
        ("cash", "Cash & ST investments (latest FY)", f"=Model!{last}{M['cash']}", FMT_M, F_LINK),
        (None, None, None, None, None),
        ("rf", "Risk-free rate (10Y UST)", mkt["risk_free_10y"], FMT_PCT2, F_INPUT),
        ("beta", "Equity beta (5Y monthly)", mkt["beta"], '0.00', F_INPUT),
        ("erp", "Equity risk premium", DEFAULTS.erp, FMT_PCT2, F_INPUT),
        ("ke", "Cost of equity (CAPM)", "=C11+C12*C13", FMT_PCT2, F_CALC),
        ("kd", "Pre-tax cost of debt", round(mkt["risk_free_10y"] + DEFAULTS.kd_spread, 4), FMT_PCT2, F_INPUT),
        ("t", "Tax rate", f"=Assumptions!G{A['tax']}", FMT_PCT, F_LINK),
        ("we", "Equity weight E/(D+E)", "=C7/(C7+C8)", FMT_PCT, F_CALC),
        ("wacc", "WACC", "=C17*C14+(1-C17)*C15*(1-C16)", FMT_PCT2, F_CALC),
        (None, None, None, None, None),
        ("g", "Terminal growth rate", DEFAULTS.terminal_growth, FMT_PCT2, F_INPUT),
        ("exit", "Exit EV / EBITDA multiple", DEFAULTS.exit_multiple, FMT_X, F_INPUT),
        ("ronic", "Return on new invested capital (terminal)", DEFAULTS.ronic, FMT_PCT, F_INPUT),
    ]
    D["A4"], D["A4"].font = "Inputs", F_SECTION
    ref = {}
    for i, (key, label, val, fmt, font) in enumerate(inputs):
        rr = 5 + i
        if key is None:
            continue
        D.cell(rr, 2, label)
        cell = D.cell(rr, 3, val)
        cell.number_format, cell.font = fmt, font
        if font is F_INPUT:
            cell.fill = FILL_INPUT
        ref[key] = f"$C${rr}"
    D.cell(13, 4, "Long-run US estimates range ~4.5–6%; 5.0% used").font = F_NOTE
    D.cell(15, 4, "AA-rated issuer: risk-free + ~75bp").font = F_NOTE
    D.cell(21, 4, "Costco's own LTM multiple is ~30x; peer median ~14x").font = F_NOTE
    D.cell(22, 4, "Terminal reinvestment = g / RONIC (value-driver formula)").font = F_NOTE

    r0 = 25
    D.cell(r0, 1, "Unlevered free cash flow").font = F_SECTION
    for col, y in zip(PROJ, years[4:]):
        cell = D[f"{col}{r0}"]
        cell.value, cell.font, cell.fill = y, F_HEAD, FILL_HEAD
        cell.alignment = Alignment(horizontal="right")
    rows_d = {}
    dcf_lines = [
        ("ebit", "EBIT", lambda c: f"=Model!{c}{M['ebit']}"),
        ("tax", "Less: taxes on EBIT", lambda c: f"=-{c}{r0+1}*Assumptions!{c}{A['tax']}"),
        ("nopat", "NOPAT", lambda c: f"={c}{r0+1}+{c}{r0+2}"),
        ("da", "Plus: D&A", lambda c: f"=Model!{c}{M['da']}"),
        ("capex", "Less: capex", lambda c: f"=Model!{c}{M['capex_cf']}"),
        ("nwc", "Plus / (less): change in working capital & other items",
         lambda c: f"=Model!{c}{M['d_ar']}+Model!{c}{M['d_inv']}+Model!{c}{M['d_ap']}+Model!{c}{M['d_oth']}"),
        ("ufcf", "Unlevered free cash flow", lambda c: f"={c}{r0+3}+{c}{r0+4}+{c}{r0+5}+{c}{r0+6}"),
        ("period", "Discount period (mid-year)", lambda c: PROJ.index(c) + 0.5),
        ("df", "Discount factor", lambda c: f"=1/(1+{ref['wacc']})^{c}{r0+8}"),
        ("pv", "PV of UFCF", lambda c: f"={c}{r0+7}*{c}{r0+9}"),
    ]
    for i, (key, label, fn) in enumerate(dcf_lines):
        rr = r0 + 1 + i
        rows_d[key] = rr
        D.cell(rr, 2, label).font = F_BOLD if key in ("nopat", "ufcf", "pv") else F_CALC
        for c in PROJ:
            cell = D[f"{c}{rr}"]
            cell.value = fn(c)
            cell.number_format = {"period": '0.0', "df": '0.0000'}.get(key, FMT_M)
            cell.font = F_LINK if str(cell.value).startswith("=Model") else F_CALC
            if key in ("nopat", "ufcf"):
                cell.border = TOP
    uf = f"$G${rows_d['ufcf']}:${LAST}${rows_d['ufcf']}"
    per = f"$G${rows_d['period']}:${LAST}${rows_d['period']}"

    r1 = r0 + 13
    D.cell(r1, 1, "Valuation").font = F_SECTION
    D.cell(r1, 3, "Perpetuity growth").font = F_BOLD
    D.cell(r1, 4, "Exit multiple").font = F_BOLD
    val_lines = [
        ("Sum of PV of UFCF", f"=SUM(G{rows_d['pv']}:{LAST}{rows_d['pv']})", f"=SUM(G{rows_d['pv']}:{LAST}{rows_d['pv']})", FMT_M),
        ("Terminal value", f"={LAST}{rows_d['nopat']}*(1+{ref['g']})*(1-{ref['g']}/{ref['ronic']})/({ref['wacc']}-{ref['g']})",
         f"=Model!{LAST}{M['ebitda']}*{ref['exit']}", FMT_M),
        ("PV of terminal value", f"=C{r1+2}/(1+{ref['wacc']})^{N_PROJ}", f"=D{r1+2}/(1+{ref['wacc']})^{N_PROJ}", FMT_M),
        ("Enterprise value", f"=C{r1+1}+C{r1+3}", f"=D{r1+1}+D{r1+3}", FMT_M),
        ("Less: debt", f"=-{ref['debt']}", f"=-{ref['debt']}", FMT_M),
        ("Plus: cash", f"={ref['cash']}", f"={ref['cash']}", FMT_M),
        ("Equity value", f"=SUM(C{r1+4}:C{r1+6})", f"=SUM(D{r1+4}:D{r1+6})", FMT_M),
        ("Implied value per share", f"=C{r1+7}/{ref['shares']}", f"=D{r1+7}/{ref['shares']}", FMT_USD),
        ("Upside / (downside) vs current", f"=C{r1+8}/{ref['price']}-1", f"=D{r1+8}/{ref['price']}-1", FMT_PCT),
        ("Terminal value % of EV", f"=C{r1+3}/C{r1+4}", f"=D{r1+3}/D{r1+4}", FMT_PCT),
        ("Implied terminal EV / EBITDA", f"=C{r1+2}/Model!{LAST}{M['ebitda']}", f"=D{r1+2}/Model!{LAST}{M['ebitda']}", FMT_X),
    ]
    for i, (label, f1, f2, fmt) in enumerate(val_lines):
        rr = r1 + 1 + i
        D.cell(rr, 2, label).font = F_BOLD if label.startswith(("Enterprise", "Equity", "Implied value")) else F_CALC
        c1, c2 = D.cell(rr, 3, f1), D.cell(rr, 4, f2)
        c1.number_format = c2.number_format = fmt
        if label.startswith("Implied value"):
            c1.fill = c2.fill = FILL_KEY
    dcf_px_row = r1 + 8

    # Sensitivity: implied price across WACC x terminal growth (closed-form, no data tables)
    r2 = r1 + 14
    D.cell(r2, 1, "Sensitivity: implied share price (perpetuity growth method)").font = F_SECTION
    D.cell(r2 + 1, 2, "WACC ↓  /  terminal growth →").font = F_NOTE
    g_vals = [0.020, 0.025, 0.030, 0.035, 0.040]
    w_off = [-0.01, -0.005, 0.0, 0.005, 0.01]
    for j, g in enumerate(g_vals):
        cell = D.cell(r2 + 1, 3 + j, g)
        cell.number_format, cell.font, cell.fill = FMT_PCT, F_BOLD, FILL_KEY
    for i, dw in enumerate(w_off):
        rr = r2 + 2 + i
        wc = D.cell(rr, 2, f"={ref['wacc']}+({dw})")
        wc.number_format, wc.font, wc.fill = FMT_PCT2, F_BOLD, FILL_KEY
        for j in range(len(g_vals)):
            gcol = get_column_letter(3 + j)
            w, g = f"$B{rr}", f"{gcol}${r2+1}"
            f = (f"=(SUMPRODUCT({uf}/(1+{w})^{per})+${LAST}${rows_d['nopat']}*(1+{g})*(1-{g}/{ref['ronic']})/({w}-{g})/(1+{w})^{N_PROJ}"
                 f"-{ref['debt']}+{ref['cash']})/{ref['shares']}")
            D.cell(rr, 3 + j, f).number_format = FMT_USD

    r3 = r2 + 9
    D.cell(r3, 1, "Sensitivity: implied share price (exit multiple method)").font = F_SECTION
    D.cell(r3 + 1, 2, "WACC ↓  /  exit EV/EBITDA →").font = F_NOTE
    m_vals = [14.0, 17.0, 20.0, 23.0, 26.0]
    for j, mv in enumerate(m_vals):
        cell = D.cell(r3 + 1, 3 + j, mv)
        cell.number_format, cell.font, cell.fill = FMT_X, F_BOLD, FILL_KEY
    for i, dw in enumerate(w_off):
        rr = r3 + 2 + i
        wc = D.cell(rr, 2, f"={ref['wacc']}+({dw})")
        wc.number_format, wc.font, wc.fill = FMT_PCT2, F_BOLD, FILL_KEY
        for j in range(len(m_vals)):
            mcol = get_column_letter(3 + j)
            w, mult = f"$B{rr}", f"{mcol}${r3+1}"
            f = (f"=(SUMPRODUCT({uf}/(1+{w})^{per})+Model!${LAST}${M['ebitda']}*{mult}/(1+{w})^{N_PROJ}"
                 f"-{ref['debt']}+{ref['cash']})/{ref['shares']}")
            D.cell(rr, 3 + j, f).number_format = FMT_USD

    D.column_dimensions["A"].width = 4
    D.column_dimensions["B"].width = 44
    for col in "CDEFGHIJK":
        D.column_dimensions[col].width = 14

    # ---------------------------------------------------------------- Cover
    cv = cover
    cv["B2"], cv["B2"].font = "Costco Wholesale Corporation (NASDAQ: COST)", Font(size=20, bold=True, color=NAVY)
    cv["B3"], cv["B3"].font = "Integrated Three-Statement Model, DCF & Trading Comparables", Font(size=13, color="404040")
    cv["B4"], cv["B4"].font = f"Data as of {mkt['as_of']}  |  USD millions unless stated", F_NOTE
    cv["B6"], cv["B6"].font = "Valuation summary", F_SECTION
    summary = [
        ("Current share price", f"=DCF!{ref['price']}"),
        ("DCF — perpetuity growth", f"=DCF!C{dcf_px_row}"),
        ("DCF — exit multiple", f"=DCF!D{dcf_px_row}"),
        ("Comps — peer median EV/EBITDA", f"=Comps!D{implied['EV / EBITDA (LTM)']}"),
        ("Comps — peer median P/E (NTM)", f"=Comps!D{implied['P/E (NTM)']}"),
        ("WACC", f"=DCF!{ref['wacc']}"),
        ("Model balance check (all years)", f"=IF(SUMPRODUCT(ABS(Model!C{M['check']}:{LAST}{M['check']}))<0.01,\"OK\",\"ERROR\")"),
    ]
    for i, (label, f) in enumerate(summary):
        cv.cell(7 + i, 2, label)
        cell = cv.cell(7 + i, 4, f)
        cell.number_format = FMT_PCT2 if label == "WACC" else FMT_USD
        cell.font = F_BOLD
    cv["B16"], cv["B16"].font = "Sheet guide", F_SECTION
    guide = [
        ("Historicals", "Reported financials (inputs)"),
        ("Assumptions", "Historical ratios and projection drivers"),
        ("Model", "Linked income statement, balance sheet, cash flow"),
        ("DCF", "WACC, unlevered FCF, terminal value, sensitivities"),
        ("Comps", "Peer multiples and implied valuation"),
    ]
    for i, (s, d) in enumerate(guide):
        cv.cell(17 + i, 2, s).font = F_BOLD
        cv.cell(17 + i, 3, d)
    cv["B23"], cv["B23"].font = "Colour convention", F_SECTION
    for i, (txt, font) in enumerate([("Blue = hard-coded input / historical data", F_INPUT),
                                      ("Black = formula", F_CALC),
                                      ("Green = link to another sheet", F_LINK)]):
        cv.cell(24 + i, 2, txt).font = font
    cv.column_dimensions["A"].width = 3
    cv.column_dimensions["B"].width = 34
    cv.column_dimensions["C"].width = 48
    cv.column_dimensions["D"].width = 14
    cv.sheet_view.showGridLines = False

    for ws in (ws_h, ws_a, ws_m):
        ws.column_dimensions["A"].width = 46
        ws.column_dimensions["B"].width = 2
        for col in ALL:
            ws.column_dimensions[col].width = 12
        ws.column_dimensions[get_column_letter(NOTE_COL)].width = 60
        ws.freeze_panes = "C5"
    for ws in wb.worksheets:
        ws.sheet_properties.tabColor = NAVY if ws.title in ("Cover", "DCF") else "8EA9DB"

    OUT.parent.mkdir(exist_ok=True)
    wb.save(OUT)
    print(f"Saved {OUT}")


if __name__ == "__main__":
    build()
