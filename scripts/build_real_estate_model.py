"""Build models/Multifamily_Pro_Forma.xlsx: a formula-driven acquisition pro forma
(NOI, cap rate, debt schedule, cash-on-cash, levered/unlevered IRR, equity multiple).

The deal is illustrative; inputs mirror BASE_DEAL in finkit/real_estate.py.
"""
from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from finkit.real_estate import BASE_DEAL  # noqa: E402

OUT = ROOT / "models" / "Multifamily_Pro_Forma.xlsx"
NAVY = "1F3864"
F_TITLE = Font(size=16, bold=True, color=NAVY)
F_SEC = Font(size=11, bold=True, color=NAVY)
F_HEAD = Font(bold=True, color="FFFFFF")
F_IN = Font(color="0000FF")
F_B = Font(bold=True)
F_NOTE = Font(size=9, italic=True, color="7F7F7F")
FILL_HEAD = PatternFill("solid", fgColor=NAVY)
FILL_IN = PatternFill("solid", fgColor="FFF2CC")
FILL_KEY = PatternFill("solid", fgColor="DDEBF7")
TOP = Border(top=Side(style="thin", color="808080"))
USD = '$#,##0;($#,##0);"–"'
PCT = '0.00%'
X = '0.00"x"'

YCOLS = ["C", "D", "E", "F", "G", "H"]  # operating years 1..6 (year 6 = forward NOI for exit)
CFCOLS = ["C", "D", "E", "F", "G", "H"]  # cash flow years 0..5


def build() -> None:
    d = BASE_DEAL
    if d.hold_years != 5:
        raise ValueError("Workbook layout assumes a 5-year hold")
    wb = Workbook()
    ws = wb.active
    ws.title = "Pro Forma"
    ws.sheet_view.showGridLines = False
    ws["B1"], ws["B1"].font = "24-Unit Multifamily Acquisition — Pro Forma & Returns", F_TITLE
    ws["B2"], ws["B2"].font = ("Illustrative deal for analysis practice. Blue cells are inputs; everything else is "
                               "calculated."), F_NOTE

    ws["B4"], ws["B4"].font = "Assumptions", F_SEC
    inputs = [
        (5, "Purchase price", d.purchase_price, USD),
        (6, "Units", d.units, "0"),
        (7, "Monthly rent per unit", d.monthly_rent_per_unit, USD),
        (8, "Other income (parking, laundry, fees), annual", d.other_income_annual, USD),
        (9, "Vacancy & credit loss", d.vacancy_rate, PCT),
        (10, "Operating expenses % of EGI (Year 1)", d.opex_ratio, PCT),
        (11, "Capital reserves per unit per year", d.capex_reserve_per_unit, USD),
        (12, "Annual rent growth", d.rent_growth, PCT),
        (13, "Annual expense growth", d.expense_growth, PCT),
        (14, "Closing costs % of price", d.closing_costs_pct, PCT),
        (15, "Loan-to-value", d.ltv, PCT),
        (16, "Interest rate", d.interest_rate, PCT),
        (17, "Amortisation (years)", d.amort_years, "0"),
        (18, "Hold period (years)", d.hold_years, "0"),
        (19, "Exit cap rate (on forward NOI)", d.exit_cap_rate, PCT),
        (20, "Selling costs % of sale price", d.selling_costs_pct, PCT),
    ]
    for r, label, v, fmt in inputs:
        ws.cell(r, 2, label)
        c = ws.cell(r, 3, v)
        c.number_format, c.font, c.fill = fmt, F_IN, FILL_IN
    derived = [
        (22, "Loan amount", "=C5*C15", USD),
        (23, "Equity invested (down payment + closing costs)", "=C5*(1-C15+C14)", USD),
        (24, "Annual debt service", "=-PMT(C16/12,C17*12,C22)*12", USD),
        (25, "Price per unit", "=C5/C6", USD),
    ]
    for r, label, f, fmt in derived:
        ws.cell(r, 2, label)
        ws.cell(r, 3, f).number_format = fmt

    def header(r: int, label: str, years: list[int]) -> None:
        for col in range(2, 9):
            ws.cell(r, col).fill = FILL_HEAD
            ws.cell(r, col).font = F_HEAD
        ws.cell(r, 2, label)
        for col, y in zip(YCOLS, years):
            ws[f"{col}{r}"] = f"Year {y}"
            ws[f"{col}{r}"].alignment = Alignment(horizontal="right")

    header(27, "Operating statement", list(range(1, 7)))
    ops = [
        (28, "Gross potential rent", lambda c, y: f"=$C$6*$C$7*12*(1+$C$12)^{y - 1}"),
        (29, "Other income", lambda c, y: f"=$C$8*(1+$C$12)^{y - 1}"),
        (30, "Vacancy & credit loss", lambda c, y: f"=-({c}28+{c}29)*$C$9"),
        (31, "Effective gross income", lambda c, y: f"=SUM({c}28:{c}30)"),
        (32, "Operating expenses", lambda c, y: f"=-$C$31*$C$10*(1+$C$13)^{y - 1}"),
        (33, "Net operating income (NOI)", lambda c, y: f"={c}31+{c}32"),
        (34, "Capital reserves", lambda c, y: f"=-$C$6*$C$11*(1+$C$13)^{y - 1}"),
        (35, "Debt service", lambda c, y: "=-$C$24"),
        (36, "Cash flow before tax", lambda c, y: f"=SUM({c}33:{c}35)"),
        (37, "Debt service coverage (DSCR)", lambda c, y: f"={c}33/-{c}35"),
        (38, "Cash-on-cash return", lambda c, y: f"={c}36/$C$23"),
        (39, "Operating expense ratio", lambda c, y: f"=-{c}32/{c}31"),
    ]
    for r, label, fn in ops:
        bold = r in (31, 33, 36)
        ws.cell(r, 2, label).font = F_B if bold else Font()
        for y, col in enumerate(YCOLS, 1):
            c = ws[f"{col}{r}"]
            c.value = fn(col, y)
            c.number_format = X if r == 37 else PCT if r in (38, 39) else USD
            if bold:
                c.font, c.border = F_B, TOP

    header(41, "Debt schedule", list(range(1, 7)))
    for y, col in enumerate(YCOLS, 1):
        prev = "$C$22" if y == 1 else f"{YCOLS[y - 2]}42"
        ws[f"{col}42"] = f"=-FV($C$16/12,{y}*12,-$C$24/12,$C$22)"
        ws[f"{col}43"] = f"={prev}-{col}42"
        ws[f"{col}44"] = f"=$C$24-{col}43"
        for r in (42, 43, 44):
            ws[f"{col}{r}"].number_format = USD
    ws["B42"], ws["B43"], ws["B44"] = "Loan balance, end of year", "Principal repaid", "Interest paid"

    ws["B46"], ws["B46"].font = "Exit (end of Year 5)", F_SEC
    exit_rows = [
        (47, "Forward NOI (Year 6)", "=H33"),
        (48, "Gross sale price", "=C47/C19"),
        (49, "Selling costs", "=-C48*C20"),
        (50, "Loan payoff", "=-G42"),
        (51, "Net sale proceeds to equity", "=SUM(C48:C50)"),
    ]
    for r, label, f in exit_rows:
        ws.cell(r, 2, label).font = F_B if r == 51 else Font()
        ws.cell(r, 3, f).number_format = USD

    ws["B53"], ws["B53"].font = "Cash flows", F_SEC
    for col in range(2, 9):
        ws.cell(54, col).fill, ws.cell(54, col).font = FILL_HEAD, F_HEAD
    ws["B54"] = "Year"
    for y, col in enumerate(CFCOLS):
        ws[f"{col}54"] = y
        op = YCOLS[y - 1] if y else None
        if y == 0:
            ws[f"{col}55"] = "=-C23"
            ws[f"{col}56"] = "=-C5*(1+C14)"
        else:
            sale_l = "+C51" if y == 5 else ""
            sale_u = "+C48+C49" if y == 5 else ""
            ws[f"{col}55"] = f"={op}36{sale_l}"
            ws[f"{col}56"] = f"={op}33+{op}34{sale_u}"
        ws[f"{col}55"].number_format = ws[f"{col}56"].number_format = USD
    ws["B55"], ws["B56"] = "Levered (equity) cash flow", "Unlevered (all-cash) cash flow"

    ws["B58"], ws["B58"].font = "Returns summary", F_SEC
    returns = [
        (59, "Going-in cap rate (Yr 1 NOI / price)", "=C33/C5", PCT),
        (60, "Gross rent multiplier", "=C5/C28", X),
        (61, "Year 1 cash-on-cash", "=C38", PCT),
        (62, "Average cash-on-cash (Yrs 1–5)", "=AVERAGE(C36:G36)/C23", PCT),
        (63, "Year 1 DSCR", "=C37", X),
        (64, "Break-even occupancy", "=(-C32-C35)/(C28+C29)", PCT),
        (65, "Levered IRR", "=IRR(C55:H55)", PCT),
        (66, "Unlevered IRR", "=IRR(C56:H56)", PCT),
        (67, "Equity multiple", "=SUM(D55:H55)/C23", X),
        (68, "Mortgage constant (debt service / loan)", "=C24/C22", PCT),
    ]
    for r, label, f, fmt in returns:
        ws.cell(r, 2, label)
        c = ws.cell(r, 3, f)
        c.number_format, c.font, c.fill = fmt, F_B, FILL_KEY
    ws["D68"] = ('=IF(C59>C68,"Positive leverage: cap rate exceeds mortgage constant, debt lifts cash yield",'
                 '"Negative leverage: cap rate below mortgage constant, debt dilutes cash yield")')
    ws["D68"].font = F_NOTE

    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 46
    for col in "CDEFGH":
        ws.column_dimensions[col].width = 14
    OUT.parent.mkdir(exist_ok=True)
    wb.save(OUT)
    print(f"Saved {OUT}")


if __name__ == "__main__":
    build()
