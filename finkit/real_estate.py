"""Income-property pro forma: NOI, cap rate, debt service, cash-on-cash and IRR."""
from __future__ import annotations

from dataclasses import dataclass, replace

import numpy as np
import numpy_financial as npf
import pandas as pd


@dataclass(frozen=True)
class PropertyDeal:
    purchase_price: float
    units: int
    monthly_rent_per_unit: float
    other_income_annual: float = 0.0
    vacancy_rate: float = 0.05
    opex_ratio: float = 0.40              # operating expenses as % of EGI
    capex_reserve_per_unit: float = 300.0  # annual, below NOI
    rent_growth: float = 0.03
    expense_growth: float = 0.03
    ltv: float = 0.70
    interest_rate: float = 0.0675
    amort_years: int = 30
    closing_costs_pct: float = 0.02
    hold_years: int = 5
    exit_cap_rate: float = 0.065
    selling_costs_pct: float = 0.03

    @property
    def loan_amount(self) -> float:
        return self.purchase_price * self.ltv

    @property
    def equity_invested(self) -> float:
        return self.purchase_price * (1 - self.ltv + self.closing_costs_pct)

    @property
    def annual_debt_service(self) -> float:
        return -npf.pmt(self.interest_rate / 12, self.amort_years * 12, self.loan_amount) * 12


def loan_balance(deal: PropertyDeal, year: int) -> float:
    r, n = deal.interest_rate / 12, deal.amort_years * 12
    return float(-npf.fv(r, year * 12, npf.pmt(r, n, deal.loan_amount), deal.loan_amount))


def pro_forma(deal: PropertyDeal) -> pd.DataFrame:
    """Annual operating statement and levered cash flows over the hold period.

    Year N+1 NOI is projected so the exit is valued on forward NOI, the market convention.
    """
    years = np.arange(1, deal.hold_years + 2)
    gpr = deal.units * deal.monthly_rent_per_unit * 12 * (1 + deal.rent_growth) ** (years - 1)
    other = deal.other_income_annual * (1 + deal.rent_growth) ** (years - 1)
    vacancy = -(gpr + other) * deal.vacancy_rate
    egi = gpr + other + vacancy
    opex_y1 = egi[0] * deal.opex_ratio
    opex = -opex_y1 * (1 + deal.expense_growth) ** (years - 1)
    noi = egi + opex
    reserves = -deal.units * deal.capex_reserve_per_unit * (1 + deal.expense_growth) ** (years - 1)
    debt_service = -np.full(len(years), deal.annual_debt_service)
    cfbt = noi + reserves + debt_service

    df = pd.DataFrame({
        "Gross Potential Rent": gpr,
        "Other Income": other,
        "Vacancy & Credit Loss": vacancy,
        "Effective Gross Income": egi,
        "Operating Expenses": opex,
        "Net Operating Income": noi,
        "Capital Reserves": reserves,
        "Debt Service": debt_service,
        "Cash Flow Before Tax": cfbt,
    }, index=pd.Index(years, name="Year")).T
    return df


def deal_metrics(deal: PropertyDeal) -> dict[str, float]:
    pf = pro_forma(deal)
    h = deal.hold_years
    noi = pf.loc["Net Operating Income"]
    cfbt = pf.loc["Cash Flow Before Tax"]

    sale_price = noi[h + 1] / deal.exit_cap_rate
    net_sale = sale_price * (1 - deal.selling_costs_pct) - loan_balance(deal, h)

    flows = [-deal.equity_invested] + [cfbt[y] for y in range(1, h + 1)]
    flows[-1] += net_sale
    unlevered = [-deal.purchase_price * (1 + deal.closing_costs_pct)] + \
                [noi[y] + pf.loc["Capital Reserves"][y] for y in range(1, h + 1)]
    unlevered[-1] += sale_price * (1 - deal.selling_costs_pct)

    return {
        "Going-in Cap Rate": noi[1] / deal.purchase_price,
        "Year 1 NOI": noi[1],
        "Annual Debt Service": deal.annual_debt_service,
        "DSCR (Yr 1)": noi[1] / deal.annual_debt_service,
        "Year 1 Cash-on-Cash": cfbt[1] / deal.equity_invested,
        "Avg Cash-on-Cash": float(np.mean([cfbt[y] for y in range(1, h + 1)])) / deal.equity_invested,
        "Equity Invested": deal.equity_invested,
        "Exit Value": sale_price,
        "Net Sale Proceeds": net_sale,
        "Levered IRR": float(npf.irr(flows)),
        "Unlevered IRR": float(npf.irr(unlevered)),
        "Equity Multiple": sum(flows[1:]) / deal.equity_invested,
    }


BASE_DEAL = PropertyDeal(
    purchase_price=3_500_000, units=24, monthly_rent_per_unit=1_450, other_income_annual=14_400,
    vacancy_rate=0.06, opex_ratio=0.42, capex_reserve_per_unit=300, rent_growth=0.03, expense_growth=0.03,
    ltv=0.65, interest_rate=0.065, amort_years=30, closing_costs_pct=0.02, hold_years=5,
    exit_cap_rate=0.07, selling_costs_pct=0.03,
)


def max_price_for_target_irr(deal: PropertyDeal, target_irr: float) -> float:
    """Highest purchase price that still delivers `target_irr` levered (exit cap held constant)."""
    from scipy.optimize import brentq
    return brentq(lambda p: deal_metrics(replace(deal, purchase_price=p))["Levered IRR"] - target_irr,
                  deal.purchase_price * 0.5, deal.purchase_price * 1.5)


def irr_sensitivity(deal: PropertyDeal, exit_caps: list[float], rent_growths: list[float]) -> pd.DataFrame:
    grid = {
        f"{g:.1%}": [deal_metrics(replace(deal, exit_cap_rate=c, rent_growth=g))["Levered IRR"] for c in exit_caps]
        for g in rent_growths
    }
    df = pd.DataFrame(grid, index=[f"{c:.2%}" for c in exit_caps])
    df.index.name, df.columns.name = "Exit Cap", "Rent Growth"
    return df
