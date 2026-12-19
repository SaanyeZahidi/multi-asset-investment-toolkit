"""Python mirror of the Excel DCF (models/COST_Valuation_Model.xlsx).

The workbook is the primary deliverable; this module reproduces its DCF so that
scenarios and reverse-DCF solves can be run programmatically. tests/ asserts the
two agree to the cent.
"""
from __future__ import annotations

from dataclasses import dataclass, field, replace

import numpy as np
import pandas as pd
from scipy.optimize import brentq

N_PROJ = 10

BASE_DRIVERS: dict[str, list[float]] = {
    "growth":    [0.080, 0.075, 0.070, 0.0675, 0.065, 0.060, 0.055, 0.050, 0.045, 0.040],
    "gm":        [0.1280] * N_PROJ,
    "sga":       [0.0895] * N_PROJ,
    "da":        [0.0088] * N_PROJ,
    "capex":     [0.0215, 0.0215, 0.0210, 0.0205, 0.0200, 0.0195, 0.0190, 0.0180, 0.0170, 0.0160],
    "sbc":       [0.0030] * N_PROJ,
    "tax":       [0.2500] * N_PROJ,
    "dso":       [4.8] * N_PROJ,
    "dio":       [26.5] * N_PROJ,
    "dpo":       [31.0] * N_PROJ,
    "cash_yld":  [0.0350] + [0.0325] * (N_PROJ - 1),
    "debt_rate": [0.0200] * N_PROJ,
    "payout":    [0.27] * N_PROJ,
    "buyback":   [0.10] * N_PROJ,
    "share_chg": [-0.0010] * N_PROJ,
    "debt_chg":  [0.0] * N_PROJ,
}


@dataclass(frozen=True)
class DCFInputs:
    risk_free: float
    beta: float
    erp: float = 0.05
    kd_spread: float = 0.0075
    terminal_growth: float = 0.03
    exit_multiple: float = 20.0
    ronic: float = 0.20
    drivers: dict[str, list[float]] = field(default_factory=lambda: {k: list(v) for k, v in BASE_DRIVERS.items()})


def wacc(inp: DCFInputs, market_cap: float, debt: float) -> float:
    ke = inp.risk_free + inp.beta * inp.erp
    kd = round(inp.risk_free + inp.kd_spread, 4)
    we = market_cap / (market_cap + debt)
    return we * ke + (1 - we) * kd * (1 - inp.drivers["tax"][0])


def project_ufcf(fin: pd.DataFrame, drivers: dict[str, list[float]]) -> pd.DataFrame:
    last = fin.columns[-1]
    rev0 = fin.loc["Revenue", last]
    ar0, inv0, ap0 = fin.loc["Receivables", last], fin.loc["Inventory", last], fin.loc["Accounts Payable", last]
    oca0 = fin.loc["Total Current Assets", last] - fin.loc["Cash & ST Investments", last] - ar0 - inv0
    onca0 = fin.loc["Total Assets", last] - fin.loc["Total Current Assets", last] - fin.loc["Net PP&E", last]
    ol0 = fin.loc["Total Liabilities", last] - ap0 - fin.loc["Total Debt", last]

    d = {k: np.asarray(v, dtype=float) for k, v in drivers.items()}
    rev = rev0 * np.cumprod(1 + d["growth"])
    cogs = rev * (1 - d["gm"])
    ebit = rev - cogs - rev * d["sga"]
    nopat = ebit * (1 - d["tax"])
    da = rev * d["da"]
    capex = rev * d["capex"]
    ar, inv, ap = rev * d["dso"] / 365, cogs * d["dio"] / 365, cogs * d["dpo"] / 365
    scale = np.cumprod(1 + d["growth"])
    oca, onca, ol = oca0 * scale, onca0 * scale, ol0 * scale

    def delta(x, x0):
        return np.diff(np.concatenate([[x0], x]))

    wc_change = (-delta(ar, ar0) - delta(inv, inv0) + delta(ap, ap0)
                 - delta(oca, oca0) - delta(onca, onca0) + delta(ol, ol0))
    ufcf = nopat + da - capex + wc_change
    years = [f"FY{int(last[2:]) + i}E" for i in range(1, len(rev) + 1)]
    return pd.DataFrame({"Revenue": rev, "EBIT": ebit, "EBITDA": ebit + da, "NOPAT": nopat,
                         "D&A": da, "Capex": -capex, "Change in WC & other": wc_change, "UFCF": ufcf},
                        index=years).T


@dataclass
class DCFResult:
    wacc: float
    ev_perpetuity: float
    ev_exit: float
    price_perpetuity: float
    price_exit: float
    tv_share_perpetuity: float
    projection: pd.DataFrame


def run_dcf(fin: pd.DataFrame, inp: DCFInputs, price: float, wacc_override: float | None = None) -> DCFResult:
    last = fin.columns[-1]
    shares = fin.loc["Shares Outstanding", last]
    debt, cash = fin.loc["Total Debt", last], fin.loc["Cash & ST Investments", last]
    w = wacc_override if wacc_override is not None else wacc(inp, price * shares, debt)
    g = inp.terminal_growth

    proj = project_ufcf(fin, inp.drivers)
    n = proj.shape[1]
    periods = np.arange(n) + 0.5
    pv_fcf = float(np.sum(proj.loc["UFCF"].values / (1 + w) ** periods))
    tv_p = proj.loc["NOPAT"].iloc[-1] * (1 + g) * (1 - g / inp.ronic) / (w - g)
    tv_x = proj.loc["EBITDA"].iloc[-1] * inp.exit_multiple
    ev_p = pv_fcf + tv_p / (1 + w) ** n
    ev_x = pv_fcf + tv_x / (1 + w) ** n
    to_px = lambda ev: (ev - debt + cash) / shares  # noqa: E731
    return DCFResult(w, ev_p, ev_x, to_px(ev_p), to_px(ev_x), (tv_p / (1 + w) ** n) / ev_p, proj)


def reverse_dcf(fin: pd.DataFrame, inp: DCFInputs, price: float) -> dict[str, float]:
    """Solve for what the market price implies, changing one lever at a time."""
    base = run_dcf(fin, inp, price)

    def with_drivers(**over) -> DCFInputs:
        drv = {k: list(v) for k, v in inp.drivers.items()}
        drv.update(over)
        return replace(inp, drivers=drv)

    def growth_gap(x):
        return run_dcf(fin, with_drivers(growth=[x] * N_PROJ), price).price_perpetuity - price

    def margin_gap(dm):
        return run_dcf(fin, with_drivers(gm=[v + dm for v in inp.drivers["gm"]]), price).price_perpetuity - price

    def wacc_gap(w):
        return run_dcf(fin, inp, price, wacc_override=w).price_perpetuity - price

    implied_growth = brentq(growth_gap, 0.0, 0.5)
    implied_margin_uplift = brentq(margin_gap, 0.0, 0.2)
    implied_wacc = brentq(wacc_gap, inp.terminal_growth + 0.001, 0.2)
    base_ebit_margin = inp.drivers["gm"][0] - inp.drivers["sga"][0]
    return {
        "base_price": base.price_perpetuity,
        "base_wacc": base.wacc,
        "implied_10y_revenue_cagr": implied_growth,
        "implied_ebit_margin": base_ebit_margin + implied_margin_uplift,
        "base_ebit_margin": base_ebit_margin,
        "implied_wacc": implied_wacc,
    }
