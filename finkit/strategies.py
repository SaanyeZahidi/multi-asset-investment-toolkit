"""Expiry payoffs, strategy analytics and a systematic covered-call backtest.

A strategy is a list of legs. Each leg is stock or a European option, long
(qty > 0) or short (qty < 0), with the premium paid or received at entry.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Literal

import numpy as np
import pandas as pd

from .options import Option

LegKind = Literal["stock", "call", "put"]


@dataclass(frozen=True)
class Leg:
    kind: LegKind
    qty: float
    strike: float = 0.0
    premium: float = 0.0   # per unit; for stock this is the entry price

    def payoff(self, s_t: np.ndarray) -> np.ndarray:
        if self.kind == "stock":
            return self.qty * (s_t - self.premium)
        intrinsic = np.maximum(s_t - self.strike, 0) if self.kind == "call" else np.maximum(self.strike - s_t, 0)
        return self.qty * (intrinsic - self.premium)


@dataclass
class Strategy:
    name: str
    legs: list[Leg] = field(default_factory=list)

    def pnl(self, s_t: np.ndarray) -> np.ndarray:
        s_t = np.asarray(s_t, dtype=float)
        return sum(leg.payoff(s_t) for leg in self.legs)

    def net_premium(self) -> float:
        """Option premium received (+) or paid (-), excluding stock."""
        return -sum(l.qty * l.premium for l in self.legs if l.kind != "stock")

    def breakevens(self, lo: float, hi: float, n: int = 20_001) -> list[float]:
        grid = np.linspace(lo, hi, n)
        p = self.pnl(grid)
        sign = np.sign(p)
        sign[sign == 0] = 1          # treat an exact zero as non-negative so it is counted once
        idx = np.where(np.diff(sign) != 0)[0]
        return [float(grid[i] - p[i] * (grid[i + 1] - grid[i]) / (p[i + 1] - p[i])) for i in idx]

    def summary(self, spot: float, width: float = 1.0) -> dict[str, float | list[float]]:
        grid = np.linspace(1e-6, spot * (1 + width), 20_001)
        p = self.pnl(grid)
        upside_capped = abs(p[-1] - p[-2]) < 1e-9
        return {
            "max_profit": float(p.max()) if upside_capped else float("inf"),
            "max_loss": float(p.min()),
            "breakevens": [round(b, 2) for b in self.breakevens(grid[0], grid[-1])],
            "net_premium": round(self.net_premium(), 2),
        }


def _priced(kind: str, spot: float, strike: float, t: float, vol: float, rate: float, q: float) -> float:
    return Option(spot, strike, t, vol, rate, q, kind).price()


def build_standard_strategies(spot: float, t: float, vol: float, rate: float = 0.04,
                              q: float = 0.0, otm: float = 0.05) -> dict[str, Strategy]:
    """Covered call, cash-secured put, protective put and zero-ish-cost collar around `spot`."""
    k_call, k_put = round(spot * (1 + otm), 0), round(spot * (1 - otm), 0)
    c = _priced("call", spot, k_call, t, vol, rate, q)
    p = _priced("put", spot, k_put, t, vol, rate, q)
    return {
        "Covered Call": Strategy("Covered Call", [Leg("stock", 1, premium=spot), Leg("call", -1, k_call, c)]),
        "Cash-Secured Put": Strategy("Cash-Secured Put", [Leg("put", -1, k_put, p)]),
        "Protective Put": Strategy("Protective Put", [Leg("stock", 1, premium=spot), Leg("put", 1, k_put, p)]),
        "Collar": Strategy("Collar", [Leg("stock", 1, premium=spot), Leg("put", 1, k_put, p), Leg("call", -1, k_call, c)]),
    }


def strategy_greeks(strategy: Strategy, spot: float, t: float, vol: float,
                    rate: float = 0.04, q: float = 0.0) -> dict[str, float]:
    """Position Greeks per one share of underlying exposure."""
    totals = {"delta": 0.0, "gamma": 0.0, "theta": 0.0, "vega": 0.0}
    for leg in strategy.legs:
        if leg.kind == "stock":
            totals["delta"] += leg.qty
            continue
        g = Option(spot, leg.strike, t, vol, rate, q, leg.kind).greeks()
        for k in totals:
            totals[k] += leg.qty * g[k]
    return totals


def covered_call_backtest(prices: pd.Series, otm: float = 0.05, tenor_days: int = 21,
                          vol_window: int = 21, vol_premium: float = 0.0,
                          rate: float = 0.04, q: float = 0.0) -> pd.DataFrame:
    """Monthly-roll covered call vs buy-and-hold on daily closes.

    Historical option quotes are not used: each call is priced with Black-Scholes
    at trailing realised volatility (+ `vol_premium`) on the roll date. Realised
    vol typically sits below implied vol, so premiums are a conservative estimate.
    """
    prices = prices.dropna()
    log_ret = np.log(prices).diff()
    rv = log_ret.rolling(vol_window).std() * np.sqrt(252)

    rows, i = [], vol_window
    while i + tenor_days < len(prices):
        s0, s1 = prices.iloc[i], prices.iloc[i + tenor_days]
        sigma = rv.iloc[i] + vol_premium
        k = s0 * (1 + otm)
        prem = Option(s0, k, tenor_days / 252, sigma, rate, q, "call").price()
        cc_value = min(s1, k) + prem
        rows.append({
            "date": prices.index[i + tenor_days],
            "spot_start": s0, "spot_end": s1, "strike": k, "premium": prem, "vol_used": sigma,
            "called_away": s1 > k,
            "ret_hold": s1 / s0 - 1,
            "ret_cc": cc_value / s0 - 1,
        })
        i += tenor_days

    df = pd.DataFrame(rows).set_index("date")
    df["equity_hold"] = (1 + df["ret_hold"]).cumprod()
    df["equity_cc"] = (1 + df["ret_cc"]).cumprod()
    return df


def backtest_stats(df: pd.DataFrame, periods_per_year: float = 12.0) -> pd.DataFrame:
    out = {}
    for label, col in [("Buy & Hold", "ret_hold"), ("Covered Call", "ret_cc")]:
        r = df[col]
        equity = (1 + r).cumprod()
        years = len(r) / periods_per_year
        cagr = equity.iloc[-1] ** (1 / years) - 1
        vol = r.std() * np.sqrt(periods_per_year)
        dd = (equity / equity.cummax() - 1).min()
        out[label] = {
            "CAGR": cagr,
            "Volatility": vol,
            "Sharpe (rf=0)": cagr / vol if vol else np.nan,
            "Max Drawdown": dd,
            "Worst Month": r.min(),
            "Best Month": r.max(),
        }
    stats = pd.DataFrame(out)
    stats.loc["% Months Called Away", "Covered Call"] = df["called_away"].mean()
    stats.loc["Avg Premium Yield / Month", "Covered Call"] = (df["premium"] / df["spot_start"]).mean()
    return stats
