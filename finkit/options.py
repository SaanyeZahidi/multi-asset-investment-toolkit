"""Black-Scholes-Merton pricing and Greeks for European options.

All rates and volatilities are annualised decimals; time is in years.
Theta is reported per calendar day and Vega per 1 volatility point (1%).
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Literal

import numpy as np
from scipy.stats import norm

OptionType = Literal["call", "put"]


@dataclass(frozen=True)
class Option:
    spot: float
    strike: float
    expiry: float          # years
    vol: float             # annualised sigma
    rate: float = 0.04     # continuously compounded risk-free rate
    div_yield: float = 0.0
    kind: OptionType = "call"

    def _d1_d2(self) -> tuple[float, float]:
        s, k, t, v, r, q = self.spot, self.strike, self.expiry, self.vol, self.rate, self.div_yield
        d1 = (np.log(s / k) + (r - q + 0.5 * v**2) * t) / (v * np.sqrt(t))
        return d1, d1 - v * np.sqrt(t)

    def price(self) -> float:
        s, k, t, r, q = self.spot, self.strike, self.expiry, self.rate, self.div_yield
        d1, d2 = self._d1_d2()
        if self.kind == "call":
            return s * np.exp(-q * t) * norm.cdf(d1) - k * np.exp(-r * t) * norm.cdf(d2)
        return k * np.exp(-r * t) * norm.cdf(-d2) - s * np.exp(-q * t) * norm.cdf(-d1)

    def delta(self) -> float:
        d1, _ = self._d1_d2()
        disc_q = np.exp(-self.div_yield * self.expiry)
        return disc_q * norm.cdf(d1) if self.kind == "call" else disc_q * (norm.cdf(d1) - 1)

    def gamma(self) -> float:
        d1, _ = self._d1_d2()
        return (np.exp(-self.div_yield * self.expiry) * norm.pdf(d1)
                / (self.spot * self.vol * np.sqrt(self.expiry)))

    def vega(self) -> float:
        d1, _ = self._d1_d2()
        return self.spot * np.exp(-self.div_yield * self.expiry) * norm.pdf(d1) * np.sqrt(self.expiry) / 100

    def theta(self) -> float:
        s, k, t, v, r, q = self.spot, self.strike, self.expiry, self.vol, self.rate, self.div_yield
        d1, d2 = self._d1_d2()
        decay = -s * np.exp(-q * t) * norm.pdf(d1) * v / (2 * np.sqrt(t))
        if self.kind == "call":
            annual = decay - r * k * np.exp(-r * t) * norm.cdf(d2) + q * s * np.exp(-q * t) * norm.cdf(d1)
        else:
            annual = decay + r * k * np.exp(-r * t) * norm.cdf(-d2) - q * s * np.exp(-q * t) * norm.cdf(-d1)
        return annual / 365

    def greeks(self) -> dict[str, float]:
        return {
            "price": self.price(),
            "delta": self.delta(),
            "gamma": self.gamma(),
            "theta": self.theta(),
            "vega": self.vega(),
        }


def implied_vol(market_price: float, spot: float, strike: float, expiry: float,
                rate: float = 0.04, div_yield: float = 0.0, kind: OptionType = "call",
                tol: float = 1e-8, max_iter: int = 100) -> float:
    """Solve for implied volatility with Newton-Raphson, falling back to bisection."""
    lo, hi, vol = 1e-4, 5.0, 0.3
    for _ in range(max_iter):
        opt = Option(spot, strike, expiry, vol, rate, div_yield, kind)
        diff = opt.price() - market_price
        if abs(diff) < tol:
            return vol
        if diff > 0:
            hi = vol
        else:
            lo = vol
        vega = opt.vega() * 100
        vol = vol - diff / vega if vega > 1e-8 else 0.5 * (lo + hi)
        if not lo < vol < hi:
            vol = 0.5 * (lo + hi)
    return vol


def put_call_parity_gap(call: float, put: float, spot: float, strike: float,
                        expiry: float, rate: float, div_yield: float = 0.0) -> float:
    """C - P - (S e^{-qT} - K e^{-rT}); zero when parity holds."""
    return call - put - (spot * np.exp(-div_yield * expiry) - strike * np.exp(-rate * expiry))
