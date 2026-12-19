"""Fixed-rate bond pricing, yield to maturity, duration and convexity."""
from __future__ import annotations

import numpy as np
from scipy.optimize import brentq


def _cashflows(face: float, coupon: float, years: float, freq: int) -> tuple[np.ndarray, np.ndarray]:
    n = int(round(years * freq))
    t = np.arange(1, n + 1) / freq
    cf = np.full(n, face * coupon / freq)
    cf[-1] += face
    return t, cf


def bond_price(ytm: float, face: float = 100, coupon: float = 0.05, years: float = 10, freq: int = 2) -> float:
    t, cf = _cashflows(face, coupon, years, freq)
    return float(np.sum(cf / (1 + ytm / freq) ** (t * freq)))


def yield_to_maturity(price: float, face: float = 100, coupon: float = 0.05, years: float = 10, freq: int = 2) -> float:
    return brentq(lambda y: bond_price(y, face, coupon, years, freq) - price, -0.05, 1.0)


def duration_convexity(ytm: float, face: float = 100, coupon: float = 0.05, years: float = 10,
                       freq: int = 2) -> dict[str, float]:
    t, cf = _cashflows(face, coupon, years, freq)
    disc = cf / (1 + ytm / freq) ** (t * freq)
    price = disc.sum()
    mac = float(np.sum(t * disc) / price)
    mod = mac / (1 + ytm / freq)
    conv = float(np.sum(disc * t * (t + 1 / freq)) / (price * (1 + ytm / freq) ** 2))
    return {"price": float(price), "macaulay": mac, "modified": mod, "convexity": conv,
            "dv01": mod * price / 10_000}


def price_change_estimate(ytm: float, dy: float, **bond) -> dict[str, float]:
    """Duration-only and duration+convexity approximations vs full repricing."""
    m = duration_convexity(ytm, **bond)
    exact = bond_price(ytm + dy, **bond) / m["price"] - 1
    dur = -m["modified"] * dy
    return {"exact": exact, "duration": dur, "duration+convexity": dur + 0.5 * m["convexity"] * dy**2}
