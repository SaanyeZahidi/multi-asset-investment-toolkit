"""Multi-asset investment analysis: the full pipeline in a single file.

Runs every stage of the project in order, from raw data to Excel models, charts and
validation. The same logic is split into the `finkit` package and `scripts/` for the
repository; this file reads top to bottom as one continuous workflow.

Usage
    python pipeline/full_pipeline.py                  rebuild everything from the saved data snapshot
    python pipeline/full_pipeline.py --refresh-data   download fresh market data first (every number moves)
    python pipeline/full_pipeline.py --skip-excel     skip the Excel recalculation step (non-Windows machines)
"""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
import tempfile
from dataclasses import dataclass, field, replace
from datetime import date
from pathlib import Path
from typing import Literal

import matplotlib
matplotlib.use("Agg")                       # render charts to files; no display needed
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
import numpy_financial as npf  # noqa: E402
import openpyxl  # noqa: E402
import pandas as pd  # noqa: E402
import yfinance as yf  # noqa: E402
from matplotlib.colors import LinearSegmentedColormap, TwoSlopeNorm  # noqa: E402
from openpyxl import Workbook, load_workbook  # noqa: E402
from openpyxl.formatting.rule import CellIsRule  # noqa: E402
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402
from scipy.optimize import brentq  # noqa: E402
from scipy.stats import norm  # noqa: E402

# Project folders. Everything the pipeline reads or writes lives under the project root.
ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data"
MODELS = ROOT / "models"
FIG = ROOT / "figures"
REPORTS = ROOT / "reports"


# ==================================================================================================
# PIPELINE OVERVIEW
# ==================================================================================================
# Step 1   Data collection         Costco financial statements, peer multiples, daily prices, 10Y Treasury
# Step 2   Option pricing          Black-Scholes-Merton price, Greeks, implied volatility, put-call parity
# Step 3   Options strategies      covered call, cash-secured put, protective put, collar; covered-call backtest
# Step 4   Real estate             acquisition pro forma: NOI, cap rate, DSCR, cash-on-cash, levered/unlevered IRR
# Step 5   Fixed income            bond price, yield to maturity, duration, convexity, DV01
# Step 6   Equity valuation        10-year DCF engine and reverse DCF (Python mirror of the Excel model)
# Step 7   Excel: Costco model     three-statement model, DCF and trading comps written as live formulas
# Step 8   Excel: property model   acquisition pro forma written as live formulas
# Step 9   Excel recalculation     open both workbooks in Excel, cache values, scan for formula errors
# Step 10  Figures and results     charts for the report and reports/results.json with the headline numbers
# Step 11  Validation              textbook checks plus Excel-vs-Python reconciliation to the cent
#
# Principles applied throughout
#   * Excel is the deliverable for valuation and real estate. Python re-implements the same logic so the two
#     versions check each other: if a formula is wrong in one, Step 11 fails.
#   * Assumptions live in exactly one place (BASE_DRIVERS for Costco, BASE_DEAL for the property) and feed
#     both Excel and Python, so the two can never drift apart.
#   * Market data is snapshotted to data/ so results are reproducible; refreshing is a deliberate choice.
#   * Units: rates and volatilities are annualised decimals, time is in years, company financials are in
#     USD millions, per-share figures in USD.


# ==================================================================================================
# STEP 1: DATA COLLECTION
# ==================================================================================================
# Goal: a reproducible snapshot of every external input, saved to data/.
#   cost_financials.csv   four fiscal years of Costco income statement, balance sheet and cash flow ($m)
#   comps.csv             price, market cap, EV, revenue, EBITDA and EPS for Costco and five peers
#   prices.csv            ten years of dividend-adjusted daily closes for COST and SPY (backtest input)
#   market.json           snapshot date, 10-year Treasury yield, COST spot price, beta and dividend
#
# Thinking
#   * Peers: Walmart and BJ's (the closest membership/warehouse models), Target, Dollar General and
#     Dollar Tree (discount retail). None is a perfect match, which is itself a finding: Costco's
#     membership model earns a premium multiple that peers do not.
#   * The 10-year Treasury is the risk-free rate because it roughly matches the duration of equity
#     cash flows, and it is the convention in practitioner CAPM.
#   * Data is fetched once and saved. Re-running the models never silently changes the numbers;
#     a refresh has to be requested explicitly (--refresh-data).

TICKER = "COST"
PEERS = ["WMT", "TGT", "BJ", "DG", "DLTR"]


def _get(df: pd.DataFrame, *names: str) -> pd.Series:
    for n in names:
        if n in df.index and df.loc[n].notna().any():
            return df.loc[n]
    return pd.Series(0.0, index=df.columns)


def costco_financials() -> pd.DataFrame:
    t = yf.Ticker(TICKER)
    inc, bs, cf = t.income_stmt, t.balance_sheet, t.cashflow
    # Keep only fiscal years present in all three statements so no period is mixed.
    cols = sorted(set(inc.columns) & set(bs.columns) & set(cf.columns))[-4:]
    inc, bs, cf = inc[cols], bs[cols], cf[cols]

    cogs = _get(inc, "Cost Of Revenue", "Reconciled Cost Of Revenue")
    gross = _get(inc, "Gross Profit")
    revenue = _get(inc, "Total Revenue", "Operating Revenue").fillna(cogs + gross)
    # The revenue line is occasionally blank in the feed; rebuild it as COGS + gross profit
    # so margin ratios are never divided by zero.
    revenue = revenue.where(revenue.notna() & (revenue > 0), cogs + gross)

    # Map provider line names onto one standard chart of accounts; _get tries each alias in turn.
    rows = {
        # Income statement
        "Revenue": revenue,
        "COGS": cogs,
        "SG&A": _get(inc, "Selling General And Administration"),
        "Operating Income": _get(inc, "Operating Income"),
        "D&A": _get(cf, "Depreciation And Amortization", "Depreciation Amortization Depletion"),
        "Interest Expense": _get(inc, "Interest Expense", "Interest Expense Non Operating"),
        "Pretax Income": _get(inc, "Pretax Income"),
        "Tax Provision": _get(inc, "Tax Provision"),
        "Net Income": _get(inc, "Net Income Common Stockholders", "Net Income"),
        # Balance sheet
        "Cash & ST Investments": _get(bs, "Cash Cash Equivalents And Short Term Investments", "Cash And Cash Equivalents"),
        "Receivables": _get(bs, "Receivables", "Accounts Receivable"),
        "Inventory": _get(bs, "Inventory"),
        "Total Current Assets": _get(bs, "Current Assets"),
        "Net PP&E": _get(bs, "Net PPE"),
        "Total Assets": _get(bs, "Total Assets"),
        "Accounts Payable": _get(bs, "Accounts Payable"),
        "Total Current Liabilities": _get(bs, "Current Liabilities"),
        "Total Debt": _get(bs, "Total Debt"),
        "Total Liabilities": _get(bs, "Total Liabilities Net Minority Interest"),
        "Total Equity": _get(bs, "Total Equity Gross Minority Interest", "Stockholders Equity"),
        "Shares Outstanding": _get(bs, "Ordinary Shares Number", "Share Issued"),
        # Cash flow
        "Operating Cash Flow": _get(cf, "Operating Cash Flow"),
        "Capex": _get(cf, "Capital Expenditure"),
        "Dividends Paid": _get(cf, "Cash Dividends Paid", "Common Stock Dividend Paid"),
        "Share Repurchases": _get(cf, "Repurchase Of Capital Stock", "Common Stock Payments"),
        "Stock-Based Compensation": _get(cf, "Stock Based Compensation"),
    }
    df = pd.DataFrame(rows).T.fillna(0.0) / 1e6
    df.columns = [f"FY{c.year}" for c in df.columns]
    return df


def comps_table() -> pd.DataFrame:
    rows = []
    for tk in [TICKER, *PEERS]:
        i = yf.Ticker(tk).info
        rows.append({
            "Ticker": tk,
            "Company": i.get("shortName"),
            "Price": i.get("currentPrice") or i.get("regularMarketPrice"),
            "Market Cap ($m)": (i.get("marketCap") or 0) / 1e6,
            "Enterprise Value ($m)": (i.get("enterpriseValue") or 0) / 1e6,
            "Revenue LTM ($m)": (i.get("totalRevenue") or 0) / 1e6,
            "EBITDA LTM ($m)": (i.get("ebitda") or 0) / 1e6,
            "EPS LTM": i.get("trailingEps"),
            "EPS NTM": i.get("forwardEps"),
            "Revenue Growth": i.get("revenueGrowth"),
            "EBITDA Margin": i.get("ebitdaMargins"),
            "Beta": i.get("beta"),
        })
    return pd.DataFrame(rows).set_index("Ticker")


def fetch_market_data() -> None:
    DATA.mkdir(exist_ok=True)
    fin = costco_financials()
    fin.to_csv(DATA / "cost_financials.csv", float_format="%.3f")

    comps = comps_table()
    comps.to_csv(DATA / "comps.csv", float_format="%.4f")

    px = yf.download([TICKER, "SPY"], period="10y", auto_adjust=True, progress=False)["Close"]
    px.to_csv(DATA / "prices.csv", float_format="%.4f")

    # ^TNX is quoted in percent (4.98 = 4.98%), so divide by 100 for a decimal rate.
    tnx = yf.Ticker("^TNX").history(period="5d")["Close"].iloc[-1] / 100
    market = {
        "as_of": date.today().isoformat(),
        "risk_free_10y": round(float(tnx), 4),
        "spot": float(comps.loc[TICKER, "Price"]),
        "beta": float(comps.loc[TICKER, "Beta"]),
        "dividend_rate": yf.Ticker(TICKER).info.get("dividendRate"),
    }
    (DATA / "market.json").write_text(json.dumps(market, indent=2))
    print(fin.round(0).to_string(), "\n")
    print(comps.round(2).to_string(), "\n")
    print(market)


# ==================================================================================================
# STEP 2: OPTION PRICING (BLACK-SCHOLES-MERTON)
# ==================================================================================================
# Goal: price European calls and puts on a dividend-paying stock and measure their risks (the Greeks).
#
# Model inputs: spot S, strike K, time T (years), volatility sigma, risk-free rate r, dividend yield q.
#   Call = S e^(-qT) N(d1) - K e^(-rT) N(d2)
#   Put  = K e^(-rT) N(-d2) - S e^(-qT) N(-d1)
#   d1   = [ln(S/K) + (r - q + sigma^2/2) T] / (sigma sqrt T),   d2 = d1 - sigma sqrt T
#
# The Greeks, in the units a trading desk quotes:
#   Delta  change in option value per $1 move in the stock (also the hedge ratio)
#   Gamma  change in delta per $1 move (how fast the hedge goes stale; highest at the money near expiry)
#   Theta  value lost per calendar day as time passes
#   Vega   value change per 1 volatility point
#
# Thinking
#   * Merton's dividend adjustment matters for Costco: ignoring q overprices calls and underprices puts.
#   * Implied volatility has no closed form, so it is solved numerically. Newton-Raphson converges in a
#     few steps near the money; a bisection fallback keeps it stable for deep out-of-the-money options
#     where vega is close to zero.
#   * Put-call parity is included as a model-free sanity check on any pair of prices.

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
        # d1 and d2 are standardised distances to the strike; N(d2) is the risk-neutral
        # probability that the option finishes in the money.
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
        # Divide by 100 so vega is per 1 volatility point, not per 100%.
        return self.spot * np.exp(-self.div_yield * self.expiry) * norm.pdf(d1) * np.sqrt(self.expiry) / 100

    def theta(self) -> float:
        s, k, t, v, r, q = self.spot, self.strike, self.expiry, self.vol, self.rate, self.div_yield
        d1, d2 = self._d1_d2()
        decay = -s * np.exp(-q * t) * norm.pdf(d1) * v / (2 * np.sqrt(t))
        if self.kind == "call":
            annual = decay - r * k * np.exp(-r * t) * norm.cdf(d2) + q * s * np.exp(-q * t) * norm.cdf(d1)
        else:
            annual = decay + r * k * np.exp(-r * t) * norm.cdf(-d2) - q * s * np.exp(-q * t) * norm.cdf(-d1)
        # Express theta per calendar day: 'dollars lost per day' is how it is read in practice.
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
        # Newton step; fall back to bisection if vega is tiny or the step leaves the bracket.
        vol = vol - diff / vega if vega > 1e-8 else 0.5 * (lo + hi)
        if not lo < vol < hi:
            vol = 0.5 * (lo + hi)
    return vol


def put_call_parity_gap(call: float, put: float, spot: float, strike: float,
                        expiry: float, rate: float, div_yield: float = 0.0) -> float:
    """C - P - (S e^{-qT} - K e^{-rT}); zero when parity holds."""
    return call - put - (spot * np.exp(-div_yield * expiry) - strike * np.exp(-rate * expiry))


# ==================================================================================================
# STEP 3: OPTIONS STRATEGIES, RISK AND A COVERED-CALL BACKTEST
# ==================================================================================================
# Goal: model the four core income and hedging strategies and test one of them historically.
#
# A strategy is a list of legs (stock, call or put; long or short) with the premium paid or received.
#   Covered call      long stock + short OTM call     income; upside capped at the strike
#   Cash-secured put  short OTM put (cash set aside)  income; obliged to buy the stock lower
#   Protective put    long stock + long OTM put       insurance; floor on losses, premium is the cost
#   Collar            long stock + long put + short call   floor and cap; the call finances the put
#
# Thinking
#   * A covered call has the same payoff shape as a short put (put-call parity), which is why both
#     are described as 'selling volatility': the investor gives up upside in exchange for premium.
#   * Position Greeks show the trade-off directly: the covered call cuts delta (less upside), the collar
#     has near-zero net vega (the long put and short call offset each other's volatility exposure).
#   * Backtest design: write a 5% OTM one-month call each month for ten years and compare with simply
#     holding the stock. No historical option-chain data is used, so each call is priced with
#     Black-Scholes at trailing 21-day realised volatility. Implied volatility usually trades above
#     realised, so the premiums are a conservative estimate. This limitation is stated in the report.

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
        # Flat P&L at the top of the price grid means upside is capped (a short call is present).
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
    # Strikes 5% either side of spot: a standard construction for income and protection.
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
        # Price the call at trailing realised volatility (plus an optional premium).
        sigma = rv.iloc[i] + vol_premium
        k = s0 * (1 + otm)
        prem = Option(s0, k, tenor_days / 252, sigma, rate, q, "call").price()
        # Value at expiry: the stock is capped at the strike, plus the premium collected.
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


# ==================================================================================================
# STEP 4: REAL ESTATE: INCOME-PROPERTY PRO FORMA
# ==================================================================================================
# Goal: underwrite a 24-unit apartment acquisition the way a real estate investor would.
#
# The income waterfall
#   Gross potential rent + other income - vacancy  = effective gross income (EGI)
#   EGI - operating expenses                       = net operating income (NOI)
#   NOI - capital reserves - debt service          = cash flow before tax (to the equity investor)
#
# Key metrics
#   Cap rate        Year 1 NOI / price             unlevered yield, the market's pricing yardstick
#   DSCR            NOI / debt service             lenders typically require at least 1.20-1.25x
#   Cash-on-cash    Year 1 cash flow / equity      the investor's cash yield in year one
#   IRR             return including the sale      the headline measure for a hold-and-sell plan
#   Equity multiple total cash back / equity       how many times the money comes back
#
# Thinking
#   * The exit price uses Year 6 NOI (the buyer's first year) divided by the exit cap rate. Buyers price
#     forward income, so valuing the sale on trailing NOI would understate it.
#   * The exit cap is set above the going-in cap (7.0% vs about 6.7%) to stay conservative: it assumes
#     the market will not pay as much for an older building.
#   * Leverage test: when the cap rate is below the mortgage constant (annual payment / loan), debt lowers
#     the cash yield ('negative leverage'), even though it can still lift the IRR through the sale.
#   * max_price_for_target_irr turns the model around: what is the highest price that still clears a 12%
#     target return? That is the number a buyer actually needs before making an offer.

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
    # Set expenses from Year 1 EGI, then grow them at expense inflation so rent and cost
    # growth can diverge (a common source of downside in practice).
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

    # Exit on forward NOI: buyers pay for next year's income.
    sale_price = noi[h + 1] / deal.exit_cap_rate
    net_sale = sale_price * (1 - deal.selling_costs_pct) - loan_balance(deal, h)

    flows = [-deal.equity_invested] + [cfbt[y] for y in range(1, h + 1)]
    flows[-1] += net_sale
    # Unlevered view: the same property bought all-cash. Comparing the two IRRs shows
    # what the debt is adding or subtracting.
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


# ==================================================================================================
# STEP 5: FIXED INCOME: BOND PRICING AND INTEREST-RATE RISK
# ==================================================================================================
# Goal: price a fixed-rate bond and measure how much its price moves when yields change.
#
#   Price             present value of coupons and principal at the yield to maturity
#   YTM               the single discount rate that makes that present value equal the market price
#   Macaulay duration weighted-average time (in years) until the cash flows are received
#   Modified duration approximate % price change for a 1.00 (100%) change in yield
#   Convexity         the curvature duration misses: prices rise more than they fall for equal yield moves
#   DV01              dollar price change for a one-basis-point move in yield
#
# Thinking
#   * Duration alone draws a straight line through a curved price/yield relationship. For a +/-200bp shock
#     the duration estimate is visibly off; adding convexity closes most of the gap (Figure 6).
#   * The analysis uses semi-annual compounding to match US Treasury convention.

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
    # YTM has no closed form for a coupon bond, so solve numerically within a wide bracket.
    return brentq(lambda y: bond_price(y, face, coupon, years, freq) - price, -0.05, 1.0)


def duration_convexity(ytm: float, face: float = 100, coupon: float = 0.05, years: float = 10,
                       freq: int = 2) -> dict[str, float]:
    t, cf = _cashflows(face, coupon, years, freq)
    disc = cf / (1 + ytm / freq) ** (t * freq)
    price = disc.sum()
    mac = float(np.sum(t * disc) / price)
    # Modified duration rescales Macaulay duration by one period's yield.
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


# ==================================================================================================
# STEP 6: EQUITY VALUATION: DCF ENGINE AND REVERSE DCF
# ==================================================================================================
# Goal: value Costco from its future cash flows, and ask what the current share price assumes.
#
# Method
#   1. Project revenue for 10 years from a growth path that fades from 8% to 4%.
#   2. Apply margin, reinvestment and working-capital assumptions to reach unlevered free cash flow:
#        UFCF = EBIT x (1 - tax) + D&A - capex - increase in working capital
#   3. Discount at WACC, the blended required return of shareholders and lenders:
#        cost of equity (CAPM) = risk-free + beta x equity risk premium
#   4. Add a terminal value for everything after year 10, then bridge enterprise value to equity value
#      (minus debt, plus cash) and divide by shares outstanding.
#
# Thinking
#   * Ten years, not five: Costco still grows well above GDP, so a five-year forecast would force the
#     terminal value to absorb the high-growth phase and overstate how much value sits in the 'forever'.
#   * Terminal value uses the value-driver formula NOPAT x (1 - g/RONIC) / (WACC - g). The business must
#     reinvest g/RONIC of its profit to keep growing at g. A plain growing-perpetuity on year-10 cash flow
#     would lock in growth-phase capex forever and undervalue a mature Costco.
#   * Mid-year discounting: cash arrives throughout the year, not on the last day.
#   * Stock-based compensation is treated as a real cost (not added back), because it dilutes owners.
#   * Reverse DCF: hold everything else and solve for the one lever (growth, margin or discount rate)
#     that makes the model value equal the market price. That turns 'the stock looks expensive' into a
#     testable claim: the price needs about 19% annual growth for ten years.
#   * BASE_DRIVERS is the single source of assumptions: Step 7 writes these same numbers into Excel.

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
    # Cost of debt = risk-free + ~75bp for an AA-rated issuer. Rounded to 4dp so it
    # is identical to the value typed into the Excel model.
    kd = round(inp.risk_free + inp.kd_spread, 4)
    we = market_cap / (market_cap + debt)
    return we * ke + (1 - we) * kd * (1 - inp.drivers["tax"][0])


def project_ufcf(fin: pd.DataFrame, drivers: dict[str, list[float]]) -> pd.DataFrame:
    last = fin.columns[-1]
    rev0 = fin.loc["Revenue", last]
    ar0, inv0, ap0 = fin.loc["Receivables", last], fin.loc["Inventory", last], fin.loc["Accounts Payable", last]
    # Balance-sheet items not modelled individually (deferred membership fees, accruals, leases)
    # are backed out and grown with revenue. Costco runs negative working capital, so holding
    # these flat would understate the cash the business generates as it grows.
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
    # Mid-year convention: discount each year's cash flow from the middle of the year.
    periods = np.arange(n) + 0.5
    pv_fcf = float(np.sum(proj.loc["UFCF"].values / (1 + w) ** periods))
    # Value-driver terminal value (perpetuity method) and an exit-multiple cross-check.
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

    # Each solve changes one lever and finds where model value = market price.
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


# ==================================================================================================
# STEP 7: EXCEL: INTEGRATED THREE-STATEMENT MODEL, DCF AND COMPS FOR COSTCO
# ==================================================================================================
# Goal: write models/COST_Valuation_Model.xlsx as a live, formula-driven workbook that any analyst can
# open, audit and flex. Only historical data and assumptions are typed in; every other cell is a formula.
#
# Sheet flow   Cover -> Historicals -> Assumptions -> Model (IS / BS / CF) -> DCF -> Comps
#
# Thinking
#   * Banking colour convention: blue = hard-coded input, black = formula, green = link to another sheet.
#   * Linking the three statements:
#       - net income flows from the income statement into the cash flow statement and retained equity;
#       - working-capital balances come from days assumptions (receivable, inventory and payable days);
#       - PP&E rolls forward: opening + capex - depreciation;
#       - equity rolls forward: opening + net income + SBC - dividends - buybacks;
#       - cash is the balancing item: opening cash + net change in cash from the cash flow statement.
#     If every link is right, total assets equal liabilities plus equity in every year with no plug.
#     A balance-check row (and a red conditional format) proves it, and the cover sheet reports it.
#   * Row positions are tracked by name (the Sheet helper) rather than hard-coded, so lines can be added
#     without breaking references. Some formulas point to rows further down (e.g. interest needs debt
#     from the balance sheet), so the statements are written twice: pass 1 finds every row number,
#     pass 2 writes the final formulas.
#   * Sensitivity tables re-discount the cash-flow strip in each cell with SUMPRODUCT, so they stay live
#     without Excel data tables (which slow recalculation and cannot be written programmatically).
#   * Comps value Costco on peer EV/EBITDA and forward P/E at the 25th, median and 75th percentile.

# Default DCF inputs (ERP, spread, terminal growth, exit multiple, RONIC) come from the
# same dataclass the Python engine uses, so Excel and Python start from identical inputs.
DEFAULTS = DCFInputs(risk_free=0.0, beta=0.0)

VAL_OUT = MODELS / "COST_Valuation_Model.xlsx"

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


def build_valuation_workbook() -> None:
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
        # Income statement: revenue -> gross profit -> EBIT -> pre-tax income -> net income.
        # Interest expense uses opening debt and interest income uses opening cash, which
        # avoids a circular reference.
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
        # Cash is the balancing item: it links to ending cash on the cash flow statement.
        M.line("cash", "Cash & short-term investments", hist=link("Cash & ST Investments"), hist_font=F_LINK,
               proj=lambda c, p: f"={m('cash_end', c)}")
        M.line("ar", "Receivables", hist=link("Receivables"), hist_font=F_LINK,
               proj=lambda c, p: f"={c}{M['rev']}*{a('dso', c)}/365")
        M.line("inv", "Merchandise inventories", hist=link("Inventory"), hist_font=F_LINK,
               proj=lambda c, p: f"=-{c}{M['cogs']}*{a('dio', c)}/365")
        M.line("oca", "Other current assets",
               hist=lambda c, p: f"={h('Total Current Assets', c)}-{h('Cash & ST Investments', c)}-{h('Receivables', c)}-{h('Inventory', c)}",
               proj=lambda c, p: f"={p}{M['oca']}*(1+{a('growth', c)})")
        # PP&E roll-forward: opening + capex - D&A (capex is negative on the cash flow statement).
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
        # Equity roll-forward: opening + net income + SBC + dividends + buybacks
        # (dividends and buybacks are negative cash-flow lines).
        M.line("eq", "Total equity", hist=link("Total Equity"), hist_font=F_LINK,
               proj=lambda c, p: f"={p}{M['eq']}+{c}{M['ni']}+{c}{M['sbc']}+{m('div', c)}+{m('bb', c)}")
        M.line("tle", "Total liabilities & equity", hist=lambda c, p: f"={c}{M['tl']}+{c}{M['eq']}",
               proj=lambda c, p: f"={c}{M['tl']}+{c}{M['eq']}", bold=True, total=True)
        # Assets minus liabilities and equity: must be zero in every year.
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
    # QUARTILE is used rather than QUARTILE.INC: the newer function name is not
    # recognised when written to the file directly and shows as #NAME? in Excel.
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

    # Each cell recomputes value from scratch for its own WACC and growth pair.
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

    VAL_OUT.parent.mkdir(exist_ok=True)
    wb.save(VAL_OUT)
    print(f"Saved {VAL_OUT}")


# ==================================================================================================
# STEP 8: EXCEL: MULTIFAMILY ACQUISITION PRO FORMA
# ==================================================================================================
# Goal: write models/Multifamily_Pro_Forma.xlsx, a one-page live model of the Step 4 deal.
#
# Layout   assumptions -> operating statement (years 1-6) -> debt schedule -> exit -> cash flows -> returns
#
# Thinking
#   * The inputs are read from BASE_DEAL, so the workbook and the Python engine underwrite the same deal.
#   * Excel's own PMT, FV and IRR functions are used, which is what a reviewer would expect to see.
#   * Year 6 is projected only to give the buyer's forward NOI at exit.
#   * Break-even occupancy shows how much vacancy the deal can absorb before cash flow turns negative.
#   * Cell D68 labels the deal as positive or negative leverage automatically, so the conclusion updates
#     when any input changes.

RE_OUT = MODELS / "Multifamily_Pro_Forma.xlsx"
F_SEC = Font(size=11, bold=True, color=NAVY)
F_IN = Font(color="0000FF")
F_B = Font(bold=True)
FILL_IN = PatternFill("solid", fgColor="FFF2CC")
USD = '$#,##0;($#,##0);"–"'
PCT = '0.00%'
X = '0.00"x"'

# Colour, font and number formats shared with Step 7 (NAVY, F_TITLE, FILL_HEAD...) are reused.
YCOLS = ["C", "D", "E", "F", "G", "H"]  # operating years 1..6 (year 6 = forward NOI for exit)
CFCOLS = ["C", "D", "E", "F", "G", "H"]  # cash flow years 0..5


def build_real_estate_workbook() -> None:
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
        # Monthly mortgage payment x 12, from Excel's PMT function.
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
        # Remaining loan balance after y years, from Excel's FV function.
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
    # Self-updating conclusion: cap rate vs mortgage constant.
    ws["D68"] = ('=IF(C59>C68,"Positive leverage: cap rate exceeds mortgage constant, debt lifts cash yield",'
                 '"Negative leverage: cap rate below mortgage constant, debt dilutes cash yield")')
    ws["D68"].font = F_NOTE

    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 46
    for col in "CDEFGH":
        ws.column_dimensions[col].width = 14
    RE_OUT.parent.mkdir(exist_ok=True)
    wb.save(RE_OUT)
    print(f"Saved {RE_OUT}")


# ==================================================================================================
# STEP 9: EXCEL RECALCULATION AND ERROR SCAN
# ==================================================================================================
# Goal: make the workbooks open with values already calculated, and prove they contain no formula errors.
#
# Thinking
#   * The workbooks are written as formulas only, with no stored results. Opening them in Excel and
#     running a full recalculation stores every value in the file, so they preview correctly
#     (including on GitHub) and Step 11 can read the results.
#   * The same pass scans every formula cell for errors (#REF!, #DIV/0!, #NAME?...). The target is zero.
#   * This step needs Windows with Microsoft Excel installed; elsewhere it is skipped and Step 11 skips
#     the two reconciliation checks that depend on it.

RECALC_SCRIPT = r'''
# Recalculate workbooks in Microsoft Excel so cached values are stored in the file
# (openpyxl writes formulas only). Usage: powershell -File scripts/recalc_excel.ps1 models/*.xlsx
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Paths)

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    foreach ($p in $Paths) {
        foreach ($file in (Resolve-Path $p)) {
            $wb = $excel.Workbooks.Open($file.Path)
            $excel.CalculateFull()
            $errors = 0
            foreach ($ws in $wb.Worksheets) {
                $used = $ws.UsedRange
                foreach ($cell in $used.Cells) {
                    if ($cell.HasFormula -and ($cell.Text -match '^#')) {
                        Write-Output ("  ERROR {0}!{1}: {2}  {3}" -f $ws.Name, $cell.Address(0, 0), $cell.Text, $cell.Formula)
                        $errors++
                    }
                }
            }
            $wb.Worksheets.Item(1).Activate()
            $wb.Save()
            $wb.Close($false)
            Write-Output ("Recalculated {0} ({1} formula errors)" -f $file.Path, $errors)
        }
    }
}
finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
'''


def recalc_in_excel(paths: list[Path]) -> None:
    """Recalculate and save each workbook in Microsoft Excel, reporting any formula errors."""
    if sys.platform != "win32" or shutil.which("powershell") is None:
        print("Excel recalculation skipped: requires Windows and Microsoft Excel.")
        return
    with tempfile.TemporaryDirectory() as tmp:
        script = Path(tmp) / "recalc_excel.ps1"
        script.write_text(RECALC_SCRIPT, encoding="utf-8")
        # Drive Excel through PowerShell (COM automation); -ExecutionPolicy Bypass lets the temporary script run.
        result = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script),
                                 *[str(p) for p in paths]], capture_output=True, text=True)
    print(result.stdout.strip())
    if result.returncode != 0:
        print("Excel recalculation failed:", result.stderr.strip())


# ==================================================================================================
# STEP 10: FIGURES AND HEADLINE RESULTS
# ==================================================================================================
# Goal: turn the analysis into six charts for the report and README, and record every headline number in
# reports/results.json so the written report can be checked against the code that produced it.
#
#   01  Option value and Greeks against the share price, for three expiries
#   02  Payoff diagrams for the four strategies, with breakevens
#   03  Covered call vs buy-and-hold: growth of $1 and drawdowns
#   04  Valuation 'football field': every method's value range against the current price
#   05  Real estate: IRR sensitivity heat map and where NOI goes each year
#   06  Bond price vs yield: actual curve, duration estimate, duration plus convexity
#
# Thinking
#   * Chart choices: one message per chart, a single y-axis, consistent colours for the same series,
#     direct labels where they help, and a colour-blind-safe palette.
#   * The football field is the key exhibit: it shows in one picture that every fundamental method
#     lands well below where the stock trades.
#   * The IRR heat map uses a diverging scale centred on the 12% target: blue clears the hurdle, red misses.
#   * Volatility for the option charts is Costco's own one-year realised volatility, not a guess.

# Colour-blind-safe categorical colours, dark text inks and a light, recessive grid.
BLUE, ORANGE, AQUA = "#257de0", "#f47230", "#00b894"
INK, INK2, GRID, NEUTRAL = "#191919", "#666666", "#e6e6e6", "#a6a6a6"
plt.rcParams.update({
    "figure.dpi": 110, "savefig.dpi": 200, "savefig.bbox": "tight", "font.size": 10,
    "font.family": "DejaVu Sans", "text.color": INK, "axes.labelcolor": INK2, "axes.edgecolor": NEUTRAL,
    "xtick.color": INK2, "ytick.color": INK2, "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.8,
    "axes.spines.top": False, "axes.spines.right": False, "lines.linewidth": 2, "legend.frameon": False,
    "axes.titleweight": "bold", "axes.axisbelow": True, "axes.titlesize": 11, "axes.titlelocation": "left",
})


def money(x, _=None):
    return f"-${-x:,.0f}" if x < 0 else f"${x:,.0f}"


def save(fig, name):
    fig.savefig(FIG / name, facecolor="white")
    plt.close(fig)
    print("wrote", name)


def make_figures_and_results() -> None:
    """Draw figures/01-06 and write reports/results.json."""
    FIG.mkdir(exist_ok=True)

    # ------------------------------------------------------------------ data
    fin = pd.read_csv(DATA / "cost_financials.csv", index_col=0)
    comps = pd.read_csv(DATA / "comps.csv", index_col=0)
    mkt = json.loads((DATA / "market.json").read_text())
    prices = pd.read_csv(DATA / "prices.csv", index_col=0, parse_dates=True)
    cost_px = prices["COST"].dropna()
    spot = float(comps.loc["COST", "Price"])
    rf = mkt["risk_free_10y"]
    q = (mkt.get("dividend_rate") or 0) / spot
    # One-year realised volatility of COST, annualised with sqrt(252) trading days.
    rv_1y = float(np.log(cost_px).diff().tail(252).std() * np.sqrt(252))
    results: dict = {"as_of": mkt["as_of"], "spot": spot, "risk_free": rf, "div_yield": q, "realised_vol_1y": rv_1y}

    # ------------------------------------------------------------------ 1. option price & Greeks
    expiries = [(30 / 365, "30 days", BLUE), (90 / 365, "90 days", ORANGE), (1.0, "1 year", AQUA)]
    S = np.linspace(spot * 0.7, spot * 1.3, 400)
    K = round(spot, -1)
    fig, axes = plt.subplots(2, 3, figsize=(13, 7.2))
    panels = [("price", "Call value ($)"), ("delta", "Delta"), ("gamma", "Gamma"),
              ("theta", "Theta ($ per day)"), ("vega", "Vega ($ per 1 vol pt)")]
    for ax, (greek, title) in zip(axes.flat, panels):
        for t, label, color in expiries:
            vals = [getattr(Option(s, K, t, rv_1y, rf, q, "call"), greek)() for s in S]
            ax.plot(S, vals, color=color, label=label)
        ax.axvline(K, color=NEUTRAL, lw=1, ls="--")
        ax.set_title(title)
        ax.xaxis.set_major_formatter(money)
    axes[0, 0].legend(title="Time to expiry", loc="upper left")
    ax = axes[1, 2]
    vols = np.linspace(0.08, 0.60, 200)
    for t, label, color in expiries:
        ax.plot(vols * 100, [Option(spot, K, t, v, rf, q, "call").price() for v in vols], color=color, label=label)
    ax.set_title("ATM call value vs volatility")
    ax.set_xlabel("Implied volatility (%)")
    ax.yaxis.set_major_formatter(money)
    for a in axes[1, :2]:
        a.set_xlabel("COST share price")
    fig.suptitle(f"Black-Scholes call on COST: strike ${K:,.0f}, σ = {rv_1y:.1%} (1-year realised), r = {rf:.2%}",
                 x=0.01, ha="left", fontsize=13, fontweight="bold")
    fig.tight_layout()
    save(fig, "01_option_greeks.png")

    atm = Option(spot, K, 30 / 365, rv_1y, rf, q, "call")
    results["atm_30d_call"] = {k: round(v, 4) for k, v in atm.greeks().items()}
    results["atm_30d_put"] = {k: round(v, 4) for k, v in Option(spot, K, 30 / 365, rv_1y, rf, q, "put").greeks().items()}

    # ------------------------------------------------------------------ 2. strategy payoffs
    t30 = 30 / 365
    strats = build_standard_strategies(spot, t30, rv_1y, rf, q, otm=0.05)
    grid = np.linspace(spot * 0.75, spot * 1.25, 600)
    stock_only = grid - spot
    fig, axes = plt.subplots(2, 2, figsize=(12, 8), sharex=True, sharey=True)
    strat_rows = {}
    for ax, (name, st) in zip(axes.flat, strats.items()):
        pnl = st.pnl(grid)
        ref = stock_only if name != "Cash-Secured Put" else np.zeros_like(grid)
        ax.plot(grid, ref, color=NEUTRAL, lw=1.5, ls="--", label="Stock only" if name != "Cash-Secured Put" else "Cash only")
        ax.plot(grid, pnl, color=BLUE, label=name)
        ax.fill_between(grid, 0, pnl, where=pnl >= 0, color=BLUE, alpha=0.08, lw=0)
        ax.fill_between(grid, 0, pnl, where=pnl < 0, color=ORANGE, alpha=0.10, lw=0)
        ax.axhline(0, color=INK2, lw=0.8)
        summ = st.summary(spot)
        for be in summ["breakevens"]:
            if grid[0] < be < grid[-1]:
                ax.plot(be, 0, "o", ms=8, color="white", mec=INK, mew=1.5, zorder=5)
                ax.annotate(f"BE ${be:,.0f}", (be, 0), xytext=(6, 10), textcoords="offset points", color=INK, fontsize=9)
        legs = ", ".join(f"{'long' if l.qty > 0 else 'short'} {l.kind}" + (f" K=${l.strike:,.0f}" if l.kind != "stock" else "")
                         for l in st.legs)
        ax.set_title(f"{name}\n", loc="left")
        ax.text(0, 1.02, legs.replace("$", r"\$"), transform=ax.transAxes, fontsize=8.5, color=INK2)
        ax.legend(loc="upper left", fontsize=9)
        g = strategy_greeks(st, spot, t30, rv_1y, rf, q)
        strat_rows[name] = {
            "legs": legs, "net_premium": summ["net_premium"],
            "max_profit": None if summ["max_profit"] == float("inf") else round(summ["max_profit"], 2),
            "max_loss": round(summ["max_loss"], 2), "breakevens": summ["breakevens"],
            "delta": round(g["delta"], 3), "gamma": round(g["gamma"], 5), "theta": round(g["theta"], 3),
            "vega": round(g["vega"], 3),
        }
    for a in axes[1]:
        a.set_xlabel("COST price at expiry")
        a.xaxis.set_major_formatter(money)
    for a in axes[:, 0]:
        a.set_ylabel("P&L per share")
        a.yaxis.set_major_formatter(money)
    fig.suptitle(f"Options strategies on COST at expiry (30-day, ±5% OTM strikes, spot ${spot:,.2f})",
                 x=0.01, ha="left", fontsize=13, fontweight="bold")
    fig.tight_layout()
    save(fig, "02_strategy_payoffs.png")
    results["strategies"] = strat_rows

    # ------------------------------------------------------------------ 3. covered call backtest
    # q = 0 here because the price series is dividend-adjusted (dividends are already in it).
    bt = covered_call_backtest(cost_px, otm=0.05, tenor_days=21, vol_window=21, rate=rf, q=0.0)
    stats = backtest_stats(bt)
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(12, 7.5), height_ratios=[2.2, 1], sharex=True)
    ax1.plot(bt.index, bt["equity_hold"], color=BLUE, label="Buy & hold")
    ax1.plot(bt.index, bt["equity_cc"], color=ORANGE, label="Covered call (5% OTM, monthly)")
    for col, color in [("equity_hold", BLUE), ("equity_cc", ORANGE)]:
        ax1.annotate(f"{bt[col].iloc[-1]:.2f}x", (bt.index[-1], bt[col].iloc[-1]), xytext=(6, 0),
                     textcoords="offset points", color=INK, va="center", fontweight="bold")
    ax1.set_ylabel("Growth of $1")
    ax1.legend(loc="upper left")
    ax1.set_title("Growth of $1: COST buy-and-hold vs systematic covered call")
    dd_h = bt["equity_hold"] / bt["equity_hold"].cummax() - 1
    dd_c = bt["equity_cc"] / bt["equity_cc"].cummax() - 1
    ax2.plot(bt.index, dd_h * 100, color=BLUE, lw=1.5)
    ax2.plot(bt.index, dd_c * 100, color=ORANGE, lw=1.5)
    ax2.set_ylabel("Drawdown (%)")
    ax2.set_title("Drawdown")
    fig.text(0.01, -0.02, "Premiums are modelled with Black-Scholes at trailing 21-day realised volatility (no historical "
             "option quotes); dividend-adjusted prices; no transaction costs or taxes.", fontsize=8.5, color=INK2)
    fig.tight_layout()
    save(fig, "03_covered_call_backtest.png")
    results["backtest"] = {
        "start": str(bt.index[0].date()), "end": str(bt.index[-1].date()), "months": len(bt),
        "stats": {c: {k: (None if pd.isna(v) else round(float(v), 4)) for k, v in stats[c].items()} for c in stats.columns},
    }

    # ------------------------------------------------------------------ 4. valuation football field
    # Football field: DCF ranges flex WACC +/-1% against terminal growth or exit multiple;
    # comps ranges are the peer 25th-75th percentile applied to Costco's own metrics.
    inp = DCFInputs(rf, mkt["beta"])
    dcf = run_dcf(fin, inp, spot)
    rev = reverse_dcf(fin, inp, spot)
    w0 = dcf.wacc
    sens_p = [run_dcf(fin, replace(inp, terminal_growth=g), spot, wacc_override=w).price_perpetuity
              for w in (w0 - 0.01, w0 + 0.01) for g in (0.02, 0.04)]
    sens_x = [run_dcf(fin, replace(inp, exit_multiple=m), spot, wacc_override=w).price_exit
              for w in (w0 - 0.01, w0 + 0.01) for m in (14.0, 26.0)]
    peers = comps.drop(index="COST")
    c = comps.loc["COST"]
    net_debt = c["Enterprise Value ($m)"] - c["Market Cap ($m)"]
    shares_mkt = c["Market Cap ($m)"] / c["Price"]
    ev_ebitda = peers["Enterprise Value ($m)"] / peers["EBITDA LTM ($m)"]
    pe_ntm = peers["Price"] / peers["EPS NTM"]
    ev_q = ev_ebitda.quantile([0.25, 0.5, 0.75]).values
    pe_q = pe_ntm.quantile([0.25, 0.5, 0.75]).values
    px_ev = (ev_q * c["EBITDA LTM ($m)"] - net_debt) / shares_mkt
    px_pe = pe_q * c["EPS NTM"]
    wk52 = cost_px.tail(252)
    bars = [
        ("52-week trading range", wk52.min(), wk52.max(), None),
        ("Peer EV/EBITDA (25th–75th pct)", px_ev[0], px_ev[2], px_ev[1]),
        ("Peer P/E NTM (25th–75th pct)", px_pe[0], px_pe[2], px_pe[1]),
        ("DCF: exit multiple 14–26x, WACC ±1%", min(sens_x), max(sens_x), dcf.price_exit),
        ("DCF: perpetuity g 2–4%, WACC ±1%", min(sens_p), max(sens_p), dcf.price_perpetuity),
    ]
    fig, ax = plt.subplots(figsize=(12, 5.2))
    for i, (label, lo, hi, mid) in enumerate(bars[::-1]):
        color = NEUTRAL if label.startswith("52") else BLUE if label.startswith("DCF") else AQUA
        ax.barh(i, hi - lo, left=lo, height=0.5, color=color, edgecolor="white", linewidth=2)
        ax.text(lo - 8, i, f"${lo:,.0f}", ha="right", va="center", color=INK, fontsize=9.5)
        ax.text(hi + 8, i, f"${hi:,.0f}", ha="left", va="center", color=INK, fontsize=9.5)
        if mid is not None:
            ax.plot([mid, mid], [i - 0.25, i + 0.25], color=INK, lw=2)
    ax.axvline(spot, color=ORANGE, lw=2, ls="--")
    ax.text(spot - 10, -0.55, f"Current ${spot:,.0f}", color=INK, fontweight="bold", va="center", ha="right")
    ax.set_yticks(range(len(bars)), [b[0] for b in bars[::-1]])
    ax.xaxis.set_major_formatter(money)
    ax.grid(axis="y", visible=False)
    ax.set_xlim(0, max(spot, wk52.max()) * 1.18)
    ax.set_ylim(-0.85, len(bars) - 0.5)
    ax.set_title("COST valuation football field: implied value per share (tick = base case / peer median)")
    fig.tight_layout()
    save(fig, "04_valuation_football_field.png")
    results["valuation"] = {
        "wacc": w0, "dcf_perpetuity": dcf.price_perpetuity, "dcf_exit": dcf.price_exit,
        "tv_share_perpetuity": dcf.tv_share_perpetuity,
        "dcf_perpetuity_range": [min(sens_p), max(sens_p)], "dcf_exit_range": [min(sens_x), max(sens_x)],
        "comps_ev_ebitda": dict(zip(["p25", "median", "p75"], px_ev.tolist())),
        "comps_pe_ntm": dict(zip(["p25", "median", "p75"], px_pe.tolist())),
        "peer_median_ev_ebitda": float(ev_ebitda.median()), "peer_median_pe_ntm": float(pe_ntm.median()),
        "cost_ev_ebitda": float(c["Enterprise Value ($m)"] / c["EBITDA LTM ($m)"]),
        "cost_pe_ntm": float(c["Price"] / c["EPS NTM"]),
        "week52": [float(wk52.min()), float(wk52.max())],
        "reverse_dcf": rev,
        "projection_fy2036": {k: float(v) for k, v in dcf.projection.iloc[:, -1].items()},
        "projection_fy2027": {k: float(v) for k, v in dcf.projection.iloc[:, 0].items()},
    }

    # ------------------------------------------------------------------ 5. real estate
    m = deal_metrics(BASE_DEAL)
    caps = [0.060, 0.065, 0.070, 0.075, 0.080]
    growths = [0.01, 0.02, 0.03, 0.04, 0.05]
    sens = irr_sensitivity(BASE_DEAL, caps, growths)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13, 5.2), width_ratios=[1.1, 1])
    target = 0.12
    # Diverging scale centred on the 12% target IRR.
    cmap = LinearSegmentedColormap.from_list("div", ["#ec4647", "#efefef", "#257de0"])
    ax1.imshow(sens.values * 100, cmap=cmap, norm=TwoSlopeNorm(target * 100, sens.values.min() * 100,
                                                                   sens.values.max() * 100), aspect="auto")
    for i in range(len(caps)):
        for j in range(len(growths)):
            v = sens.values[i, j]
            ax1.text(j, i, f"{v:.1%}", ha="center", va="center", color=INK, fontsize=10,
                     fontweight="bold" if (caps[i], growths[j]) == (BASE_DEAL.exit_cap_rate, BASE_DEAL.rent_growth) else None)
    ax1.set_xticks(range(len(growths)), [f"{g:.0%}" for g in growths])
    ax1.set_yticks(range(len(caps)), [f"{c_:.1%}" for c_ in caps])
    ax1.set_xlabel("Annual rent growth")
    ax1.set_ylabel("Exit cap rate")
    ax1.grid(False)
    ax1.set_title("Levered IRR sensitivity (blue ≥ 12% target, red below)")
    pf = pro_forma(BASE_DEAL)
    yrs = list(range(1, BASE_DEAL.hold_years + 1))
    noi = pf.loc["Net Operating Income", yrs].values
    ds = -pf.loc["Debt Service", yrs].values
    res_ = -pf.loc["Capital Reserves", yrs].values
    cf = pf.loc["Cash Flow Before Tax", yrs].values
    x = np.arange(len(yrs))
    ax2.bar(x, ds, width=0.6, color=NEUTRAL, label="Debt service", edgecolor="white", linewidth=2)
    ax2.bar(x, res_, bottom=ds, width=0.6, color=ORANGE, label="Capital reserves", edgecolor="white", linewidth=2)
    ax2.bar(x, cf, bottom=ds + res_, width=0.6, color=BLUE, label="Cash flow to equity", edgecolor="white", linewidth=2)
    for xi, n, c_ in zip(x, noi, cf):
        ax2.text(xi, n + 3000, f"NOI ${n/1000:,.0f}k", ha="center", fontsize=9, color=INK)
        ax2.text(xi, n - c_ / 2, f"${c_/1000:,.0f}k", ha="center", va="center", fontsize=9, color="white", fontweight="bold")
    ax2.set_xticks(x, [f"Yr {y}" for y in yrs])
    ax2.yaxis.set_major_formatter(lambda v, _: f"${v/1000:,.0f}k")
    ax2.set_ylim(0, noi.max() * 1.15)
    ax2.legend(loc="upper left", ncols=3, fontsize=9, bbox_to_anchor=(0, -0.08))
    ax2.grid(axis="x", visible=False)
    ax2.set_title("Where NOI goes each year")
    fig.suptitle(f"24-unit multifamily: ${BASE_DEAL.purchase_price/1e6:.1f}m price, {m['Going-in Cap Rate']:.2%} going-in cap, "
                 f"{BASE_DEAL.ltv:.0%} LTV @ {BASE_DEAL.interest_rate:.2%}", x=0.01, ha="left", fontsize=13, fontweight="bold")
    fig.tight_layout()
    save(fig, "05_real_estate.png")
    # Same deal at different loan-to-values, to show how leverage changes each return measure.
    lev_scen = {f"{ltv:.0%} LTV": deal_metrics(replace(BASE_DEAL, ltv=ltv)) for ltv in (0.0001, 0.50, 0.65, 0.75)}
    results["real_estate"] = {
        "metrics": {k: float(v) for k, v in m.items()},
        "mortgage_constant": BASE_DEAL.annual_debt_service / BASE_DEAL.loan_amount,
        "max_price_12pct_irr": max_price_for_target_irr(BASE_DEAL, 0.12),
        "leverage_scenarios": {k: {kk: float(v[kk]) for kk in ("Year 1 Cash-on-Cash", "Levered IRR", "Equity Multiple",
                                                                "DSCR (Yr 1)")} for k, v in lev_scen.items()},
    }

    # ------------------------------------------------------------------ 6. fixed income
    # A 10-year 4.5% coupon bond priced at the current 10-year Treasury yield.
    bond = dict(coupon=0.045, years=10, freq=2)
    y0 = rf
    dc = duration_convexity(y0, **bond)
    ys = np.linspace(y0 - 0.03, y0 + 0.03, 300)
    fig, ax = plt.subplots(figsize=(9, 5))
    p0 = dc["price"]
    ax.plot(ys * 100, [bond_price(y, **bond) for y in ys], color=BLUE, label="Actual price")
    ax.plot(ys * 100, p0 * (1 - dc["modified"] * (ys - y0)), color=ORANGE, ls="--", label="Duration estimate")
    ax.plot(ys * 100, p0 * (1 - dc["modified"] * (ys - y0) + 0.5 * dc["convexity"] * (ys - y0) ** 2), color=AQUA,
            ls=":", label="Duration + convexity")
    ax.plot(y0 * 100, p0, "o", ms=8, color="white", mec=INK, mew=1.5)
    ax.set_xlabel("Yield to maturity (%)")
    ax.set_ylabel("Price per $100 face")
    ax.legend()
    ax.set_title(f"10-year 4.5% bond: modified duration {dc['modified']:.2f}, convexity {dc['convexity']:.1f}")
    fig.tight_layout()
    save(fig, "06_bond_duration_convexity.png")
    results["fixed_income"] = {"ytm": y0, **{k: float(v) for k, v in dc.items()},
                               "shock_+200bp": price_change_estimate(y0, 0.02, **bond),
                               "shock_-200bp": price_change_estimate(y0, -0.02, **bond)}

    REPORTS.mkdir(exist_ok=True)
    (REPORTS / "results.json").write_text(json.dumps(results, indent=2, default=float))
    print("wrote reports/results.json")


# ==================================================================================================
# STEP 11: VALIDATION
# ==================================================================================================
# Goal: prove the numbers are right before anyone relies on them.
#
#   * Black-Scholes reproduces the textbook example (Hull: S=42, K=40, r=10%, sigma=20%, T=0.5 gives a
#     call of 4.76 and a put of 0.81).
#   * Put-call parity holds, with and without dividends.
#   * Each analytical Greek matches a finite-difference 'bump and reprice' estimate.
#   * Implied volatility recovers the volatility used to create a price.
#   * Strategy shapes are right: covered-call upside is capped, a collar bounds both gain and loss.
#   * The mortgage amortises to zero at maturity; bond identities hold (par bond at coupon yield,
#     zero-coupon duration equals maturity).
#   * Reconciliation: the Python DCF and pro forma reproduce the recalculated Excel workbooks to the cent.
#     Two independent implementations agreeing is strong evidence that neither contains a formula error.

def _close(a: float, b: float, abs_tol: float = 0.0, rel_tol: float = 0.0) -> bool:
    return abs(a - b) <= max(abs_tol, rel_tol * abs(b))


def run_validation_checks() -> bool:
    """Run every check, print a pass/fail line for each, and return True if all pass."""
    results: list[tuple[str, bool | None]] = []

    def check(name: str, ok: bool | None) -> None:
        results.append((name, ok))

    # Black-Scholes against the textbook example
    check("Black-Scholes call = 4.76 (Hull)", _close(Option(42, 40, 0.5, 0.2, 0.10, kind="call").price(), 4.76, 0.01))
    check("Black-Scholes put = 0.81 (Hull)", _close(Option(42, 40, 0.5, 0.2, 0.10, kind="put").price(), 0.81, 0.01))

    # Put-call parity with and without a dividend yield
    for q in (0.0, 0.02):
        kw = dict(spot=100, strike=95, expiry=0.75, vol=0.3, rate=0.05, div_yield=q)
        c, p = Option(**kw, kind="call").price(), Option(**kw, kind="put").price()
        check(f"Put-call parity (q = {q:.0%})", _close(put_call_parity_gap(c, p, 100, 95, 0.75, 0.05, q), 0, 1e-10))

    # Analytical Greeks against bump-and-reprice estimates
    for kind in ("call", "put"):
        base = dict(spot=100, strike=105, expiry=0.5, vol=0.25, rate=0.04, div_yield=0.01, kind=kind)
        o, h = Option(**base), 1e-3
        up, dn = Option(**{**base, "spot": 100 + h}), Option(**{**base, "spot": 100 - h})
        v_up = Option(**{**base, "vol": 0.25 + h}).price()
        t_dn = Option(**{**base, "expiry": 0.5 - 1 / 365}).price()
        check(f"Greeks match finite differences ({kind})", all([
            _close(o.delta(), (up.price() - dn.price()) / (2 * h), rel_tol=1e-5),
            _close(o.gamma(), (up.price() - 2 * o.price() + dn.price()) / h**2, rel_tol=1e-3),
            _close(o.vega(), (v_up - o.price()) / h / 100, rel_tol=1e-2),
            _close(o.theta(), t_dn - o.price(), rel_tol=2e-2),
        ]))

    # Implied volatility round trip
    px = Option(100, 110, 0.25, 0.37, 0.04, kind="call").price()
    check("Implied vol recovers 37%", _close(implied_vol(px, 100, 110, 0.25, 0.04), 0.37, 1e-6))

    # Strategy shapes
    s = build_standard_strategies(spot=100, t=0.25, vol=0.25)
    cc = s["Covered Call"]
    check("Covered call upside is capped", _close(cc.pnl(np.array([200.0]))[0], cc.pnl(np.array([300.0]))[0], 1e-9)
          and cc.summary(100)["max_profit"] < float("inf"))
    check("Protective put upside is unlimited", s["Protective Put"].summary(100)["max_profit"] == float("inf"))
    collar = s["Collar"].pnl(np.linspace(1, 300, 1000))
    check("Collar bounds gain and loss", collar.min() > -10 and collar.max() < 10)
    be = Strategy("Long Call", [Leg("call", 1, 100, 5)]).breakevens(50, 150)
    check("Long call breakeven = strike + premium", len(be) == 1 and _close(be[0], 105, 1e-2))

    # Real estate identities
    deal = PropertyDeal(1_000_000, 10, 1_500, amort_years=30)
    check("Loan amortises to zero", _close(loan_balance(deal, 30), 0, 1e-4) and 0 < loan_balance(deal, 5) < deal.loan_amount)
    m = deal_metrics(PropertyDeal(2_000_000, 20, 1_400))
    egi = 20 * 1_400 * 12 * 0.95
    check("NOI, cap rate, DSCR and equity are consistent", all([
        _close(m["Year 1 NOI"], egi * 0.60, 1e-6),
        _close(m["Going-in Cap Rate"], egi * 0.60 / 2_000_000, 1e-12),
        _close(m["DSCR (Yr 1)"], m["Year 1 NOI"] / m["Annual Debt Service"], 1e-12),
        _close(m["Equity Invested"], 2_000_000 * 0.32, 1e-6),
    ]))

    # Bond identities
    check("Par bond prices at 100", _close(bond_price(0.05, coupon=0.05), 100, 1e-9))
    check("YTM of a $95 5% bond = 5.664%", _close(yield_to_maturity(95, coupon=0.05), 0.05664, 1e-4))
    check("Zero-coupon duration = maturity", _close(duration_convexity(0.04, coupon=0.0, years=7)["macaulay"], 7, 1e-9))

    # Reconciliation: Python engines vs the recalculated Excel workbooks
    cover = load_workbook(VAL_OUT, data_only=True)["Cover"]
    excel = {cover.cell(r, 2).value: cover.cell(r, 4).value for r in range(7, 14)}
    if excel.get("DCF — perpetuity growth") is None:
        check("Excel DCF = Python DCF", None)
    else:
        fin = pd.read_csv(DATA / "cost_financials.csv", index_col=0)
        mkt = json.loads((DATA / "market.json").read_text())
        spot = float(pd.read_csv(DATA / "comps.csv", index_col=0).loc["COST", "Price"])
        res = run_dcf(fin, DCFInputs(mkt["risk_free_10y"], mkt["beta"]), spot)
        check("Excel DCF = Python DCF (to the cent)", all([
            _close(res.price_perpetuity, excel["DCF — perpetuity growth"], 0.01),
            _close(res.price_exit, excel["DCF — exit multiple"], 0.01),
            _close(res.wacc, excel["WACC"], 1e-9),
        ]))
        check("Excel balance sheet balances in every year", excel["Model balance check (all years)"] == "OK")

    ws = load_workbook(RE_OUT, data_only=True)["Pro Forma"]
    if ws["C65"].value is None:
        check("Excel pro forma = Python pro forma", None)
    else:
        m = deal_metrics(BASE_DEAL)
        check("Excel pro forma = Python pro forma", all([
            _close(ws["C59"].value, m["Going-in Cap Rate"], 1e-12),
            _close(ws["C61"].value, m["Year 1 Cash-on-Cash"], 1e-12),
            _close(ws["C65"].value, m["Levered IRR"], 1e-9),
            _close(ws["C66"].value, m["Unlevered IRR"], 1e-9),
            _close(ws["C67"].value, m["Equity Multiple"], 1e-9),
        ]))

    for name, ok in results:
        print(f"  {'SKIP' if ok is None else 'PASS' if ok else 'FAIL'}  {name}")
    failed = [n for n, ok in results if ok is False]
    print(f"{len(results) - len(failed)} of {len(results)} checks passed" + (f"; failed: {failed}" if failed else ""))
    return not failed


# ==================================================================================================
# RUN THE PIPELINE
# ==================================================================================================
# Order matters: data -> Excel models -> recalculation -> figures -> validation. Validation runs last
# because it reads the recalculated workbooks.

def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description="Run the full multi-asset investment analysis pipeline.")
    parser.add_argument("--refresh-data", action="store_true",
                        help="download fresh market data before building (changes every downstream number)")
    parser.add_argument("--skip-excel", action="store_true", help="skip recalculating the workbooks in Excel")
    args = parser.parse_args(argv)

    print("Step 1  Data")
    if args.refresh_data or not (DATA / "market.json").exists():
        fetch_market_data()
    else:
        print(f"  using saved snapshot from {json.loads((DATA / 'market.json').read_text())['as_of']}")

    print("Steps 7-8  Excel models")
    build_valuation_workbook()
    build_real_estate_workbook()

    print("Step 9  Excel recalculation")
    if args.skip_excel:
        print("  skipped (--skip-excel)")
    else:
        recalc_in_excel([VAL_OUT, RE_OUT])

    print("Step 10  Figures and results")
    make_figures_and_results()

    print("Step 11  Validation")
    if not run_validation_checks():
        sys.exit(1)


if __name__ == "__main__":
    main()
