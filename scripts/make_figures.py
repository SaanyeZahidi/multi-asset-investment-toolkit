"""Generate all figures (figures/*.png) and headline numbers (reports/results.json)."""
from __future__ import annotations

import json
import sys
from dataclasses import replace
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402
from matplotlib.colors import LinearSegmentedColormap, TwoSlopeNorm  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from finkit.fixed_income import bond_price, duration_convexity, price_change_estimate  # noqa: E402
from finkit.options import Option  # noqa: E402
from finkit.real_estate import BASE_DEAL, deal_metrics, irr_sensitivity, max_price_for_target_irr, pro_forma  # noqa: E402
from finkit.strategies import (backtest_stats, build_standard_strategies, covered_call_backtest,  # noqa: E402
                               strategy_greeks)
from finkit.valuation import DCFInputs, reverse_dcf, run_dcf  # noqa: E402

FIG = ROOT / "figures"
FIG.mkdir(exist_ok=True)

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


# ------------------------------------------------------------------ data
fin = pd.read_csv(ROOT / "data" / "cost_financials.csv", index_col=0)
comps = pd.read_csv(ROOT / "data" / "comps.csv", index_col=0)
mkt = json.loads((ROOT / "data" / "market.json").read_text())
prices = pd.read_csv(ROOT / "data" / "prices.csv", index_col=0, parse_dates=True)
cost_px = prices["COST"].dropna()
spot = float(comps.loc["COST", "Price"])
rf = mkt["risk_free_10y"]
q = (mkt.get("dividend_rate") or 0) / spot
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
lev_scen = {f"{ltv:.0%} LTV": deal_metrics(replace(BASE_DEAL, ltv=ltv)) for ltv in (0.0001, 0.50, 0.65, 0.75)}
results["real_estate"] = {
    "metrics": {k: float(v) for k, v in m.items()},
    "mortgage_constant": BASE_DEAL.annual_debt_service / BASE_DEAL.loan_amount,
    "max_price_12pct_irr": max_price_for_target_irr(BASE_DEAL, 0.12),
    "leverage_scenarios": {k: {kk: float(v[kk]) for kk in ("Year 1 Cash-on-Cash", "Levered IRR", "Equity Multiple",
                                                            "DSCR (Yr 1)")} for k, v in lev_scen.items()},
}

# ------------------------------------------------------------------ 6. fixed income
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

(ROOT / "reports").mkdir(exist_ok=True)
(ROOT / "reports" / "results.json").write_text(json.dumps(results, indent=2, default=float))
print("wrote reports/results.json")
