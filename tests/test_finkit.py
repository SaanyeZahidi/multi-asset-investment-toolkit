import numpy as np
import pytest

from finkit.fixed_income import bond_price, duration_convexity, yield_to_maturity
from finkit.options import Option, implied_vol, put_call_parity_gap
from finkit.real_estate import PropertyDeal, deal_metrics, loan_balance
from finkit.strategies import Leg, Strategy, build_standard_strategies


# Hull, Options Futures & Other Derivatives, Example 15.6: S=42, K=40, r=10%, sigma=20%, T=0.5
def test_black_scholes_textbook_values():
    call = Option(42, 40, 0.5, 0.2, 0.10, kind="call").price()
    put = Option(42, 40, 0.5, 0.2, 0.10, kind="put").price()
    assert call == pytest.approx(4.76, abs=0.01)
    assert put == pytest.approx(0.81, abs=0.01)


@pytest.mark.parametrize("q", [0.0, 0.02])
def test_put_call_parity(q):
    kw = dict(spot=100, strike=95, expiry=0.75, vol=0.3, rate=0.05, div_yield=q)
    c, p = Option(**kw, kind="call").price(), Option(**kw, kind="put").price()
    assert put_call_parity_gap(c, p, 100, 95, 0.75, 0.05, q) == pytest.approx(0, abs=1e-10)


@pytest.mark.parametrize("kind", ["call", "put"])
def test_greeks_match_finite_differences(kind):
    base = dict(spot=100, strike=105, expiry=0.5, vol=0.25, rate=0.04, div_yield=0.01, kind=kind)
    o = Option(**base)
    h = 1e-3
    up, dn = Option(**{**base, "spot": 100 + h}), Option(**{**base, "spot": 100 - h})
    assert o.delta() == pytest.approx((up.price() - dn.price()) / (2 * h), rel=1e-5)
    assert o.gamma() == pytest.approx((up.price() - 2 * o.price() + dn.price()) / h**2, rel=1e-3)
    v_up = Option(**{**base, "vol": 0.25 + h}).price()
    assert o.vega() == pytest.approx((v_up - o.price()) / h / 100, rel=1e-2)
    t_dn = Option(**{**base, "expiry": 0.5 - 1 / 365}).price()
    assert o.theta() == pytest.approx(t_dn - o.price(), rel=2e-2)


def test_implied_vol_round_trip():
    px = Option(100, 110, 0.25, 0.37, 0.04, kind="call").price()
    assert implied_vol(px, 100, 110, 0.25, 0.04) == pytest.approx(0.37, abs=1e-6)


def test_covered_call_equals_short_put_synthetically():
    s = build_standard_strategies(spot=100, t=0.25, vol=0.25)
    cc = s["Covered Call"]
    assert cc.pnl(np.array([200.0]))[0] == pytest.approx(cc.pnl(np.array([300.0]))[0])  # capped upside
    assert cc.summary(100)["max_profit"] < float("inf")
    assert s["Protective Put"].summary(100)["max_profit"] == float("inf")


def test_collar_bounds_loss_and_gain():
    s = build_standard_strategies(spot=100, t=0.25, vol=0.25)["Collar"]
    pnl = s.pnl(np.linspace(1, 300, 1000))
    assert pnl.min() > -10 and pnl.max() < 10


def test_breakeven_long_call():
    st = Strategy("Long Call", [Leg("call", 1, 100, 5)])
    assert st.breakevens(50, 150) == [pytest.approx(105, abs=1e-2)]


def test_loan_amortises_to_zero():
    deal = PropertyDeal(1_000_000, 10, 1_500, amort_years=30)
    assert loan_balance(deal, 30) == pytest.approx(0, abs=1e-4)
    assert 0 < loan_balance(deal, 5) < deal.loan_amount


def test_real_estate_metrics_consistency():
    deal = PropertyDeal(2_000_000, 20, 1_400)
    m = deal_metrics(deal)
    egi = 20 * 1_400 * 12 * 0.95
    assert m["Year 1 NOI"] == pytest.approx(egi * 0.60)
    assert m["Going-in Cap Rate"] == pytest.approx(egi * 0.60 / 2_000_000)
    assert m["DSCR (Yr 1)"] == pytest.approx(m["Year 1 NOI"] / m["Annual Debt Service"])
    assert m["Equity Invested"] == pytest.approx(2_000_000 * 0.32)


def test_bond_par_and_duration():
    assert bond_price(0.05, coupon=0.05) == pytest.approx(100)
    assert yield_to_maturity(95, coupon=0.05) == pytest.approx(0.05664, abs=1e-4)
    zero = duration_convexity(0.04, coupon=0.0, years=7)
    assert zero["macaulay"] == pytest.approx(7)


def test_python_dcf_matches_excel_model():
    """The Python DCF mirror must reproduce the recalculated Excel workbook."""
    import json
    from pathlib import Path

    import pandas as pd
    from openpyxl import load_workbook

    from finkit.valuation import DCFInputs, run_dcf

    root = Path(__file__).resolve().parents[1]
    xlsx = root / "models" / "COST_Valuation_Model.xlsx"
    wb = load_workbook(xlsx, data_only=True)
    cover = wb["Cover"]
    excel_px = {cover.cell(r, 2).value: cover.cell(r, 4).value for r in range(7, 14)}
    if excel_px.get("DCF — perpetuity growth") is None:
        pytest.skip("workbook has no cached values; run scripts/recalc_excel.ps1")

    fin = pd.read_csv(root / "data" / "cost_financials.csv", index_col=0)
    mkt = json.loads((root / "data" / "market.json").read_text())
    comps = pd.read_csv(root / "data" / "comps.csv", index_col=0)
    res = run_dcf(fin, DCFInputs(mkt["risk_free_10y"], mkt["beta"]), float(comps.loc["COST", "Price"]))
    assert res.price_perpetuity == pytest.approx(excel_px["DCF — perpetuity growth"], abs=0.01)
    assert res.price_exit == pytest.approx(excel_px["DCF — exit multiple"], abs=0.01)
    assert res.wacc == pytest.approx(excel_px["WACC"], abs=1e-9)


def test_python_pro_forma_matches_excel_model():
    from pathlib import Path

    from openpyxl import load_workbook

    from finkit.real_estate import BASE_DEAL

    xlsx = Path(__file__).resolve().parents[1] / "models" / "Multifamily_Pro_Forma.xlsx"
    ws = load_workbook(xlsx, data_only=True)["Pro Forma"]
    if ws["C65"].value is None:
        pytest.skip("workbook has no cached values; run scripts/recalc_excel.ps1")
    m = deal_metrics(BASE_DEAL)
    assert ws["C59"].value == pytest.approx(m["Going-in Cap Rate"], abs=1e-12)
    assert ws["C61"].value == pytest.approx(m["Year 1 Cash-on-Cash"], abs=1e-12)
    assert ws["C65"].value == pytest.approx(m["Levered IRR"], abs=1e-9)
    assert ws["C66"].value == pytest.approx(m["Unlevered IRR"], abs=1e-9)
    assert ws["C67"].value == pytest.approx(m["Equity Multiple"], abs=1e-9)
