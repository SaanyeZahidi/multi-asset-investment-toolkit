"""Download and snapshot all market and fundamental data used by the project.

Outputs (data/):
  cost_financials.csv   Costco annual IS / BS / CF line items, USD millions
  comps.csv             Trading multiples inputs for Costco and peers
  prices.csv            Daily adjusted closes (COST, SPY) for the options backtest
  market.json           Snapshot date, risk-free rate, COST spot and beta
"""
from __future__ import annotations

import json
from datetime import date
from pathlib import Path

import pandas as pd
import yfinance as yf

DATA = Path(__file__).resolve().parents[1] / "data"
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
    cols = sorted(set(inc.columns) & set(bs.columns) & set(cf.columns))[-4:]
    inc, bs, cf = inc[cols], bs[cols], cf[cols]

    cogs = _get(inc, "Cost Of Revenue", "Reconciled Cost Of Revenue")
    gross = _get(inc, "Gross Profit")
    revenue = _get(inc, "Total Revenue", "Operating Revenue").fillna(cogs + gross)
    revenue = revenue.where(revenue.notna() & (revenue > 0), cogs + gross)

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


def main() -> None:
    DATA.mkdir(exist_ok=True)
    fin = costco_financials()
    fin.to_csv(DATA / "cost_financials.csv", float_format="%.3f")

    comps = comps_table()
    comps.to_csv(DATA / "comps.csv", float_format="%.4f")

    px = yf.download([TICKER, "SPY"], period="10y", auto_adjust=True, progress=False)["Close"]
    px.to_csv(DATA / "prices.csv", float_format="%.4f")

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


if __name__ == "__main__":
    main()
