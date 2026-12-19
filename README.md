# Multi-Asset Investment Analysis Toolkit

An end-to-end investment research project covering **equity valuation, derivatives, real estate and fixed income**. It combines formula-driven Excel models, a tested Python analytics library and a written research report.

> **Headline finding:** Costco (COST) is an exceptional business priced for perfection. A 10-year DCF gives **$382/share** against a **$1,037** market price, and peer multiples imply ~$475–$500. A reverse DCF shows the price needs **~19% annual revenue growth for a decade**, or investors accepting a **~5.2% expected return**.
> 📄 **[Read the full research report →](reports/Investment_Research_Report.md)**

![Valuation football field](figures/04_valuation_football_field.png)

---

## What's inside

| Module | Deliverable | Concepts demonstrated |
|---|---|---|
| **Equity valuation** | [`models/COST_Valuation_Model.xlsx`](models/COST_Valuation_Model.xlsx) | Linked **three-statement model** (balance sheet balances every year), **DCF** (CAPM/WACC, mid-year convention, value-driver terminal value, WACC × g sensitivity), **comparable company analysis**, reverse DCF |
| **Derivatives** | [`finkit/options.py`](finkit/options.py), [`finkit/strategies.py`](finkit/strategies.py) | Black-Scholes-Merton pricing, **Delta / Gamma / Theta / Vega**, implied vol solver, put-call parity |
| **Options strategies & risk** | [`figures/02_strategy_payoffs.png`](figures/02_strategy_payoffs.png) | **Covered calls, cash-secured puts, protective puts, collars**: payoffs, breakevens, position Greeks, plus a 10-year covered-call **backtest** |
| **Real estate** | [`models/Multifamily_Pro_Forma.xlsx`](models/Multifamily_Pro_Forma.xlsx) | **NOI, cap rate, cash-on-cash, levered/unlevered IRR**, DSCR, debt amortisation, positive vs. negative leverage, max bid for a target IRR |
| **Fixed income** | [`finkit/fixed_income.py`](finkit/fixed_income.py) | Bond pricing, YTM, **Macaulay/modified duration, convexity, DV01**, rate-shock analysis |
| **Research & communication** | [`reports/Investment_Research_Report.md`](reports/Investment_Research_Report.md) | Executive summary, investment view, risks, methodology and limitations |

## Excel models

Both workbooks are **live formula models**, not pasted values. Inputs are in blue, calculations in black and cross-sheet links in green, following banking convention.

**`COST_Valuation_Model.xlsx`:** `Cover` → `Historicals` → `Assumptions` → `Model` (IS / BS / CF) → `DCF` → `Comps`
- 4 years of reported history plus a 10-year projection, driven by margin, working-capital-days and capital-return assumptions
- Change any blue cell (e.g. revenue growth, WACC inputs, terminal growth) and the whole model updates. The cover sheet reports the balance check.

**`Multifamily_Pro_Forma.xlsx`:** assumptions → operating statement → debt schedule → exit → cash flows → returns (Excel `IRR`, `PMT`, `FV`)

## Selected outputs

| Options Greeks across expiries | Covered call vs buy-and-hold |
|---|---|
| ![](figures/01_option_greeks.png) | ![](figures/03_covered_call_backtest.png) |

| Real estate IRR sensitivity & NOI allocation | Bond duration vs convexity |
|---|---|
| ![](figures/05_real_estate.png) | ![](figures/06_bond_duration_convexity.png) |

## Quality controls
- **14 unit tests** (`pytest`): Black-Scholes vs. Hull's textbook values, put-call parity, analytical Greeks vs. finite differences, implied-vol round trip, loan amortisation, bond pricing identities.
- **Excel ↔ Python reconciliation:** tests assert that the Python DCF and real-estate engines reproduce the Excel workbooks **to the cent**, so both implementations check each other.
- **Recalculated in Microsoft Excel** with zero formula errors (`scripts/recalc_excel.ps1`).

## Reproduce

```bash
python -m venv .venv && .venv/Scripts/activate      # macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt

python scripts/fetch_data.py               # snapshot market & financial data -> data/
python scripts/build_valuation_model.py    # -> models/COST_Valuation_Model.xlsx
python scripts/build_real_estate_model.py  # -> models/Multifamily_Pro_Forma.xlsx
powershell -File scripts/recalc_excel.ps1 models/*.xlsx   # optional, Windows + Excel: cache formula values
python scripts/make_figures.py             # -> figures/*.png, reports/results.json
pytest
```

Or run every stage in one go with the single-file walkthrough, which explains each step and the reasoning behind it:

```bash
python pipeline/full_pipeline.py           # add --refresh-data to re-download market data first
```

## Repository layout

```
finkit/            Python analytics library (options, strategies, real estate, fixed income, valuation)
scripts/           Data pipeline, Excel model builders, figure generation
pipeline/          The whole project as one annotated, runnable file
models/            Excel deliverables
data/              Dated data snapshot used throughout (reproducibility)
figures/           Charts used in the report
reports/           Research report + machine-readable results
tests/             Unit and reconciliation tests
```

## Data & limitations
Market and financial data come from Yahoo Finance via `yfinance` (snapshot 18 Dec 2026). The multifamily deal is illustrative. Backtest option premiums are modelled at realised volatility because historical quotes weren't available. See the report's *Methodology & limitations* section. **This is educational analysis, not investment advice.**
