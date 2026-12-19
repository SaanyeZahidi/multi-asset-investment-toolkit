# Multi-Asset Investment Research: Equity Valuation, Derivatives Overlay & Real Estate Underwriting

**Data as of 18 December 2026** · All figures are reproducible from this repository (`scripts/`) · *Educational analysis, not investment advice*

---

## Executive summary

| Area | Question | Answer |
|---|---|---|
| **Equity valuation:** Costco (COST) | Is the share price supported by fundamentals? | **Fully valued (Hold).** The base-case DCF is **$382** against a **$1,037** share price. Peer multiples imply **$474–$496**. To justify $1,037, the market needs **~19% annual revenue growth for 10 years**, or a **10.1% EBIT margin** (vs. 3.85% today), or investors accepting a **~5.2%** expected return. |
| **Options overlay** | Can derivatives improve the risk profile of a COST position? | A monthly 5%-OTM covered call earned **0.84% premium per month**. It cut volatility from **21.6% to 17.6%** and raised the return per unit of risk (**1.15 vs 1.09**), but gave up **3.3 pts of CAGR** because COST rallied through the cap in 35% of months. A **collar** limits the 30-day loss to **–$50/share** for a net **credit** of $2.39. |
| **Real estate:** 24-unit multifamily | Does a $3.5m acquisition meet a 12% levered IRR hurdle? | **No, not at the asking price.** The going-in cap rate is **6.73%** and the levered IRR is **9.8%** (equity multiple 1.55x). The cap rate is *below* the 7.58% mortgage constant (negative leverage on cash yield). The deal clears 12% at **≤ $3.38m**, so the bid is **3.5% below ask**. |
| **Fixed income:** 10-yr 4.5% bond | How exposed is the bond to rate moves? | Modified duration **7.92**, DV01 **$0.076** per $100. In a +200bp shock, duration alone overstates the loss (–15.8% vs –14.4% actual). Adding convexity closes the gap to within 0.02 pts. |

---

## 1. Equity valuation: Costco Wholesale (NASDAQ: COST)

### 1.1 Why Costco
Costco is a very consistent large-cap compounder. Revenue grew from $242.3bn (FY2023) to **$303.2bn (FY2026)**, a 7.8% CAGR, and EBIT margin rose from 3.35% to **3.85%**. In FY2024 it returned **$9.7bn** to shareholders, including a special dividend, while *reducing* debt. That makes it a good test of a central question: *how much should investors pay for quality?*

### 1.2 Model architecture (`models/COST_Valuation_Model.xlsx`)
- **Three-statement model.** FY2023–26 historicals and a 10-year projection. The income statement, balance sheet and cash flow statement are fully linked: cash is the balancing item, PP&E rolls forward with capex less D&A, and equity rolls forward with net income, SBC, dividends and buybacks. **The balance check is zero in every year.**
- **Drivers.** Revenue growth, gross margin and SG&A ratio; working-capital days (DSO 4.8, DIO 26.5, DPO 31.0). Costco's negative working capital is a structural *source* of cash, and the model captures it.
- **DCF.** Unlevered FCF with mid-year discounting. WACC comes from CAPM: risk-free 4.98% (10Y UST), β 0.82, ERP 5.0% → cost of equity 9.10%, giving **WACC 9.01%**. Debt is only ~2% of capital.
- **Terminal value (value-driver formula).** TV = NOPAT × (1 − g/RONIC) / (WACC − g). A plain Gordon-growth formula on final-year FCF would carry growth-level capex (supporting ~4–8% growth) into a 3% perpetuity and understate value. The value-driver formula ties reinvestment to the terminal growth rate.
- **Comps.** Walmart, Target, BJ's, Dollar General and Dollar Tree, on EV/Revenue, EV/EBITDA and P/E (LTM and NTM).

### 1.3 Results

![Football field](../figures/04_valuation_football_field.png)

| Method | Implied value / share | vs. $1,037 |
|---|---|---|
| DCF: perpetuity growth (base: WACC 9.0%, g 3.0%) | **$382** | –63% |
| DCF: perpetuity range (WACC ±1%, g 2–4%) | $314 – $511 | |
| DCF: exit multiple (20x EBITDA) | $655 | –37% |
| Comps: peer median EV/EBITDA (13.7x) | $496 | –52% |
| Comps: peer median P/E NTM (18.9x) | $474 | –54% |

COST trades at **30.4x EV/EBITDA** and **41.4x forward P/E**. That is a **122% premium** to the peer median EV/EBITDA and a **119% premium** to the median forward P/E.

### 1.4 Reverse DCF: what the price implies
I kept the model fixed and solved for one lever at a time so that the DCF equals $1,037:

| Lever | Base case | Required to justify $1,037 |
|---|---|---|
| 10-year revenue CAGR | ~6.2% (fading 8% → 4%) | **~19.0% p.a.** |
| EBIT margin | 3.85% | **10.1%** (2.6x today) |
| Discount rate (WACC) | 9.0% | **5.2%** (≈ the 10Y Treasury + 25bp) |

### 1.5 Robustness checks
- **Return on new capital.** RONIC of 15% / 20% / 30% / 100% gives $369 / $382 / $395 / $413. Even a near-zero reinvestment burden doesn't close the gap.
- **Equity risk premium.** Cutting the ERP to 4.0% lowers WACC to 8.2% and gives $440.
- **Exit multiple.** The exit-multiple DCF reaches $1,037 only at **~35.5x EBITDA in FY2036**. That is above today's 30.4x, which would have to persist and then expand after a decade of growth.

### 1.6 View
**Fully valued (Hold), not a short.** Costco's quality is real: ~38% return on invested capital, rising margins and a negative working-capital cycle. But the price already capitalises that quality at a rate close to a government bond yield. The premium has lasted for years, so a short position would need a catalyst. The base case is therefore *no new capital at current levels*, with a fair-value range of roughly **$450–$650**.

**Key risks to this view:** (1) faster international expansion or a membership-fee increase lifts growth beyond the model; (2) lower interest rates compress the discount rate; (3) the scarcity premium for defensive large-caps persists.

---

## 2. Derivatives: options pricing, Greeks & strategy overlay

### 2.1 Pricing engine (`finkit/options.py`)
The engine is Black-Scholes-Merton with a continuous dividend yield and analytical Greeks. Implied volatility is solved with Newton-Raphson plus bisection as a fallback. Tests check it against Hull's textbook example, against put-call parity, and against finite-difference Greeks.

![Greeks](../figures/01_option_greeks.png)

A 30-day at-the-money COST call (σ = 20.3%) is worth **$24.55**: Δ 0.52, Γ 0.0066, Θ –$0.46/day, Vega $1.18 per vol point. The charts show the textbook behaviour:
- **Gamma and theta concentrate at the strike as expiry approaches.** Short-dated options are cheap in dollars but decay fastest.
- **Vega grows with time.** A 1-year option carries ~3.3x the vega of a 30-day one.

### 2.2 Strategy comparison (30-day, ±5% OTM)

![Strategies](../figures/02_strategy_payoffs.png)

| Strategy | Net premium | Max profit | Max loss | Breakeven | Position Δ | Use case |
|---|---|---|---|---|---|---|
| Covered call | +$7.75 | $59.50 | –$1,029.50 | $1,029.50 | 0.77 | Income on a holding; caps upside |
| Cash-secured put | +$5.36 | $5.36 | –$979.64 | $979.64 | 0.16 | Get paid to bid 5% below market |
| Protective put | –$5.36 | Unlimited | **–$57.61** | $1,042.61 | 0.84 | Insurance; costs carry (Θ –$0.23/day) |
| Collar | **+$2.39** | $54.14 | **–$49.86** | $1,034.86 | 0.61 | Near-costless hedge; low net vega (–0.16) |

### 2.3 Backtest: systematic covered call, Feb 2017 – Nov 2026 (118 monthly rolls)

![Backtest](../figures/03_covered_call_backtest.png)

| | Buy & hold | Covered call |
|---|---|---|
| CAGR | **23.5%** | 20.2% |
| Volatility | 21.6% | **17.6%** |
| Return / volatility | 1.09 | **1.15** |
| Max drawdown (monthly) | –24.8% | **–23.3%** |
| Months called away | – | 34.7% |

**Interpretation:** covered calls swap right-tail upside for premium. On a stock that compounded at 23.5%, the cap cost more than the premium earned. The strategy still delivered better risk-adjusted returns and smaller drawdowns, so it suits an income- or volatility-targeted mandate. **Limitation:** historical option quotes weren't available, so premiums are modelled at trailing realised volatility. Implied volatility usually sits above realised, so actual premiums would likely have been *higher*.

---

## 3. Real estate: 24-unit multifamily acquisition

`models/Multifamily_Pro_Forma.xlsx` is a fully formula-driven pro forma. It covers the operating statement, debt amortisation schedule, exit waterfall, and levered and unlevered IRR.

**Deal:** $3.5m ($145,833/unit) · $1,450 average rent · 6% vacancy · 42% expense ratio · 65% LTV at 6.50%, 30-year amortisation · 5-year hold · exit at a 7.0% cap rate on forward NOI.

![Real estate](../figures/05_real_estate.png)

| Metric | Value |
|---|---|
| Year 1 NOI | $235,526 |
| Going-in cap rate | **6.73%** |
| Year 1 DSCR | 1.36x |
| Year 1 / average cash-on-cash | 4.3% / 5.4% |
| Break-even occupancy | 79.4% |
| **Levered IRR / unlevered IRR** | **9.8% / 7.8%** |
| Equity multiple | 1.55x |

**Leverage analysis.** The cap rate (6.73%) sits below the mortgage constant (7.58%), so every extra dollar of debt **lowers** current cash yield. Cash-on-cash falls from 6.4% all-cash to 3.1% at 75% LTV. Levered IRR still **rises** with leverage (7.8% → 10.9%), because the 6.5% cost of debt is below the 7.8% unlevered return over the hold. The investor gains IRR but takes on thinner coverage (DSCR 1.18x at 75% LTV) and more exposure to the exit cap rate.

**Recommendation.** The deal misses a 12% levered hurdle at ask. The maximum price that clears it is **$3.38m**, a 3.5% discount. The sensitivity grid shows that **exit cap and rent growth matter more than a few percent on price**. A 3.5% price cut adds ~2.2 pts of IRR, while each 50bp of cap-rate expansion costs ~3 pts and each 1 pt of rent growth is worth ~4–5 pts.

---

## 4. Fixed income: duration & convexity

![Bond](../figures/06_bond_duration_convexity.png)

A 10-year 4.5% semi-annual bond at a 4.98% YTM is priced at **$96.26**: Macaulay duration 8.12, modified duration **7.92**, convexity 75.3, DV01 $0.076.

| Shock | Actual | Duration only | Duration + convexity |
|---|---|---|---|
| +200bp | –14.43% | –15.84% | –14.34% |
| –200bp | +17.46% | +15.84% | +17.35% |

Positive convexity means the bond gains more when rates fall than it loses when they rise. A duration-only hedge therefore misstates large moves by ~1.5 pts.

---

## Methodology & limitations
- **Data:** Yahoo Finance snapshot (`data/`, dated). Financial statement items are as reported. FY2026 revenue is derived as COGS + gross profit where the feed was incomplete.
- **Costco DCF:** a single-scenario base case. Leases are included in debt. SBC is treated as a real cost, not added back. Share count is held near flat.
- **Options:** European exercise, flat volatility (no skew), no transaction costs. Backtest premiums are modelled, not observed.
- **Real estate:** an illustrative deal with market-typical assumptions, not a specific listing. Pre-tax only (no depreciation tax shield).
- **Validation:** 14 unit tests. These include tests asserting that the Python DCF and real-estate engines reproduce the Excel workbooks to the cent.
