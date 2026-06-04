# Finance Analytics Dashboard

A personal quantitative research toolkit for equity valuation, options signal modeling, and market intelligence. Built in Python, runs locally. No paid data sources - everything pulls from free public APIs (yfinance, CFTC).

---

## What This Is

This project is the full stack behind my personal stock research workflow. For every stock I follow, I run a four-step process:

1. **Earnings analysis** - read the 10-Q, check beats/misses, update the thesis
2. **DCF model** - build a 7-year discounted cash flow model with Bear/Base/Bull scenarios
3. **Buying entries** - translate DCF output into actionable entry zones with position sizing
4. **Technical levels** - overlay weekly chart structure (support, resistance, MAs, gaps)

On top of that, I run an **options signal model** that scores each stock on a dual LEAP/Swing track, backtests those signals over 3 years of history, and surfaces live buy/put signals via a local dashboard. A **market intelligence layer** pulls dealer gamma exposure, CFTC positioning, and short interest to provide macro and flow context.

---

## Repo Structure

```
finance-analytics-dashboard/
│
├── NVIDIA/  NFLX/  LITE/  HOOD/  META/  ...   ← one folder per covered stock
│   ├── build_dcf.py              generate the Excel DCF workbook
│   ├── add_analyst_tab.py        append Wall St. consensus estimates tab
│   ├── add_buying_entries_tab.py append entry zones + position sizing tab
│   ├── add_technical_tab.py      append weekly chart key levels tab
│   └── add_volatility_tab.py     append IV analysis tab
│
├── OPTIONS_MODEL/                ← options signal scoring engine
│   ├── signals/
│   │   ├── classical.py          RSI, MACD, moving averages, momentum
│   │   ├── smc.py                Smart Money Concepts: AMD, BOS, FVG, sweeps
│   │   ├── candles.py            candlestick pattern detection
│   │   ├── bearish.py            bearish signal set (for put model)
│   │   ├── daytrading.py         ORB, VWAP, Judas Swing (intraday)
│   │   ├── market_regime.py      broad market trend filter
│   │   └── options_flow.py       IV rank, P/C ratio, term structure
│   ├── scoring.py                dual LEAP/Swing weighted scoring engine
│   ├── backtest.py               3-year walk-forward backtest
│   ├── forward_test.py           day trade live logger + EOD settler
│   ├── chart.py                  signal chart generator
│   └── data.py                   yfinance data layer (OHLCV, options, IV)
│
├── dashboard/
│   ├── app.py                    Flask server → http://localhost:5050
│   ├── stocks_config.json        per-ticker thesis, entry zones, catalysts
│   └── static/index.html         frontend: live prices, thesis tracker, signal panel
│
├── MARKET_INTEL/
│   ├── gamma.py                  dealer gamma exposure (GEX) engine
│   ├── cot.py                    CFTC Commitment of Traders (COT) positioning
│   └── short_interest.py         short float, squeeze metrics
│
├── judas_alert.py                cron-based morning swing scanner
├── fix_excel_ui.py               Excel workbook UI cleanup utility
├── requirements.txt
└── README.md
```

---

## Components

### 1. Per-Ticker DCF Research Workflow

Each ticker folder contains four scripts that build out a single multi-tab Excel workbook.

#### `build_dcf.py` - Core Valuation Model

Generates a `{TICKER}_DCF_Model.xlsx` with two sheets: **DCF** and **WACC**.

**DCF sheet structure:**
- 7-year explicit projection period (Bear / Base / Bull scenarios side by side)
- Terminal value using Gordon Growth Model, discounted at WACC
- Three 5×5 sensitivity tables:
  - WACC × Terminal Growth Rate
  - Revenue Growth × EBIT Margin
  - Beta × Risk-Free Rate
- All cells are live Excel formulas - nothing is hardcoded as a value in the Python

**WACC sheet:**
- Forward-looking beta (not 5-year historical - historical beta is inflated by run-ups and overstates the discount rate)
- Separate cells for cost of equity (CAPM), cost of debt, and tax shield
- Final WACC feeds back into the DCF via a named range

**Why 7 years?** Shorter DCFs (5-year) put too much weight on the terminal value (often 80%+ of EV), making the model extremely sensitive to the terminal growth assumption. 7 years reduces terminal value concentration to ~65% and forces you to model the business more carefully.

#### `add_analyst_tab.py` - Wall Street Consensus

Adds an **Analyst Targets** sheet: price targets from major sell-side firms, consensus low/avg/high, and a comparison to the DCF output. This cross-check matters because DCF can miss intangible moats and ecosystem value that analysts price in.

#### `add_buying_entries_tab.py` - Entry Zone Framework

Translates DCF + analyst consensus into a tiered entry strategy using a **5-Tier Blending Framework**:

| Tier | Category | Analyst Weight | DCF Weight | Rationale |
|------|----------|---------------|-----------|-----------|
| 1 | Platform / Ecosystem | 80% | 20% | DCF misses ecosystem optionality; non-linear growth |
| 2 | Pick & Shovel / High-Growth Infra | 85% | 15% | Hypergrowth makes DCF less reliable; analyst TAM anchors better |
| 3 | Standard Growth | 75% | 25% | Profitable but growth-dependent; DCF useful but secondary |
| 4 | Mature / Defensive | 60% | 40% | Predictable cash flows; DCF is highly reliable |
| 5 | Speculative / Pre-Profit | 100% | 0% | No meaningful DCF; analyst conviction only |

The logic: analyst weight goes up where DCF is less reliable (high-growth, ecosystem businesses). DCF weight goes up where cash flows are predictable (mature, defensive). This maps to information content, not risk level.

**Risk scoring** adjusts zones further:
- **Long-Term Risk (1–5):** moat width, competition, tail risk → applies a zone discount (`(LT Score − 1) / 4 × 35%`)
- **Short-Term Risk (1–5):** earnings consistency, guidance risk, balance sheet → applies a position size multiplier

#### `add_technical_tab.py` - Weekly Chart Key Levels

Adds a **Key Levels** tab with support/resistance from the weekly chart, open price gaps, 20/50/200 MA levels, and scenario narratives. No external API - sourced from chart analysis.

#### `add_volatility_tab.py` - IV Context

Adds an **IV Analysis** tab with implied volatility vs. historical vol, IV rank, and notes on how current IV affects option strategy selection (e.g. high IV → sell premium or spread, low IV → buy LEAP).

---

### 2. Options Signal Model (`OPTIONS_MODEL/`)

The options model scores each stock on two independent tracks - LEAP and Swing - using the same underlying signals but with different weights. The reason for two tracks: the signals that matter for a 12-month hold are fundamentally different from those that matter for a 30-90 day swing.

#### Signal Modules (`signals/`)

**`classical.py`** - Standard technical indicators:
- RSI (14): overbought/oversold with divergence detection
- MACD: crossover timing and histogram trend
- Moving averages: 20/50/200 MA positioning, golden/death cross
- Momentum: higher highs / higher lows structure
- Range contraction: Bollinger Band squeeze before a move
- Volume exhaustion: climax volume patterns

**`smc.py`** - Smart Money Concepts (institutional footprint signals):
- AMD cycle detection: Accumulation → Manipulation → Distribution phase identification
- Liquidity sweeps: price briefly takes out a key level then reverses (smart money fills orders against retail stops)
- Fair Value Gaps (FVG): imbalance zones from 3-candle sequences where price moved too fast to trade fairly - price tends to return and fill these
- Break of Structure (BOS): first candle close above a prior swing high = directional confirmation
- Equal lows: multiple tests of the same support = liquidity pool that will eventually be swept

**`candles.py`** - Candlestick pattern detection:
- Hammer, bullish engulfing, morning star, dragonfly doji (bullish reversals)
- Shooting star, bearish engulfing, evening star, gravestone doji (bearish reversals)
- Three white soldiers / three black crows (momentum continuation)
- Pin bars at key levels

**`options_flow.py`** - Options market signals:
- IV rank: where current IV sits relative to its 52-week range (low IV rank = cheap options)
- Put/Call open interest ratio: high P/C = crowd net short = contrarian buy signal (Bollen & Whaley, 2004)
- IV term structure: contango (near IV < far IV) vs. backwardation. Steep contango = cheap LEAP window (Dew-Becker et al., 2017)

**`daytrading.py`** - Intraday signals:
- Opening Range Breakout (ORB): first 15-minute high/low as the day's structure anchors
- VWAP: trend direction and mean-reversion signals relative to volume-weighted average price
- Judas Swing: pre-market low sweep in the first 30 minutes of trading - smart money raids retail stops below PM low, then reverses hard; scores 0–5 on sweep depth, reclaim speed, and volume

**`market_regime.py`** - Macro filter:
- SPY/QQQ trend and momentum regime (bull/bear/choppy)
- Filters signals: put setups penalized in bull regime, call setups penalized in bear regime

#### `scoring.py` - Dual LEAP / Swing Weighted Engine

All signals feed into two independent weighted scores:

**LEAP weights** (structural signals emphasized):
- 200 MA, AMD phase, and IV rank weighted highest (1.5×) - you need the long-term floor to hold and IV cost is critical when you're buying 365 days of theta
- MACD weighted near-zero (0.1×) - fires and reverses many times over a year, adding noise not signal
- Candles weighted modestly (0.9×) - useful for timing entry but not a year-long thesis driver

**Swing weights** (trigger signals emphasized):
- MACD, BOS, candles, and liquidity sweeps weighted higher - you need a near-term catalyst
- 200 MA and AMD still matter but are less critical for a 30-90 day hold

**Scoring thresholds (backtested):**
- Score 23–28 = Buy Zone (70% historical win rate at +50% option premium)
- Score > 28 = Extended - don't chase, the move has already started
- Score < 20 = Below threshold - skip

**Day trade tier:** PRIME (ORB + VWAP both aligned) and WATCH (one signal missing). EXTENDED day trade score = already moved, avoid.

#### `backtest.py` - Walk-Forward Backtest

Tests how well the signal scores predicted option premium gains historically.

**Methodology:**
1. For each date with a signal above threshold, compute the ATM call premium using Black-Scholes (30-day expiry, realized vol as IV proxy)
2. Walk each subsequent daily close for 30 calendar days, repricing the option as time decays
3. Record whether the option premium touched +10% / +25% / +50% / +100% at any point in the window
4. Mark the signal ineligible if it doesn't have 30 full forward days of data (no lookahead bias)

Stock price returns (30/60/90d) are tracked as a secondary reference only - the model is calibrated to option premium, not stock moves.

**Run:**
```bash
cd /path/to/finance-analytics-dashboard
python3 -m OPTIONS_MODEL.backtest                    # 3-year history (default)
python3 -m OPTIONS_MODEL.backtest --months 36        # explicit window
python3 -m OPTIONS_MODEL.backtest --compare          # compare 4 weight configs
python3 -m OPTIONS_MODEL.backtest --tickers NVDA NFLX AMZN
```

**Backtested results (3-year window):**
- Score 23–28 buy zone: **70% win rate** at +50% option premium within 30 days
- Candle confirmation adds ~13 percentage points to win rate
- Put model in bull regime: 48% win rate - bias toward call setups unless regime is shifting

#### `forward_test.py` - Live Day Trade Logger

Logs every PRIME/WATCH day trade signal in the morning and settles each trade at EOD by replaying 5-minute bars to determine the realistic outcome. Builds a running P&L log in `reports/forward_test_log.csv`.

```bash
python3 -m OPTIONS_MODEL.forward_test --scan        # morning: log signals
python3 -m OPTIONS_MODEL.forward_test --settle      # EOD: settle open trades
python3 -m OPTIONS_MODEL.forward_test --stats       # print running summary
```

---

### 3. Live Dashboard (`dashboard/`)

A Flask server that runs locally at `http://localhost:5050`.

**`app.py`** pulls live prices via yfinance (pre/post-market aware) and serves:
- Current price vs. entry zones (TRIM / HOLD / GOOD ENTRY / ELITE BUY / GENERATIONAL)
- Thesis checklist: key metrics with green/yellow/red status
- Next catalyst (earnings date, FOMC, product launch)
- Options signal score for each ticker

**`stocks_config.json`** is the configuration layer - defines entry zones, thesis bullet points, and catalyst dates per ticker. Update this file to add new stocks or revise levels.

**Run:**
```bash
cd dashboard
python3 app.py
# open http://localhost:5050
```

---

### 4. Market Intelligence (`MARKET_INTEL/`)

Context layer that runs alongside the signal model to answer: *what is the broader market doing, and what are institutions positioned for?*

#### `gamma.py` - Dealer Gamma Exposure (GEX)

Computes net dealer GEX across the options chain using Black-Scholes gamma:

```
Call GEX = +OI × Γ × 100 × S    (dealers sold calls → hedge by selling stock into rallies)
Put GEX  = −OI × Γ × 100 × S    (dealers sold puts → hedge by buying dips)
Net GEX  = Σ(Call GEX) + Σ(Put GEX)
```

**Interpretation:**
- **Net GEX > 0 (positive gamma):** dealers are net long gamma. They buy dips and sell rallies to stay hedged → vol suppression, price pinning near gamma wall
- **Net GEX < 0 (negative gamma):** dealers are net short gamma. They sell dips and buy rallies → volatility amplification, moves accelerate
- **Gamma flip level:** the strike where cumulative GEX crosses zero - most important transition zone. Price above flip = vol suppression; price below flip = vol expansion
- **Gamma wall:** strike with highest call GEX - acts as a price magnet and resistance zone
- **Put wall:** strike with highest put GEX magnitude - acts as support magnet

Also computes an aggregate **market gamma regime** using SPY (50%), QQQ (35%), IWM (15%).

#### `cot.py` - CFTC Commitment of Traders

Fetches weekly COT positioning for ES (S&P 500 E-mini) and NQ (Nasdaq-100 E-mini) from the **CFTC public reporting API** (free, no API key required). Tracks Managed Money (hedge fund) net longs vs. shorts - extreme positioning often precedes reversals.

#### `short_interest.py` - Short Interest and Squeeze Metrics

Pulls short float %, days-to-cover, and month-over-month short interest change via yfinance. High short interest + price strength = squeeze fuel; increasing shorts = institutional conviction against the stock.

---

### 5. `judas_alert.py` - Morning Swing Scanner

Runs every 5 minutes from 9:28–10:35 AM ET (via cron) and fires a macOS push notification when the **Judas Swing** pattern scores ≥ 3/5 on any portfolio ticker.

The Judas Swing is a manipulation pattern: in the first 30 minutes of trading, price sweeps below the pre-market low to trigger retail stop losses, then reverses sharply as smart money absorbs the liquidity. The signal scores sweep depth, reclaim speed, and volume confirmation.

**Install cron (update path to your local clone):**
```bash
crontab -e
# Add:
# */5 9-10 * * 1-5 cd /path/to/finance-analytics-dashboard && python3 judas_alert.py >> /tmp/judas_alert.log 2>&1
```

---

## Data Sources

| Source | What It Provides | API Key Required |
|--------|-----------------|-----------------|
| yfinance | OHLCV, options chains, earnings calendar, short interest, fast_info | No |
| CFTC Public Reporting API | Weekly COT disaggregated futures data (ES, NQ) | No |

All data is free and public. If you want to add higher-quality options flow data (e.g. Unusual Whales, CBOE LiveVol, Polygon.io), store the API key in a `.env` file and load it with `python-dotenv`. The `.gitignore` already excludes `.env`.

---

## How to Run

### Setup

```bash
git clone https://github.com/Damepivot/finance-analytics-dashboard.git
cd finance-analytics-dashboard
pip install -r requirements.txt
```

### Run the live dashboard

```bash
cd dashboard
python3 app.py
# → http://localhost:5050
```

### Build a DCF model for a ticker

```bash
cd NVIDIA
python3 build_dcf.py                  # creates NVDA_DCF_Model.xlsx
python3 add_analyst_tab.py            # appends Analyst Targets tab
python3 add_buying_entries_tab.py     # appends Buying Entries tab
python3 add_technical_tab.py          # appends Key Levels tab
python3 add_volatility_tab.py         # appends IV Analysis tab
```

### Run the options signal backtest

```bash
python3 -m OPTIONS_MODEL.backtest --months 36
```

### Run the forward test (day trade logger)

```bash
# Morning (run after open):
python3 -m OPTIONS_MODEL.forward_test --scan

# End of day:
python3 -m OPTIONS_MODEL.forward_test --settle

# Performance summary:
python3 -m OPTIONS_MODEL.forward_test --stats
```

---

## Current Watchlist

| Ticker | Sector | Why It's on the List |
|--------|--------|---------------------|
| NVDA | Semiconductors | AI infrastructure backbone, data center hypergrowth |
| NFLX | Streaming | Ad-tier monetization, operating leverage inflection |
| LITE | Optical Networking | AI data center optical interconnect demand |
| HOOD | Fintech | Crypto + equities trading, options and Gold growth |
| META | Social / AI | Ad pricing power, AI monetization, capex at scale |
| GOOGL | Platform / AI | Search durability, cloud growth, undervalued sum-of-parts |
| AMZN | Platform / Cloud | AWS re-acceleration, retail margin expansion |
| NOW | Enterprise SaaS | AI workflow automation, sticky enterprise base |
| GDX | Gold Miners ETF | Macro hedge, leveraged gold exposure |
| OKLO | Nuclear / Energy | SMR long-term energy thesis |
| SMH | Semis ETF | Broad semiconductor cycle exposure |
| SPY / QQQ | Broad Market | Index-level regime and gamma context |

---

## Key Design Decisions

**Why not use a paid data API?** yfinance covers everything needed for this workflow at no cost. The tradeoff is occasional rate limits and less granular intraday data. If day trading frequency increases, swapping the data layer to Polygon.io or Alpaca would be a one-file change (`OPTIONS_MODEL/data.py`).

**Why forward-looking beta for WACC?** Historical 5-year beta includes periods of extreme price run-ups that inflate beta and overstate the discount rate. A forward-looking beta anchored to current business risk gives a more accurate cost of equity, especially for mega-cap tech with net cash positions.

**Why dual LEAP/Swing tracks?** A single score would force a tradeoff between structural and trigger signals. The split means you can be in a LEAP-quality setup that isn't ready for a swing yet (good structure, wrong timing), or vice versa (good trigger, weak structure = risky swing only).

**Why walk-forward backtest vs. simple historical win rate?** Simple win rates cherry-pick look-back windows. Walk-forward testing forces the model to evaluate signals using only data available at signal time - no lookahead bias. The 30-day option premium settlement is also more realistic than raw stock returns because you're actually trading options.
