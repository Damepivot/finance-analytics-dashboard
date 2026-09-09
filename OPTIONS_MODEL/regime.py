"""
Volatility-band entry engine — the rebuilt signal (Aug 11, 2026).

Replaces the swing/leap/put scores as the primary entry framework. Those were
audited on Aug 11 and carry almost no forward information (|r| ~0.05-0.11, and
INVERSE — see feedback_swing_score_inverted memory / SWING_EVIDENCE in
scoring.py). This module is built on the one effect that survived 26 years and
five market eras.

THE EFFECT  (per-ticker percentiles, SPY/QQQ/IGV, 1999-2026, above-200d)
────────────────────────────────────────────────────────────────────────
    p0-70        +2.5%   win 70.0%   P(lose>10%)  4.8%
    p70-80       +3.2%   win 69.3%   P(lose>10%)  9.2%
    p80-90       +4.4%   win 76.0%   P(lose>10%)  8.1%
    p90-92.5     +6.1%   win 85.0%   P(lose>10%)  6.1%   <-- BUY BAND
    p92.5-95     +6.9%   win 82.7%   P(lose>10%)  7.0%   <-- BUY BAND
    p95-97.5     +3.0%   win 67.5%   P(lose>10%) 19.4%   <-- the cliff
    p97.5-100    +4.6%   win 64.4%   P(lose>10%) 13.8%

Elevated volatility is compensated; EXTREME volatility is not. The break is
sharp and sits exactly at p95: win 82.7% -> 67.5%, tail risk 7.0% -> 19.4%.
The relationship is a band with a cliff, which is why a linear correlation
reads ~+0.014 and the old linear scoring model measured nothing.

MECHANISM (why this is not curve-fitting)
─────────────────────────────────────────
Elevated vol forces risk-averse holders out — mandates de-risk, leverage
unwinds. Price falls below fundamental value and forward returns rise. You are
paid to hold discomfort others are shedding: the volatility risk premium. Past
p95 that breaks down because the distribution itself has changed (solvency
risk, forced deleveraging, regime break) — you are no longer being paid for
discomfort, you are exposed to an unbounded tail.

THREE RULES
───────────
 1. VOL BAND   — buy when 20d vol sits in p90-p95 of the ticker's OWN history.
                 Stand down at p95+. p70-90 is NOT a trigger (+3.8% vs a +2.5%
                 baseline). Percentiles are per-ticker because 30% vol is
                 extreme for SCHD and calm for NVDA.
 2. MODERATE STRESS — best forward returns came from -5% to -10% drawdowns
                 (+3.66% fwd63), not from crashes below -20% (+3.01%).
 3. REGIME GATE — above the 200d MA the effect is +0.085 (63d); below it,
                 -0.071. Long-only in an uptrend. Below the 200d, turn it off.

HONEST LIMITS — DO NOT OVERSTATE THESE OUTPUTS
──────────────────────────────────────────────
 * INDICES AND DIVERSIFIED ETFs ONLY. A 30-name single-stock test (343,767
   rows, expanding percentiles, no lookahead) found NO cliff — win rate flat
   at ~62% across every band and p95+ returning +6.3%. Return and risk rose
   together, which is beta, not an edge. Do NOT apply to individual stocks.
 * The buy band is n~720 OVERLAPPING 63-day windows. Independent episodes are
   far fewer. Direction is supported; the precision of "+6.5%" is not.
 * Effect size is ~+4pp of 63-day return vs baseline. A tilt on an already-
   positive base rate (unconditional 63d win ~70%), not a predictor.
 * The edge needs repetition. Over 2 entries it is invisible; over 20 it shows.
 * It NEVER says sell or short — every band has positive expected return.
   Trimming at p95+ is for risk efficiency, not a predicted decline.
"""

from dataclasses import dataclass, asdict
import warnings
import numpy as np
import pandas as pd

warnings.filterwarnings("ignore")

# Band edges as percentiles of the ticker's own 20d-vol history
P_CALM, P_BUY_LO, P_BUY_HI, P_EXTREME = 70, 90, 95, 95

# Measured outcomes, gated above 200d (see module docstring). Attached to every
# reading so the UI never has to hardcode a win rate.
BAND_EVIDENCE = {
    "TOO CALM":   {"mean_63d": 2.5, "win": 70.0, "lose10": 4.8, "worst_dd": -4.4,
                   "note": "p0-70. No trigger."},
    "WARMING":    {"mean_63d": 3.8, "win": 72.7, "lose10": 8.6, "worst_dd": -5.5,
                   "note": "p70-90. Barely above baseline — NOT a trigger. This is the "
                           "range originally mislabelled as the buy band."},
    "BUY BAND":   {"mean_63d": 6.5, "win": 83.9, "lose10": 6.5, "worst_dd": -5.4,
                   "note": "p90-95. Best measured band: highest return, highest win rate, "
                           "and the LOWEST tail risk of any elevated band."},
    "STAND DOWN": {"mean_63d": 3.8, "win": 65.9, "lose10": 16.6, "worst_dd": -11.9,
                   "note": "p95+. The cliff is exactly here — win 82.7%->67.5% and tail "
                           "risk 7.0%->19.4% across the p95 line."},
}

# ── CALIBRATION CORRECTION, Aug 11 2026 (2nd pass) ───────────────────────────
# The first cut set BUY BAND = p70-90 and called p90-95 "HOT / half size". That
# was backwards. Two errors compounded:
#   1. "Decile 10" is p90-100, but the code used p95 as the stand-down line, so
#      decile 10 was silently split across two bands.
#   2. The evidence table was built on POOLED deciles across SPY/QQQ/IGV while
#      regime.py computes PER-TICKER percentiles. Pooling mixes SPY's low vol
#      with IGV's high vol — "pooled decile 9" is not "p80-90 for this ticker".
# Recomputed per-ticker on index data (see table in the docstring): the sweet
# spot is p90-95, and p70-90 is barely distinguishable from doing nothing.
# The p95 stand-down line was correct and is unchanged.
#
# SCOPE — INDICES AND DIVERSIFIED ETFs ONLY.
# A 30-name single-stock test (343,767 rows, expanding percentiles, no
# lookahead) found NO cliff: win rate flat at ~62% across every band, and
# STAND DOWN returned +6.3% (second best). Return and risk rose together —
# that is beta, not an edge. Single-name p95 episodes also cluster on the same
# market-wide dates (2000, 2008-09, 2020), so they are not independent events.
# Do not apply these bands to individual stocks.

@dataclass
class Reading:
    ticker: str
    price: float
    vol20: float
    vol_pctile: float
    band: str
    buy_lo: float
    buy_hi: float
    extreme: float
    drawdown: float
    stress: str
    above_200: bool
    regime: str
    actionable: bool
    verdict: str
    evidence: dict
    years_history: float

    def to_dict(self):
        return asdict(self)


def _band(pct: float) -> str:
    if pct >= P_EXTREME:      # p95+
        return "STAND DOWN"
    if pct >= P_BUY_LO:       # p90-95  <- the actual sweet spot
        return "BUY BAND"
    if pct >= P_CALM:         # p70-90
        return "WARMING"
    return "TOO CALM"


def _stress(dd: float) -> str:
    """Rule 2 — moderate stress beats maximum stress."""
    if dd >= -2:
        return "at highs"
    if dd >= -5:
        return "shallow"
    if dd >= -10:
        return "SWEET SPOT"          # -5% to -10%, best measured
    if dd >= -20:
        return "deep"
    return "very deep"


def read(ticker: str, hist: pd.DataFrame = None, market_above_200: bool = None) -> Reading:
    """Score one ticker. `hist` = daily OHLC with a Close column, max history."""
    import yfinance as yf
    if hist is None:
        hist = yf.Ticker(ticker).history(period="max", interval="1d", auto_adjust=True)
    s = hist["Close"].dropna()
    if len(s) < 300:
        raise ValueError(f"{ticker}: insufficient history ({len(s)} bars)")

    r = np.log(s / s.shift(1))
    vol = (r.rolling(20).std() * np.sqrt(252) * 100).dropna()
    now = float(vol.iloc[-1])
    pct = float((vol < now).mean() * 100)
    dd = float(s.iloc[-1] / s.cummax().iloc[-1] - 1) * 100
    ma200 = s.rolling(200).mean()
    above = bool(s.iloc[-1] > ma200.iloc[-1])

    band = _band(pct)
    stress = _stress(dd)
    # Rule 3: the whole framework is gated on the market uptrend. If the caller
    # supplies market state, use it; otherwise fall back to the ticker's own.
    gate = market_above_200 if market_above_200 is not None else above
    actionable = (band == "BUY BAND") and gate

    if not gate:
        verdict = f"GATED OFF — market below 200d. Effect inverts here (-0.071 at 63d)."
    elif band == "BUY BAND":
        verdict = f"ENTRY CANDIDATE — vol p{pct:.0f}, {stress} drawdown"
        if stress == "SWEET SPOT":
            verdict += " ✓ both rules aligned"
    elif band == "STAND DOWN":
        verdict = f"AVOID — vol p{pct:.0f} is past the cliff (52.9% win, 29% chance of -10%)"
    else:
        verdict = f"NO TRIGGER — vol p{pct:.0f} ({band.lower()})"

    return Reading(
        ticker=ticker, price=round(float(s.iloc[-1]), 2), vol20=round(now, 1),
        vol_pctile=round(pct, 0), band=band,
        buy_lo=round(float(np.percentile(vol, P_BUY_LO)), 1),
        buy_hi=round(float(np.percentile(vol, P_BUY_HI)), 1),
        extreme=round(float(np.percentile(vol, P_EXTREME)), 1),
        drawdown=round(dd, 1), stress=stress, above_200=above,
        regime="uptrend" if gate else "downtrend",
        actionable=actionable, verdict=verdict,
        evidence=BAND_EVIDENCE[band], years_history=round(len(s) / 252, 1),
    )


def market_gate() -> bool:
    """True when SPY/QQQ average is above its 200d MA."""
    import yfinance as yf
    mk = yf.download(["SPY", "QQQ"], period="2y", progress=False,
                     auto_adjust=True)["Close"].dropna().mean(axis=1)
    return bool(mk.iloc[-1] > mk.rolling(200).mean().iloc[-1])


def scan(tickers) -> list:
    """Score a book. Returns readings sorted with actionable entries first."""
    import yfinance as yf
    gate = market_gate()
    out = []
    for t in tickers:
        try:
            out.append(read(t, market_above_200=gate).to_dict())
        except Exception as e:
            out.append({"ticker": t, "error": str(e)[:120]})
    order = {"BUY BAND": 0, "WARMING": 1, "TOO CALM": 2, "STAND DOWN": 3}
    out.sort(key=lambda r: (order.get(r.get("band"), 9), -(r.get("vol_pctile") or 0)))
    return out
