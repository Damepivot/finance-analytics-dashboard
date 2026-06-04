"""
Scoring engine: dual independent weighted tracks for LEAP and Swing.

LEAP and Swing scores are computed from the SAME raw signals but with
different weights — because the signals that matter for a 1-year hold
are fundamentally different from those that matter for a 30-90 day trade.

Key insight:
  LEAP  → structural signals (200 MA, AMD accumulation, low IV, golden cross)
  Swing → trigger signals  (MACD cross, BOS, liquidity sweep, candles, momentum)

All TPs/stops expressed as option premium values, never stock price at expiry.
"""

import numpy as np
from datetime import datetime
from scipy.stats import norm


# ── Signal weights per track ──────────────────────────────────────────────────
#
# LEAP weights: structural signals up, momentum/trigger signals down
# Rationale: you're committing 1+ year — you need the long-term floor to hold,
# not just a near-term bounce. MACD/candles are noise over 365 days.
#
LEAP_WEIGHTS = {
    "rsi":               0.4,  # backtest: RSI adds minimal signal; slope direction matters not level
    "macd":              0.1,  # lagging — fires and reverses many times over a year; near-zero
    "ma":                1.5,  # 200 MA support = the structural floor you're anchoring to
    "momentum":          0.4,  # HH/HL not required — fine if consolidating 2-3 months
    "amd":               1.5,  # accumulation phase = ideal LEAP entry before the big move
    "sweep":             1.0,  # confirms smart money at this level
    "fvg":               1.5,  # structural imbalance as support = long-term cushion
    "bos":               1.0,  # structure break = directional conviction for multi-month hold
    "candles":           0.9,  # reversal candle at key level = LEAP entry timing signal
    "iv":                1.5,  # paying for 365d of theta — IV cost is most critical
    "earnings":          0.5,  # will go through multiple earnings cycles; less critical
    "volume":            1.0,  # institutional accumulation volume
    "range_contraction": 1.2,  # coiling before the big structural move = ideal LEAP setup
    "equal_lows":        0.6,  # liquidity pool below = structural support for long hold
    "volume_dryup":      0.8,  # sellers exhausting at a level = structural floor forming
    "gap_fill":          1.0,  # open gap below = structural support / price magnet for LEAP
    "gamma_gex":         0.8,  # dealer gamma: negative GEX amplifies bounce; wall = TP magnet
    "hv_iv_spread":      2.0,  # most critical for LEAPs — paying 365d of theta
    "momentum_12_1":     1.2,  # 12-1 momentum horizon matches LEAP hold period
    "zscore":            0.8,  # statistical support
    "pc_ratio":          0.6,  # positioning context
    "iv_term_structure": 2.0,  # contango = cheap LEAPs — most important new LEAP signal
    "vix_regime":        1.5,  # peak fear = best LEAP entry timing
    "mfi":               1.5,  # volume-weighted RSI slope — institutional flow confirmation
}

# Swing weights: near-term triggers up, lagging indicators down.
# vol_dryup: backtest winner (+4pp win rate, +1% avg return vs base). Sellers exhausted = reversal NOW.
# equal_lows: hurts swing (adds too many diluted signals) — annotate on chart but don't score.
SWING_WEIGHTS = {
    "rsi":               0.5,  # backtest: RSI config is noise (all 6 variants ±0.7pp); reduced from 1.5
    "macd":              0.3,  # lagging — backtest shows -2.8pp win rate when fired; nearly zero weight
    "ma":                0.7,  # can swing from 50 MA
    "momentum":          1.5,  # HH/HL = move is already building
    "amd":               0.6,  # want Manipulation phase, not Accumulation
    "sweep":             1.5,  # stop hunt happened → reversal imminent
    "fvg":               1.0,  # standard
    "bos":               2.0,  # structure broke = directional catalyst
    "candles":           2.0,  # reversal candle at support = exactly what you need
    "iv":                1.0,  # standard
    "earnings":          1.5,  # hard constraint — must exit before IV crush
    "volume":            2.0,  # institutional volume surge = the move is real
    "range_contraction": 1.8,  # tight coil before swing trigger
    "volume_dryup":      2.0,  # sellers exhausted = reversal imminent; backtest-validated
    "gap_fill":          1.2,  # price at open gap support = high-probability bounce zone
    "gamma_gex":         1.5,  # negative GEX → move amplifies; gamma wall confirms TP target
    "hv_iv_spread":      1.5,  # cheap options vs realized vol — key for options entry
    "momentum_12_1":     1.0,  # Jegadeesh-Titman momentum factor
    "zscore":            1.2,  # statistical oversold, non-redundant with RSI
    "pc_ratio":          0.8,  # contrarian P/C positioning signal
    "iv_term_structure": 0.8,  # term structure less critical for 30d swings
    "vix_regime":        1.0,  # VIX inversion = peak fear = favorable entry
    "mfi":               1.8,  # volume-weighted RSI slope — more predictive than RSI level
}

# Raw signal maximums — used to compute LEAP_MAX / SWING_MAX
# New signals (equal_lows, volume_dryup, unusual_oi) are computed but weights are 0 until
# the comparison backtest determines which combinations are worth keeping.
_RAW_MAXES = {
    "rsi": 6, "macd": 3, "ma": 7, "momentum": 2, "amd": 7,
    "sweep": 5, "fvg": 3, "bos": 6, "candles": 8, "iv": 4,
    "earnings": 2, "volume": 2, "range_contraction": 3,
    "equal_lows": 3, "volume_dryup": 3, "unusual_oi": 3,
    "gap_fill": 4, "gamma_gex": 4,
    "hv_iv_spread":      3,
    "momentum_12_1":     2,
    "zscore":            3,
    "pc_ratio":          2,
    "iv_term_structure": 3,
    "vix_regime":        2,
    "mfi":               5,
}

LEAP_MAX  = sum(v * LEAP_WEIGHTS.get(k, 0)  for k, v in _RAW_MAXES.items())
SWING_MAX = sum(v * SWING_WEIGHTS.get(k, 0) for k, v in _RAW_MAXES.items())

# ── Score bands (sensitivity-calibrated) ─────────────────────────────────────
#
# Three zones per track — not a linear scale. Higher is NOT always better.
#
#  PRIME    = sweet spot. Signals aligning, move ANTICIPATED not yet confirmed.
#             Sensitivity peak: score 21–30 (swing), 16–22 (leap).
#
#  BUILDING = signals accumulating. Watch list — not enough confluence yet.
#
#  EXTENDED = every indicator already fired. Move likely played out. Chasing.
#             Sensitivity collapse: score > 33 (swing), > 22 (leap) → sub-25% win.
#
#  NO SETUP = insufficient confluence. Wait.
#
# Backtest scores run ~10–15% lower than live (IV/earnings excluded).
# Bands defined as % of SWING_MAX / LEAP_MAX so they auto-scale with weight changes.
#
SWING_PRIME_LOW  = SWING_MAX * 0.27   # floor of buy zone      (~24 post-gap)
SWING_PRIME_HIGH = SWING_MAX * 0.376  # ceiling of buy zone    (~33 post-gap) — backtest: 33+ degrades
SWING_BUILDING   = SWING_MAX * 0.19   # floor of building zone (~15 in backtest)

LEAP_PRIME_LOW   = LEAP_MAX  * 0.27   # floor of prime zone    (~17 in backtest)
LEAP_PRIME_HIGH  = LEAP_MAX  * 0.38   # ceiling — above = extended (~24 in backtest)
LEAP_BUILDING    = LEAP_MAX  * 0.20   # floor of building zone (~13 in backtest)


# ── Day trading weights ───────────────────────────────────────────────────────
#
# Day trade signals: momentum-first, reversal-last.
# Every signal looks for a move IN PROGRESS, not a setup waiting to trigger.
# ORB and VWAP dominate — these are the two highest-probability intraday signals.
#
DAYTRADING_WEIGHTS = {
    "orb":          3.0,   # opening range breakout = directional bias confirmed
    "vwap":         2.5,   # above/reclaimed VWAP = institutional bias confirmed
    "volume_surge": 2.0,   # institutional participation = move is real
    "rel_strength": 2.0,   # outperforming market = money rotating in
    "intraday_mom": 1.5,   # consecutive bullish candles + RSI
    "gap":          1.5,   # gap up = pre-market institutional positioning
    "premarket":    1.0,   # opened above prev high, holding near HOD
    "judas_swing":     2.5,   # ICT Judas Swing: PM sweep + recovery = high-conviction AMD entry
    "intraday_candle": 2.0,   # 5-min bullish reversal candle at VWAP/ORB = timing confirmation
    "gap_fill_intra":  2.0,   # gap down filling up = reversal confirmed | gap up holding = continuation
    "gamma_gex":       2.0,   # negative GEX = volatile day, moves follow through; wall = intraday TP
    "intraday_mfi":    2.5,   # volume-weighted RSI slope at VWAP/ORB — most predictive intraday signal
}

_DAYTRADING_RAW_MAXES = {
    "orb": 5, "vwap": 4, "volume_surge": 3,
    "rel_strength": 3, "intraday_mom": 3, "gap": 3, "premarket": 3,
    "judas_swing": 5, "intraday_candle": 5, "gap_fill_intra": 4, "gamma_gex": 4,
    "intraday_mfi": 5,
}

DAYTRADING_MAX = sum(v * DAYTRADING_WEIGHTS.get(k, 0) for k, v in _DAYTRADING_RAW_MAXES.items())

DAYTRADE_PRIME_LOW  = DAYTRADING_MAX * 0.38   # floor of prime zone
DAYTRADE_PRIME_HIGH = DAYTRADING_MAX * 0.65   # ceiling — above = extended (all signals firing late)
DAYTRADE_WATCH      = DAYTRADING_MAX * 0.22   # watch zone floor


# ── Put (bearish) weights ─────────────────────────────────────────────────────
#
# Swing Put: same logic as Swing Call but mapped to bearish signal keys.
# No LEAP puts — these are long-term bull positions, bearish conviction is swing only.
#
PUT_SWING_WEIGHTS = {
    "rsi_bear":    1.5,   # overbought = selling pressure should arrive
    "macd_bear":   0.8,   # bearish crossover — lagging, half weight
    "ma_bear":     0.7,   # below MAs — structural context, not trigger
    "mom_bear":    1.5,   # lower highs + lower lows = trend confirmed
    "bsl_sweep":   1.5,   # stop hunt above equal highs → distribution
    "bearish_fvg": 1.0,   # overhead FVG = resistance magnet
    "bearish_bos": 2.0,   # break of structure to downside = directional catalyst
    "bear_candles":2.0,   # bearish reversal candle at resistance = ideal entry timing
    "vol_bear":    2.0,   # institutional volume on bearish candle = real distribution
    "iv":          1.0,   # low IV = cheap puts
    "earnings":    1.5,   # avoid earnings IV crush
    "range_contraction": 1.8,  # coil before breakdown
    "gap_below":   1.5,   # open gap below = strong downside price magnet
    "gamma_gex":   1.5,   # negative GEX amplifies breakdown; gamma wall = resistance cap
}

_PUT_SWING_RAW_MAXES = {
    "rsi_bear": 6, "macd_bear": 3, "ma_bear": 7, "mom_bear": 2,
    "bsl_sweep": 5, "bearish_fvg": 3, "bearish_bos": 6, "bear_candles": 8,
    "vol_bear": 2, "iv": 4, "earnings": 2, "range_contraction": 3,
    "gap_below": 5, "gamma_gex": 4,
}

PUT_SWING_MAX = sum(v * PUT_SWING_WEIGHTS.get(k, 0) for k, v in _PUT_SWING_RAW_MAXES.items())

PUT_SWING_PRIME_LOW  = PUT_SWING_MAX * 0.27
PUT_SWING_PRIME_HIGH = PUT_SWING_MAX * 0.40
PUT_SWING_BUILDING   = PUT_SWING_MAX * 0.19

# Put day trade weights — mirror of bullish DAYTRADING_WEIGHTS
PUT_DAYTRADING_WEIGHTS = {
    "orb_breakdown":  3.0,
    "vwap_below":     2.5,
    "vol_bear":       2.0,
    "rel_weakness":   2.0,
    "bear_mom":       1.5,
    "gap_down":       1.5,
    "premarket_weak": 1.0,
    "gap_fill_intra": 2.0,  # gap up filling down = fade confirmed | gap down holding = continuation
    "gamma_gex":      2.0,  # negative GEX = volatile day; gamma wall overhead = bearish cap
    "intraday_mfi":   2.5,  # MFI rolling over from overbought at VWAP = distribution signal
}

_PUT_DAYTRADING_RAW_MAXES = {
    "orb_breakdown": 5, "vwap_below": 4, "vol_bear": 3,
    "rel_weakness": 3, "bear_mom": 3, "gap_down": 3, "premarket_weak": 3,
    "gap_fill_intra": 4, "gamma_gex": 4, "intraday_mfi": 5,
}

PUT_DAYTRADING_MAX = sum(v * PUT_DAYTRADING_WEIGHTS.get(k, 0) for k, v in _PUT_DAYTRADING_RAW_MAXES.items())

PUT_DAYTRADE_PRIME_LOW  = PUT_DAYTRADING_MAX * 0.38
PUT_DAYTRADE_PRIME_HIGH = PUT_DAYTRADING_MAX * 0.65
PUT_DAYTRADE_WATCH      = PUT_DAYTRADING_MAX * 0.22


# ── Black-Scholes inline ──────────────────────────────────────────────────────

def _bs_price(S, K, T, r, sigma, option_type="call"):
    if T <= 0 or sigma <= 0 or S <= 0 or K <= 0:
        return round(max(0, S - K) if option_type == "call" else max(0, K - S), 2)
    d1 = (np.log(S / K) + (r + 0.5 * sigma ** 2) * T) / (sigma * np.sqrt(T))
    d2 = d1 - sigma * np.sqrt(T)
    if option_type == "call":
        p = S * norm.cdf(d1) - K * np.exp(-r * T) * norm.cdf(d2)
    else:
        p = K * np.exp(-r * T) * norm.cdf(-d2) - S * norm.cdf(-d1)
    return round(float(p), 2)


# ── Options context scoring ───────────────────────────────────────────────────

def score_iv(options_data: dict) -> dict:
    iv_rank = options_data.get("iv_rank")
    iv_current = options_data.get("iv_current")
    if iv_rank is None:
        return {"score": 0, "iv_rank": None, "iv_current": iv_current,
                "note": "IV data unavailable"}
    if iv_rank < 25:
        return {"score": 4, "iv_rank": iv_rank, "iv_current": iv_current,
                "note": f"IV Rank {iv_rank:.0f}% — Low (cheap options)"}
    if iv_rank < 40:
        return {"score": 2, "iv_rank": iv_rank, "iv_current": iv_current,
                "note": f"IV Rank {iv_rank:.0f}% — Below average"}
    if iv_rank < 60:
        return {"score": 0, "iv_rank": iv_rank, "iv_current": iv_current,
                "note": f"IV Rank {iv_rank:.0f}% — Moderate"}
    return {"score": -2, "iv_rank": iv_rank, "iv_current": iv_current,
            "note": f"IV Rank {iv_rank:.0f}% — High (expensive — avoid buying)"}


def score_earnings(earnings_data: dict) -> dict:
    days = earnings_data.get("days_until", 999)
    date_str = earnings_data.get("date", "Unknown")
    if days > 60:
        return {"score": 2, "days_until": days, "date": date_str,
                "note": f"Earnings {days}d away ({date_str}) — safe window"}
    if days > 30:
        return {"score": 1, "days_until": days, "date": date_str,
                "note": f"Earnings {days}d away — monitor"}
    if days > 0:
        return {"score": -2, "days_until": days, "date": date_str,
                "note": f"CAUTION: Earnings in {days} days — IV crush risk"}
    return {"score": 0, "days_until": days, "date": date_str,
            "note": "Earnings date unknown"}


def score_unusual_oi(options_data: dict, price: float) -> dict:
    """
    Unusual OTM call OI: disproportionate call OI at strikes 5-20% above current price
    = institutional upside positioning before the move. Live-only — no historical OI data.
    """
    calls = options_data.get("calls")
    if calls is None or calls.empty or price <= 0:
        return {"score": 0, "note": "No options chain data", "otm_oi_pct": None}

    try:
        total_oi = calls["openInterest"].sum()
        if total_oi == 0:
            return {"score": 0, "note": "No open interest data", "otm_oi_pct": None}

        # OTM calls: strike 5-20% above current price
        otm = calls[(calls["strike"] > price * 1.05) & (calls["strike"] <= price * 1.20)]
        otm_oi = otm["openInterest"].sum()
        otm_pct = otm_oi / total_oi * 100

        if otm_pct >= 50:
            return {"score": 3, "otm_oi_pct": round(otm_pct, 1),
                    "note": f"Very unusual OTM call OI ({otm_pct:.0f}% of chain) — heavy upside positioning"}
        if otm_pct >= 35:
            return {"score": 2, "otm_oi_pct": round(otm_pct, 1),
                    "note": f"Elevated OTM call OI ({otm_pct:.0f}%) — institutional bullish bias"}
        if otm_pct >= 25:
            return {"score": 1, "otm_oi_pct": round(otm_pct, 1),
                    "note": f"Slightly elevated OTM call OI ({otm_pct:.0f}%)"}
        return {"score": 0, "otm_oi_pct": round(otm_pct, 1),
                "note": f"Normal OTM call OI distribution ({otm_pct:.0f}%)"}
    except Exception:
        return {"score": 0, "note": "OI calculation error", "otm_oi_pct": None}


def score_volume(df) -> dict:
    current = float(df["Volume"].iloc[-1])
    avg = float(df["Volume"].iloc[-20:].mean())
    ratio = current / avg if avg > 0 else 1.0
    bullish = float(df["Close"].iloc[-1]) > float(df["Open"].iloc[-1])
    if ratio >= 1.5 and bullish:
        return {"score": 2, "ratio": round(ratio, 2),
                "note": f"Volume {ratio:.1f}× avg — confirms bullish move"}
    if ratio >= 1.2 and bullish:
        return {"score": 1, "ratio": round(ratio, 2),
                "note": f"Volume {ratio:.1f}× avg — above average"}
    return {"score": 0, "ratio": round(ratio, 2),
            "note": f"Volume {ratio:.1f}× avg"}


# ── Weighted score calculators ────────────────────────────────────────────────

def _weighted(raw: dict, weights: dict) -> float:
    """Apply weight dict to raw signal scores. Iterates weights so new signals auto-include."""
    return sum(raw.get(k, 0) * w for k, w in weights.items())


# ── Expiry picker ─────────────────────────────────────────────────────────────

def _pick_expiry(expirations: list, min_days: int, max_days: int) -> str:
    for exp in expirations:
        try:
            d = (datetime.strptime(exp[:10], "%Y-%m-%d") - datetime.now()).days
            if min_days <= d <= max_days:
                return exp[:10]
        except Exception:
            pass
    return f"~{min_days}–{max_days}d out"


# ── Verdict builder ───────────────────────────────────────────────────────────

def build_verdicts(ticker: str, price: float,
                   raw_scores: dict,
                   smc: dict, options_data: dict, earnings_data: dict,
                   iv_scored: dict, regime: dict = None) -> dict:
    """
    Compute LEAP score and Swing score independently via separate weight tracks.
    Both verdicts always returned.
    """
    iv_rank     = iv_scored.get("iv_rank") or 50
    days_to_earn = earnings_data.get("days_until", 999)
    expirations  = options_data.get("expirations", [])
    iv_sigma     = (iv_scored.get("iv_current") or 30) / 100
    regime       = regime or {}

    # Compute weighted track scores
    leap_raw  = _weighted(raw_scores, LEAP_WEIGHTS)
    swing_raw = _weighted(raw_scores, SWING_WEIGHTS)

    leap_score  = leap_raw  + regime.get("leap_adj", 0)
    swing_score = swing_raw + regime.get("swing_adj", 0)

    # Hard gates (not just weight — these are disqualifying conditions)
    iv_ok_leap   = iv_rank < 40
    earnings_ok_swing = days_to_earn > 21
    has_smc_signal  = any(v.get("score", 0) > 0 for v in smc.values())
    has_bos_sweep   = (smc.get("bos", {}).get("score", 0) > 0 or
                       smc.get("liquidity_sweep", {}).get("score", 0) > 0)
    resistance  = smc.get("bos", {}).get("resistance_target") or round(price * 1.07, 2)

    # Premium estimates
    atm_strike      = round(price / 5) * 5
    deep_itm_strike = round(price * 0.80 / 5) * 5
    swing_strike    = round((price * 1.02) / 5) * 5
    leap_expiry     = _pick_expiry(expirations, 270, 550)
    swing_expiry    = _pick_expiry(expirations, 25, 75)
    leap_atm_prem   = _bs_price(price, atm_strike,   365/365, 0.053, iv_sigma)
    leap_ditm_prem  = _bs_price(price, deep_itm_strike, 365/365, 0.053, iv_sigma)
    swing_prem      = _bs_price(price, swing_strike,  45/365,  0.053, iv_sigma)

    regime_label  = regime.get("label", "")
    regime_detail = regime.get("detail", "")

    def _score_pct(s, m):
        return f"{s:.1f} / {m:.0f} ({s/m*100:.0f}%)"

    # ── LEAP verdict ──────────────────────────────────────────────────────────
    if leap_score > LEAP_PRIME_HIGH:
        # Every structural signal confirmed simultaneously — likely extended
        leap_verdict = "EXTENDED"
        leap_color   = "orange"
        leap_detail  = {
            "verdict":    "EXTENDED — All Signals Confirmed",
            "label":      "Passive Wealth Vehicle (80% bucket) — reduce size",
            "score_pct":  _score_pct(leap_score, LEAP_MAX),
            "strike_atm": f"${atm_strike} ATM (~${leap_atm_prem:.2f} premium)",
            "expiry":     leap_expiry,
            "tp1":  f"Sell 50% when premium reaches ${round(leap_atm_prem*2,2):.2f} (2×)",
            "stop": f"Close if premium falls to ${round(leap_atm_prem*0.60,2):.2f} (−40%)",
            "note": ("All structural signals fired. Entry window may have passed. "
                     "Consider waiting for a 3–5 day pullback before entering. "
                     "If entering now, reduce to half size." +
                     (" IV high — doubly cautious." if not iv_ok_leap else "")),
        }
    elif leap_score >= LEAP_PRIME_LOW and iv_ok_leap and has_smc_signal:
        leap_verdict = "PRIME LEAP"
        leap_color   = "green"
        leap_detail  = {
            "verdict":     "PRIME LEAP — Optimal Entry Window",
            "label":       "Passive Wealth Vehicle (80% bucket)",
            "score_pct":   _score_pct(leap_score, LEAP_MAX),
            "strike_atm":  f"${atm_strike} ATM (~${leap_atm_prem:.2f} premium)",
            "strike_ditm": (f"${deep_itm_strike} Deep ITM — Pelosi Method "
                            f"(~${leap_ditm_prem:.2f}, acts like leveraged stock)"),
            "expiry":      leap_expiry,
            "tp1":  f"Sell 50% when premium reaches ${round(leap_atm_prem*2,2):.2f} (2×)",
            "tp2":  f"Sell rest at ${round(leap_atm_prem*3,2):.2f} (3×)",
            "stop": f"Close if premium falls to ${round(leap_atm_prem*0.60,2):.2f} (−40%)",
            "note": "Signals aligning — move anticipated, not fully confirmed. Best premium entry.",
        }
    elif leap_score >= LEAP_BUILDING:
        leap_verdict = "BUILDING"
        leap_color   = "yellow"
        if iv_rank >= 55:
            iv_warn = f" ⚠ IV Rank {iv_rank:.0f}% — options expensive, do NOT enter yet. Wait for IV flush before buying."
        elif not iv_ok_leap:
            iv_warn = f" IV Rank {iv_rank:.0f}% — elevated. Entry possible but premium is rich."
        else:
            iv_warn = ""
        leap_detail  = {
            "verdict":    "BUILDING — Watch List",
            "label":      "Passive Wealth Vehicle (80% bucket) — not yet",
            "score_pct":  _score_pct(leap_score, LEAP_MAX),
            "strike_atm": f"${atm_strike} ATM (~${leap_atm_prem:.2f} est. premium)",
            "expiry":     leap_expiry,
            "note": ("Structural signals accumulating. Add to watchlist. "
                     "Wait for 200 MA test + accumulation confirmation." + iv_warn),
        }
    else:
        leap_verdict = "NO SETUP"
        leap_color   = "grey"
        leap_detail  = {
            "verdict":   "NO SETUP",
            "score_pct": _score_pct(leap_score, LEAP_MAX),
            "note": "Insufficient structural confluence. Wait.",
        }

    # ── Swing verdict ─────────────────────────────────────────────────────────
    # Buy zone: score 23–28 (backtest: 76.8% +50% touch at 30d, 79.4% at 90d)
    # Above 28: win rate degrades — every signal fired, move likely started
    if swing_score > SWING_PRIME_HIGH:
        swing_verdict = "EXTENDED"
        swing_color   = "orange"
        swing_detail  = {
            "verdict":     "EXTENDED — Past the Buy Zone",
            "label":       "Active Income Play (20% bucket) — wait or reduce size",
            "score_pct":   _score_pct(swing_score, SWING_MAX),
            "strike":      f"${atm_strike} ATM",
            "expiry":      swing_expiry,
            "premium_est": f"~${swing_prem:.2f}",
            "stop": f"If entering: close if premium falls to ${round(swing_prem*0.50,2):.2f} (−50%, tighter stop)",
            "earnings_warning": (f"Earnings in {days_to_earn}d — sell before." if days_to_earn < 60 else None),
            "note": ("Score above buy zone (>28). Backtest: win rate drops when all signals confirm "
                     "simultaneously — the move has already started. Wait for a 1–3 bar pullback "
                     "before entering, or skip. Half size if you do enter."),
        }
    elif swing_score >= SWING_PRIME_LOW and earnings_ok_swing:
        # Candle gate: backtest shows +13.3pp win rate when a reversal candle is present.
        # No candle = 61% win rate (treated as unconfirmed). Candle = 75% win rate.
        candle_confirmed = raw_scores.get("candles", 0) > 0
        if candle_confirmed:
            swing_verdict = "PRIME SWING"
            swing_color   = "green"
            candle_note   = "Reversal candle confirmed — 75% historical win rate at this score."
        else:
            swing_verdict = "PRIME SWING"
            swing_color   = "yellow"   # amber — in zone but unconfirmed
            candle_note   = "⚠️ No reversal candle yet — 61% win rate without one. Wait for candle confirmation before entering."
        swing_detail  = {
            "verdict":       f"PRIME SWING — Buy Zone (Score 23–28){'' if candle_confirmed else ' · Unconfirmed'}",
            "label":         "Active Income Play (20% bucket)",
            "score_pct":     _score_pct(swing_score, SWING_MAX),
            "candle_status": "✓ Candle confirmed" if candle_confirmed else "⚠️ No candle",
            "strike":        f"${swing_strike} (slight OTM) or ${atm_strike} ATM",
            "expiry":        swing_expiry,
            "premium_est":   f"~${swing_prem:.2f}",
            "tp1":  f"Sell 50% when premium reaches ${round(swing_prem*2,2):.2f} (near ${resistance:.2f})",
            "tp2":  f"Sell rest if premium hits ${round(swing_prem*3,2):.2f}",
            "stop": f"Close if premium falls to ${round(swing_prem*0.60,2):.2f} (−40%)",
            "earnings_warning": (f"Sell before earnings ({days_to_earn}d away)"
                                 if days_to_earn < 60 else None),
            "note": candle_note,
        }
        # Annotate gamma wall as TP target if available and above price
        _gwall = raw_scores.get("_gamma_wall_price")
        if _gwall and _gwall > price:
            swing_detail["gamma_wall_note"] = f"Gamma wall ${_gwall:.2f} — natural TP / dealer resistance zone"
    elif swing_score >= SWING_BUILDING:
        swing_verdict = "BUILDING"
        swing_color   = "yellow"
        swing_detail  = {
            "verdict":     "BUILDING — Watch List",
            "label":       "Active Income Play (20% bucket) — not yet",
            "score_pct":   _score_pct(swing_score, SWING_MAX),
            "strike":      f"${atm_strike} ATM",
            "expiry":      _pick_expiry(expirations, 40, 90),
            "premium_est": f"~${swing_prem:.2f}",
            "tp1":  "Sell 50% when premium doubles",
            "stop": f"Close if premium falls −35% (${round(swing_prem*0.65,2):.2f})",
            "note": ("Earnings too soon — wait for next cycle." if not earnings_ok_swing
                     else "Signals accumulating but not in sweet spot yet. Watch — enter when score climbs."),
        }
    else:
        swing_verdict = "NO SETUP"
        swing_color   = "grey"
        swing_detail  = {
            "verdict":   "NO SETUP",
            "score_pct": _score_pct(swing_score, SWING_MAX),
            "note": "Insufficient confluence. Wait for RSI to approach oversold + range contraction.",
        }

    return {
        "leap_verdict": leap_verdict,
        "leap_color":   leap_color,
        "leap":         leap_detail,
        "leap_score":   round(leap_score, 1),
        "leap_max":     round(LEAP_MAX, 0),
        "swing_verdict": swing_verdict,
        "swing_color":   swing_color,
        "swing":         swing_detail,
        "swing_score":   round(swing_score, 1),
        "swing_max":     round(SWING_MAX, 0),
        "market_context": {
            "label":     regime_label,
            "detail":    regime_detail,
            "score_adj": regime.get("score_adj", 0),
        },
    }


# ── Day trade verdict builder ─────────────────────────────────────────────────

def build_daytrade_verdict(ticker: str, price: float,
                            raw_scores: dict, signals: dict,
                            regime: dict = None) -> dict:  # noqa: ARG001 — regime intentionally unused
    """
    Three-tier day trade verdict from intraday momentum signals.
    PRIME DAY TRADE  — optimal entry, momentum confirmed, join the move
    WATCH            — signals building but not enough confluence yet
    NO SETUP         — wait, no clear intraday direction
    """
    score       = sum(raw_scores.get(k, 0) * w for k, w in DAYTRADING_WEIGHTS.items())

    orb_sig   = signals.get("orb", {})
    vwap_sig  = signals.get("vwap", {})
    vol_sig   = signals.get("volume", {})
    rs_sig    = signals.get("rel_strength", {})
    js_sig    = signals.get("judas_swing", {})

    orb_broke    = raw_scores.get("orb", 0) >= 3
    vwap_above   = raw_scores.get("vwap", 0) >= 2
    vol_surging  = raw_scores.get("volume_surge", 0) >= 1
    judas_active = raw_scores.get("judas_swing", 0) >= 3

    def _pct(s, m):
        return f"{s:.1f} / {m:.0f} ({s/m*100:.0f}%)"

    if score > DAYTRADE_PRIME_HIGH:
        verdict = "EXTENDED"
        color   = "orange"
        detail  = {
            "verdict":  "EXTENDED — All Signals Fired",
            "note":     "ORB, VWAP, volume, RS all confirmed simultaneously. "
                        "The optimal entry was earlier. Consider waiting for a 2–3 bar pullback "
                        "to VWAP before entering. If you enter, half size only.",
            "score_pct": _pct(score, DAYTRADING_MAX),
        }
    elif score >= DAYTRADE_PRIME_LOW and (orb_broke or judas_active) and vwap_above:
        verdict = "PRIME DAY TRADE"
        color   = "green"
        stop_pct = 0.5
        tp1_pct  = 1.0
        tp2_pct  = 2.0
        entry_note = ("Judas Swing + VWAP aligned — AMD entry confirmed." if judas_active and not orb_broke
                      else "Judas Swing + ORB + VWAP aligned — highest conviction AMD setup." if judas_active and orb_broke
                      else "ORB + VWAP + momentum aligned. Entry window is NOW.")
        js_stop = js_sig.get("pm_low")
        stop_note = (f"${price * (1 - stop_pct/100):.2f} (−{stop_pct}% intraday) "
                     f"or below PM low ${js_stop:.2f} — whichever is tighter" if js_stop else
                     f"${price * (1 - stop_pct/100):.2f} (−{stop_pct}% below entry)")
        detail  = {
            "verdict":     "PRIME DAY TRADE — Join the Move",
            "score_pct":   _pct(score, DAYTRADING_MAX),
            "entry":       f"Market / limit near ${price:.2f} (current)",
            "stop":        stop_note,
            "tp1":         f"${price * (1 + tp1_pct/100):.2f} (+{tp1_pct}%) — sell 50%",
            "tp2":         f"${price * (1 + tp2_pct/100):.2f} (+{tp2_pct}%) — sell rest or trail stop",
            "orb":         orb_sig.get("note", ""),
            "vwap":        vwap_sig.get("note", ""),
            "volume":      vol_sig.get("note", ""),
            "rs":          rs_sig.get("note", ""),
            "judas_swing":     js_sig.get("note", ""),
            "intraday_candle": signals.get("intraday_candle", {}).get("note", ""),
            "note":            entry_note,
            "option":      f"0–1 DTE call or weekly expiry. ATM or 1 strike OTM at ${round(price/5)*5:.0f}.",
        }
    elif score >= DAYTRADE_WATCH:
        verdict = "DAY TRADE WATCH"
        color   = "yellow"
        js_watch_note = (" Judas Swing detected — wait for VWAP reclaim to confirm." if judas_active and not vwap_above
                         else "")
        detail  = {
            "verdict":   "DAY TRADE WATCH — Building Momentum",
            "score_pct": _pct(score, DAYTRADING_MAX),
            "note":      ("ORB not yet broken — wait for the range break." if not orb_broke and not judas_active
                          else "VWAP not reclaimed — wait for price to cross and hold above VWAP."
                          if not vwap_above
                          else "Signals accumulating. Need VWAP + volume to align.") + js_watch_note,
            "orb":         orb_sig.get("note", ""),
            "vwap":        vwap_sig.get("note", ""),
            "judas_swing": js_sig.get("note", ""),
        }
    else:
        verdict = "NO SETUP"
        color   = "grey"
        detail  = {
            "verdict":   "NO SETUP",
            "score_pct": _pct(score, DAYTRADING_MAX),
            "note":      "Insufficient intraday momentum. No ORB breakout or VWAP alignment.",
        }

    return {
        "daytrade_verdict": verdict,
        "daytrade_color":   color,
        "daytrade":         detail,
        "daytrade_score":   round(score, 1),
        "daytrade_max":     round(DAYTRADING_MAX, 0),
    }


# ── Bearish verdict builders ──────────────────────────────────────────────────

def build_swing_put_verdict(ticker: str, price: float,
                             raw_bear: dict, bear_signals: dict,
                             options_data: dict, earnings_data: dict,
                             regime: dict = None) -> dict:
    """
    Swing Put verdict (30–90 day put). No LEAP puts.
    PRIME PUT SWING / BUILDING / EXTENDED / NO SETUP
    """
    iv_sig      = score_iv(options_data)
    ear_sig     = score_earnings(earnings_data)
    expirations = options_data.get("expirations", [])
    regime      = regime or {}

    raw_with_ctx = dict(raw_bear)
    raw_with_ctx["iv"]       = iv_sig["score"]
    raw_with_ctx["earnings"] = ear_sig["score"]
    raw_with_ctx["range_contraction"] = raw_bear.get("range_contraction", 0)

    score     = _weighted(raw_with_ctx, PUT_SWING_WEIGHTS)
    score    += regime.get("swing_adj", 0) * -0.5   # bullish regime penalises puts
    score     = max(0, score)

    bos_broke    = raw_bear.get("bearish_bos", 0) >= 4
    bsl_swept    = raw_bear.get("bsl_sweep",   0) >= 2
    has_trigger  = bos_broke or bsl_swept

    def _pct(s, m):
        return f"{s:.1f} / {m:.0f} ({s/m*100:.0f}%)"

    bos_sig = bear_signals.get("bos", {})
    vwap_sig = bear_signals.get("vwap", {})

    stop_pct = 6.0
    tp1_pct  = 12.0
    tp2_pct  = 25.0

    if score > PUT_SWING_PRIME_HIGH:
        verdict, color = "EXTENDED", "orange"
        detail = {
            "verdict":  "EXTENDED — All Bearish Signals Fired",
            "note":     "Every bearish signal already confirmed. The distribution move may "
                        "have already played out. Wait for a relief rally / retest before entry.",
            "score_pct": _pct(score, PUT_SWING_MAX),
        }
    elif score >= PUT_SWING_PRIME_LOW and has_trigger:
        verdict, color = "PRIME PUT SWING", "green"
        expiry_date = _pick_expiry(expirations, 30, 75)
        detail = {
            "verdict":   "PRIME PUT SWING — Distribution Confirmed",
            "score_pct": _pct(score, PUT_SWING_MAX),
            "expiry":    expiry_date,
            "strike":    f"ATM or 1 strike OTM put near ${round(price/5)*5:.0f}",
            "entry":     f"Current ${price:.2f} — enter on next rally / VWAP rejection",
            "stop":      f"Premium −{stop_pct:.0f}% of entry premium (strict put stop)",
            "tp1":       f"Premium +{tp1_pct:.0f}% — sell 50%",
            "tp2":       f"Premium +{tp2_pct:.0f}% — sell rest or trail",
            "bos":       bos_sig.get("note", ""),
            "note":      "Bearish BOS or BSL sweep confirmed. Sell into strength.",
            "iv":        iv_sig.get("note", ""),
            "earnings":  ear_sig.get("note", ""),
        }
    elif score >= PUT_SWING_BUILDING:
        verdict, color = "BUILDING PUT SETUP", "yellow"
        detail = {
            "verdict":   "BUILDING PUT SETUP — Watch List",
            "score_pct": _pct(score, PUT_SWING_MAX),
            "note":      ("Bearish BOS not yet confirmed — wait for close below swing low."
                          if not bos_broke else
                          "BSL sweep not yet detected — need equal highs taken out."
                          if not bsl_swept else
                          "Signals accumulating. Need BOS or BSL sweep to confirm."),
            "bos":   bos_sig.get("note", ""),
            "iv":    iv_sig.get("note", ""),
        }
    else:
        verdict, color = "NO PUT SETUP", "grey"
        detail = {
            "verdict":   "NO PUT SETUP",
            "score_pct": _pct(score, PUT_SWING_MAX),
            "note":      "Insufficient bearish confluence. Stock may still be in uptrend.",
        }

    # Hard gate: PRIME PUT requires non-bullish regime
    # Backtest: puts in bull regimes win only 50% of the time
    regime_combined = regime.get("combined", regime.get("label", ""))
    if regime_combined == "bullish" and "PRIME" in verdict:
        verdict = verdict.replace("PRIME PUT SWING", "BUILDING PUT SETUP")
        color   = "yellow"

    return {
        "put_swing_verdict": verdict,
        "put_swing_color":   color,
        "put_swing":         detail,
        "put_swing_score":   round(score, 1),
        "put_swing_max":     round(PUT_SWING_MAX, 0),
    }


def build_put_daytrade_verdict(ticker: str, price: float,
                                raw_scores: dict, signals: dict) -> dict:
    """
    Put Day Trade verdict from bearish intraday signals.
    PRIME PUT DAY TRADE / PUT WATCH / NO SETUP
    """
    score = sum(raw_scores.get(k, 0) * w for k, w in PUT_DAYTRADING_WEIGHTS.items())

    orb_broke   = raw_scores.get("orb_breakdown", 0) >= 3
    vwap_below  = raw_scores.get("vwap_below",    0) >= 2

    orb_sig  = signals.get("orb", {})
    vwap_sig = signals.get("vwap", {})
    vol_sig  = signals.get("volume", {})
    rw_sig   = signals.get("rel_weakness", {})

    def _pct(s, m):
        return f"{s:.1f} / {m:.0f} ({s/m*100:.0f}%)"

    if score > PUT_DAYTRADE_PRIME_HIGH:
        verdict, color = "EXTENDED", "orange"
        detail = {
            "verdict":   "EXTENDED — All Bearish Signals Fired",
            "note":      "Optimal put entry was earlier. Wait for a brief bounce to VWAP rejection.",
            "score_pct": _pct(score, PUT_DAYTRADING_MAX),
        }
    elif score >= PUT_DAYTRADE_PRIME_LOW and orb_broke and vwap_below:
        verdict, color = "PRIME PUT DAY TRADE", "green"
        stop_pct = 0.5
        tp1_pct  = 1.0
        tp2_pct  = 2.0
        detail = {
            "verdict":   "PRIME PUT DAY TRADE — Join the Sell",
            "score_pct": _pct(score, PUT_DAYTRADING_MAX),
            "entry":     f"Market / limit near ${price:.2f} (current)",
            "stop":      f"${price * (1 + stop_pct/100):.2f} (+{stop_pct}% above entry, tight stop)",
            "tp1":       f"${price * (1 - tp1_pct/100):.2f} (−{tp1_pct}%) — sell 50%",
            "tp2":       f"${price * (1 - tp2_pct/100):.2f} (−{tp2_pct}%) — sell rest or trail",
            "orb":       orb_sig.get("note", ""),
            "vwap":      vwap_sig.get("note", ""),
            "volume":    vol_sig.get("note", ""),
            "rw":        rw_sig.get("note", ""),
            "note":      "ORB breakdown + below VWAP aligned. Short-side entry NOW.",
            "option":    f"0–1 DTE put or weekly expiry. ATM or 1 strike OTM at ${round(price/5)*5:.0f}.",
        }
    elif score >= PUT_DAYTRADE_WATCH:
        verdict, color = "PUT WATCH", "yellow"
        detail = {
            "verdict":   "PUT WATCH — Bearish Pressure Building",
            "score_pct": _pct(score, PUT_DAYTRADING_MAX),
            "note":      ("ORB not broken down — wait for a close below ORB low." if not orb_broke
                          else "VWAP not lost — wait for price to cross below VWAP and hold."
                          if not vwap_below
                          else "Signals building. Need ORB breakdown + below VWAP to confirm."),
            "orb":  orb_sig.get("note", ""),
            "vwap": vwap_sig.get("note", ""),
        }
    else:
        verdict, color = "NO SETUP", "grey"
        detail = {
            "verdict":   "NO SETUP",
            "score_pct": _pct(score, PUT_DAYTRADING_MAX),
            "note":      "No bearish intraday confluence. Stock may be holding bullish.",
        }

    return {
        "put_dt_verdict": verdict,
        "put_dt_color":   color,
        "put_dt":         detail,
        "put_dt_score":   round(score, 1),
        "put_dt_max":     round(PUT_DAYTRADING_MAX, 0),
    }


# ── Master runner ─────────────────────────────────────────────────────────────

def run_full_analysis(ticker: str) -> dict:
    from .data import fetch_ohlcv, fetch_options_data, fetch_earnings_date, fetch_iv_term_structure, fetch_pc_ratio
    from .signals.classical import (analyze_rsi, analyze_macd,
                                    analyze_moving_averages, analyze_momentum,
                                    analyze_range_contraction, analyze_volume_exhaustion,
                                    analyze_hv_iv_spread, analyze_momentum_12_1, analyze_zscore,
                                    analyze_mfi)
    from .signals.smc import (detect_amd_phase, detect_liquidity_sweeps,
                               detect_fvg, detect_bos, detect_equal_lows,
                               detect_price_gaps)
    from .signals.candles import detect_patterns
    from .signals.market_regime import check_market_regime

    df           = fetch_ohlcv(ticker, period="2y")
    options_data = fetch_options_data(ticker)
    earnings_data = fetch_earnings_date(ticker)
    price        = round(float(df["Close"].iloc[-1]), 2)

    rsi      = analyze_rsi(df)
    macd     = analyze_macd(df)
    ma       = analyze_moving_averages(df)
    momentum = analyze_momentum(df)
    rc       = analyze_range_contraction(df)
    vd       = analyze_volume_exhaustion(df)
    amd      = detect_amd_phase(df)
    sweep    = detect_liquidity_sweeps(df)
    fvg      = detect_fvg(df)
    bos      = detect_bos(df)
    el       = detect_equal_lows(df)
    gaps     = detect_price_gaps(df)
    candles  = detect_patterns(df)
    iv       = score_iv(options_data)
    earn     = score_earnings(earnings_data)
    vol      = score_volume(df)
    unusual  = score_unusual_oi(options_data, price)
    regime   = check_market_regime()

    iv_ts   = fetch_iv_term_structure(ticker)
    pc_rat  = fetch_pc_ratio(ticker)
    hv_iv   = analyze_hv_iv_spread(df, options_data.get("iv_current"))
    mom_12  = analyze_momentum_12_1(df)
    zsc     = analyze_zscore(df)
    mfi_sig = analyze_mfi(df)
    vix_r   = regime.get("vix_regime", {"score": 0})

    # Dealer gamma — computed separately, injected into all model tracks
    gex_data = {"score": 0, "put_score": 0, "gamma_wall": None, "put_wall": None,
                "flip_level": None, "regime": "neutral", "gex_total": 0, "note": ""}
    try:
        from .signals.options_flow import score_dealer_gamma
        gex_data = score_dealer_gamma(ticker, price)
    except Exception:
        pass

    # Raw scores — all signals computed; weights in LEAP/SWING_WEIGHTS control actual contribution
    raw = {
        "rsi":               rsi["score"],
        "macd":              macd["score"],
        "ma":                ma["score"],
        "momentum":          momentum["score"],
        "amd":               amd["score"],
        "sweep":             sweep["score"],
        "fvg":               fvg["score"],
        "bos":               bos["score"],
        "candles":           candles["score"],
        "iv":                iv["score"],
        "earnings":          earn["score"],
        "volume":            vol["score"],
        "range_contraction": rc["score"],
        "equal_lows":        el["score"],
        "volume_dryup":      vd["score"],
        "unusual_oi":        unusual["score"],
        "gap_fill":          gaps["bullish_score"],
        "gamma_gex":         gex_data["score"],
        "hv_iv_spread":      hv_iv["score"],
        "momentum_12_1":     mom_12["score"],
        "zscore":            zsc["score"],
        "pc_ratio":          pc_rat["score"],
        "iv_term_structure": iv_ts["score"],
        "vix_regime":        vix_r.get("score", 0),
        "mfi":               mfi_sig["score"],
    }

    # Flat totals (for display/reference — not used for LEAP/Swing thresholds)
    total_raw = sum(raw.values()) + regime.get("score_adj", 0)

    smc_dict = {"amd": amd, "liquidity_sweep": sweep, "fvg": fvg, "bos": bos}

    # Day trading signals (intraday 5-min data) — bullish + bearish in one fetch
    daytrade_result  = {}
    put_daytrade_result = {}
    try:
        from .signals.daytrading import (run_daytrading_signals, run_bearish_daytrading_signals,
                                          fetch_intraday, _today_session)
        import yfinance as _yf
        spy_df = _yf.Ticker("SPY").history(period="1d", interval="5m")
        if spy_df.index.tz is not None:
            spy_df.index = spy_df.index.tz_convert("America/New_York")
        spy_today = _today_session(spy_df) if not spy_df.empty else None
        dt_raw = run_daytrading_signals(ticker, spy_today)
        if "error" not in dt_raw:
            # Inject gamma into day trade raw scores
            dt_raw["raw"]["gamma_gex"] = gex_data["score"]
            dt_raw["signals"]["gamma_gex"] = {"score": gex_data["score"], "note": gex_data["note"],
                                               "gamma_wall": gex_data.get("gamma_wall"),
                                               "regime": gex_data.get("regime")}
            dt_verdict = build_daytrade_verdict(
                ticker, dt_raw["price"], dt_raw["raw"], dt_raw["signals"], regime)
            daytrade_result = {**dt_raw, **dt_verdict}
            # Reuse already-fetched intraday data for put signals
            bd_raw = run_bearish_daytrading_signals(
                ticker, spy_today,
                df_today=dt_raw.get("_df_today"),
                df_daily=dt_raw.get("_df_daily"),
                gap_fill=dt_raw.get("_gap_fill"),
            )
            if "error" not in bd_raw:
                bd_raw["raw"]["gamma_gex"]     = gex_data["put_score"]
                bd_raw["signals"]["gamma_gex"] = {"score": gex_data["put_score"], "note": gex_data["note"],
                                                   "gamma_wall": gex_data.get("gamma_wall"),
                                                   "regime": gex_data.get("regime")}
                put_dt_verdict = build_put_daytrade_verdict(
                    ticker, bd_raw["price"], bd_raw["raw"], bd_raw["signals"])
                put_daytrade_result = {**bd_raw, **put_dt_verdict}
    except Exception:
        _closed_msg = "Intraday data unavailable (market may be closed)"
        daytrade_result     = {"daytrade_verdict": "UNAVAILABLE", "daytrade_score": 0,
                               "daytrade_max": round(DAYTRADING_MAX, 0),
                               "daytrade": {"note": _closed_msg}}
        put_daytrade_result = {"put_dt_verdict": "UNAVAILABLE", "put_dt_score": 0,
                               "put_dt_max": round(PUT_DAYTRADING_MAX, 0),
                               "put_dt": {"note": _closed_msg}}

    # Bearish daily signals for swing puts
    bear_result = {}
    try:
        from .signals.bearish import run_bearish_signals
        bear_data = run_bearish_signals(df, options_data)
        # Inject gap_below (bearish gap magnet) into bearish raw scores
        bear_data["raw"]["gap_below"] = gaps["bearish_score"]
        bear_data["signals"]["gap_below"] = {
            "score": gaps["bearish_score"],
            "note":  gaps["bear_note"],
            "gaps":  gaps["gaps_below"],
        }
        # Inject gamma GEX into bearish raw scores
        bear_data["raw"]["gamma_gex"] = gex_data["put_score"]
        bear_data["signals"]["gamma_gex"] = {
            "score":      gex_data["put_score"],
            "note":       gex_data["note"],
            "gamma_wall": gex_data.get("gamma_wall"),
            "regime":     gex_data.get("regime"),
        }
        put_sw_verdict = build_swing_put_verdict(
            ticker, price, bear_data["raw"], bear_data["signals"],
            options_data, earnings_data, regime)
        bear_result = {**bear_data, **put_sw_verdict}
    except Exception:
        bear_result = {"put_swing_verdict": "UNAVAILABLE", "put_swing_score": 0,
                       "put_swing_max": round(PUT_SWING_MAX, 0),
                       "put_swing": {"note": "Bearish signal computation failed"}}

    # Pass gamma_wall as private key so build_verdicts can annotate TP targets
    raw_for_verdicts = {**raw, "_gamma_wall_price": gex_data.get("gamma_wall")}
    verdicts = build_verdicts(
        ticker, price, raw_for_verdicts, smc_dict, options_data, earnings_data, iv, regime
    )

    return {
        "ticker":      ticker.upper(),
        "price":       price,
        "date":        str(df.index[-1])[:10],
        "total_score": total_raw,
        "max_score":   53,
        "leap_score":  verdicts["leap_score"],
        "leap_max":    verdicts["leap_max"],
        "swing_score": verdicts["swing_score"],
        "swing_max":   verdicts["swing_max"],
        "raw_scores":  raw,
        "signals": {
            "classical": {"rsi": rsi, "macd": macd, "ma": ma, "momentum": momentum,
                          "range_contraction": rc, "volume_dryup": vd},
            "smc":       {**smc_dict, "equal_lows": el, "price_gaps": gaps},
            "candles":   candles,
            "options_context": {"iv": iv, "earnings": earn, "volume": vol,
                                "unusual_oi": unusual},
            "market_regime": regime,
            "gamma":     gex_data,
            "new_signals": {
                "hv_iv_spread":      hv_iv,
                "momentum_12_1":     mom_12,
                "zscore":            zsc,
                "pc_ratio":          pc_rat,
                "iv_term_structure": iv_ts,
                "vix_regime":        vix_r,
                "mfi":               mfi_sig,
            },
        },
        "gamma_wall":    gex_data.get("gamma_wall"),
        "put_wall":      gex_data.get("put_wall"),
        "gamma_regime":  gex_data.get("regime", "neutral"),
        "gex_total":     gex_data.get("gex_total", 0),
        "verdicts":      verdicts,
        "leap_verdict":    verdicts["leap_verdict"],
        "swing_verdict":   verdicts["swing_verdict"],
        "daytrade_verdict": daytrade_result.get("daytrade_verdict", "UNAVAILABLE"),
        "daytrade_score":   daytrade_result.get("daytrade_score", 0),
        "daytrade_max":     daytrade_result.get("daytrade_max", round(DAYTRADING_MAX, 0)),
        "daytrade_detail":  daytrade_result.get("daytrade", {}),
        "daytrade_signals": daytrade_result.get("signals", {}),
        # Bearish / put verdicts
        "put_swing_verdict":  bear_result.get("put_swing_verdict", "UNAVAILABLE"),
        "put_swing_score":    bear_result.get("put_swing_score", 0),
        "put_swing_max":      bear_result.get("put_swing_max", round(PUT_SWING_MAX, 0)),
        "put_swing_detail":   bear_result.get("put_swing", {}),
        "put_swing_signals":  bear_result.get("signals", {}),
        "put_dt_verdict":     put_daytrade_result.get("put_dt_verdict", "UNAVAILABLE"),
        "put_dt_score":       put_daytrade_result.get("put_dt_score", 0),
        "put_dt_max":         put_daytrade_result.get("put_dt_max", round(PUT_DAYTRADING_MAX, 0)),
        "put_dt_detail":      put_daytrade_result.get("put_dt", {}),
        "put_dt_signals":     put_daytrade_result.get("signals", {}),
        # Chart data (underscore prefix = stripped before JSON serialization)
        "_df":               df,
        "_fvgs":             fvg.get("all_fvgs", []),
        "_sweep_price":      sweep.get("sweep_price"),
        "_bos_level":        bos.get("last_swing_high"),
        "_resistance":       bos.get("resistance_target"),
        "_ma50":             ma.get("ma50_series"),
        "_ma200":            ma.get("ma200_series"),
        "_macd_series":      macd.get("macd_series"),
        "_signal_series":    macd.get("signal_series"),
        "_histogram_series": macd.get("histogram_series"),
    }
