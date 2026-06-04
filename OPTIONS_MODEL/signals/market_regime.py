"""
SPY/QQQ market regime check.
Simple: if the broad market is bearish, reduce conviction on all setups.
Applied as a score adjustment (+2 → −3) and a label in the report.
"""

import numpy as np
import pandas as pd
import yfinance as yf


def _sma(s: pd.Series, n: int) -> pd.Series:
    return s.rolling(n).mean()


def _rsi(close: pd.Series, period: int = 14) -> pd.Series:
    delta = close.diff()
    gain = delta.clip(lower=0)
    loss = (-delta).clip(lower=0)
    ag = gain.ewm(com=period - 1, min_periods=period, adjust=False).mean()
    al = loss.ewm(com=period - 1, min_periods=period, adjust=False).mean()
    rs = ag / al.replace(0, np.nan)
    return 100 - 100 / (1 + rs)


def _regime_for(ticker: str) -> dict:
    try:
        df = yf.Ticker(ticker).history(period="14mo")
        if df.empty or len(df) < 50:
            return {"ticker": ticker, "regime": "unknown", "score_adj": 0, "note": "No data"}
        if df.index.tz is not None:
            df.index = df.index.tz_localize(None)

        close = df["Close"]
        ma50 = _sma(close, 50).iloc[-1]
        ma200_raw = _sma(close, 200)
        ma200 = ma200_raw.iloc[-1] if not ma200_raw.dropna().empty else ma50
        current = float(close.iloc[-1])
        rsi_val = float(_rsi(close).iloc[-1])

        # Simple 3-factor regime
        above_50 = current > ma50
        above_200 = current > ma200
        rsi_ok = rsi_val > 45

        bull_factors = sum([above_50, above_200, rsi_ok])

        if bull_factors == 3:
            regime = "bullish"
            note = f"{ticker} bullish (above 50/200 MA, RSI {rsi_val:.0f})"
        elif bull_factors == 2:
            regime = "neutral"
            note = f"{ticker} neutral ({bull_factors}/3 bullish factors)"
        elif bull_factors == 1:
            regime = "weak"
            note = f"{ticker} weak ({bull_factors}/3 bullish factors)"
        else:
            regime = "bearish"
            note = f"{ticker} bearish (below 50/200 MA, RSI {rsi_val:.0f})"

        return {
            "ticker": ticker,
            "regime": regime,
            "price": round(current, 2),
            "ma50": round(ma50, 2),
            "ma200": round(ma200, 2),
            "rsi": round(rsi_val, 1),
            "note": note,
        }
    except Exception as e:
        return {"ticker": ticker, "regime": "unknown", "score_adj": 0,
                "note": f"Fetch error: {e}"}


def _vix_regime() -> dict:
    """
    VIX/VIX3M term structure. Backwardation (VIX > VIX3M) = peak fear = buy signal.
    Ang et al. (2006): VIX term structure is a state variable for the equity risk premium.
    VIX/VIX3M > 1.10 = inverted curve, elevated fear = historically best call entry timing.
    """
    try:
        import yfinance as yf
        vix  = yf.Ticker("^VIX").history(period="5d")
        vix3 = yf.Ticker("^VIX3M").history(period="5d")
        if vix.empty or vix3.empty:
            return {"score": 0, "ratio": None, "note": "VIX data unavailable"}
        v1  = float(vix["Close"].iloc[-1])
        v3  = float(vix3["Close"].iloc[-1])
        if v3 <= 0:
            return {"score": 0, "ratio": None, "note": "VIX3M unavailable"}
        ratio = round(v1 / v3, 3)
        if ratio > 1.15:
            return {"score": 2, "ratio": ratio,
                    "note": f"VIX/VIX3M {ratio:.3f} — severe inversion, peak fear = prime call entry"}
        if ratio > 1.05:
            return {"score": 1, "ratio": ratio,
                    "note": f"VIX/VIX3M {ratio:.3f} — mild inversion, elevated fear = favorable entry"}
        if ratio < 0.90:
            return {"score": -1, "ratio": ratio,
                    "note": f"VIX/VIX3M {ratio:.3f} — steep contango, complacency = avoid new entries"}
        return {"score": 0, "ratio": ratio,
                "note": f"VIX/VIX3M {ratio:.3f} — normal term structure"}
    except Exception as e:
        return {"score": 0, "ratio": None, "note": f"VIX fetch error: {e}"}


def check_market_regime() -> dict:
    """
    Check SPY and QQQ regime. Combine into a single market context score.

    Score adjustments (applied to total):
      Both bullish   → +2
      Mixed          →  0
      Both weak      → −2
      Both bearish   → −3  (penalizes SWING more than LEAP)
    """
    spy = _regime_for("SPY")
    qqq = _regime_for("QQQ")
    vix_ts = _vix_regime()

    regimes = [spy.get("regime", "unknown"), qqq.get("regime", "unknown")]
    bullish_count = regimes.count("bullish")
    bearish_count = regimes.count("bearish")
    weak_count = regimes.count("weak")

    if bullish_count == 2:
        combined = "bullish"
        score_adj = 4
        swing_adj = 4
        leap_adj = 2
        label = "Market Tailwind ✅"
        detail = "SPY + QQQ both bullish — favorable macro for calls"
    elif bullish_count == 1 and bearish_count == 0:
        combined = "neutral-bullish"
        score_adj = 2
        swing_adj = 2
        leap_adj = 1
        label = "Market Neutral-Bullish"
        detail = "Mixed signals but leaning bullish"
    elif bearish_count == 0 and weak_count == 0:
        combined = "neutral"
        score_adj = 0
        swing_adj = 0
        leap_adj = 0
        label = "Market Neutral"
        detail = "No strong macro tailwind or headwind"
    elif bearish_count == 1 and bullish_count == 0:
        combined = "neutral-bearish"
        score_adj = -1
        swing_adj = -2
        leap_adj = -1
        label = "Market Headwind ⚠️"
        detail = "One index bearish — reduce swing conviction, LEAP acceptable with patience"
    elif bearish_count == 2:
        combined = "bearish"
        score_adj = -3
        swing_adj = -3
        leap_adj = -2
        label = "Market Bearish ❌"
        detail = "SPY + QQQ both bearish — avoid new call entries unless very high conviction"
    else:
        combined = "weak"
        score_adj = -2
        swing_adj = -2
        leap_adj = -1
        label = "Market Weak ⚠️"
        detail = "Broad market showing weakness — favor patience over aggression"

    vix_bonus = vix_ts.get("score", 0)
    # Add to both adjustments — VIX inversion amplifies favorable entries
    score_adj = score_adj + vix_bonus
    swing_adj = swing_adj + vix_bonus
    leap_adj  = leap_adj  + vix_bonus

    return {
        "spy": spy,
        "qqq": qqq,
        "vix_regime": vix_ts,
        "combined": combined,
        "score_adj": score_adj,
        "swing_adj": swing_adj,
        "leap_adj": leap_adj,
        "label": label,
        "detail": detail,
    }
