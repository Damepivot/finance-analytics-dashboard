"""Classical TA signals: RSI, MACD, 50/200 MA."""

import numpy as np
import pandas as pd


# ── indicator helpers (no external TA lib needed) ────────────────────────────

def _rsi(close: pd.Series, period: int = 14) -> pd.Series:
    delta = close.diff()
    gain = delta.clip(lower=0)
    loss = (-delta).clip(lower=0)
    avg_gain = gain.ewm(com=period - 1, min_periods=period, adjust=False).mean()
    avg_loss = loss.ewm(com=period - 1, min_periods=period, adjust=False).mean()
    rs = avg_gain / avg_loss.replace(0, np.nan)
    return 100 - 100 / (1 + rs)


def _macd(close: pd.Series, fast=12, slow=26, signal=9):
    ema_fast = close.ewm(span=fast, adjust=False).mean()
    ema_slow = close.ewm(span=slow, adjust=False).mean()
    macd_line = ema_fast - ema_slow
    signal_line = macd_line.ewm(span=signal, adjust=False).mean()
    histogram = macd_line - signal_line
    return macd_line, signal_line, histogram


def _sma(close: pd.Series, period: int) -> pd.Series:
    return close.rolling(window=period).mean()


# ── signal functions ─────────────────────────────────────────────────────────

def analyze_rsi(df: pd.DataFrame) -> dict:
    rsi = _rsi(df["Close"])
    current = float(rsi.iloc[-1])

    # Score RSI SLOPE (turning up from oversold) not RSI LEVEL (sitting oversold).
    # Backtest shows: high swing score + RSI still oversold = 63% win vs 77% without RSI.
    # The turn is the signal. Still falling below 30 is a knife, not a setup.
    score = 0
    rsi_5_min  = float(rsi.iloc[-5:].min())
    rsi_3_ago  = float(rsi.iloc[-4])
    turning_up = current > rsi_3_ago

    if rsi_5_min < 30 and turning_up and current < 50:
        score, label = 4, f"RSI turning up from oversold ({rsi_5_min:.1f} → {current:.1f}) — reversal confirmed"
    elif rsi_5_min < 35 and turning_up and current < 50:
        score, label = 3, f"RSI recovering from oversold ({rsi_5_min:.1f} → {current:.1f})"
    elif rsi_5_min < 40 and turning_up and current < 55:
        score, label = 2, f"RSI turning up from low ({rsi_5_min:.1f} → {current:.1f})"
    elif current < 30 and not turning_up:
        score, label = 0, f"RSI oversold but still falling ({current:.1f}) — not yet a signal"
    elif current < 40:
        score, label = 1, f"Approaching Oversold ({current:.1f})"
    else:
        label = f"Neutral ({current:.1f})"

    # Bullish divergence: compare two most recent swing lows (not point-to-point)
    divergence = False
    if len(df) >= 40:
        swing_lows = []
        for idx in range(5, len(df) - 5):
            if float(df["Low"].iloc[idx]) == float(df["Low"].iloc[idx-5:idx+6].min()):
                swing_lows.append(idx)
        if len(swing_lows) >= 2:
            sl1, sl2 = swing_lows[-2], swing_lows[-1]
            price_lower = float(df["Low"].iloc[sl2]) < float(df["Low"].iloc[sl1])
            rsi_higher  = float(rsi.iloc[sl2]) > float(rsi.iloc[sl1])
            if price_lower and rsi_higher and current < 50 and (len(df) - 1 - sl2) <= 10:
                divergence = True
                score = min(score + 2, 6)
                label += " + Bullish Divergence"

    return {"score": score, "rsi": round(current, 1), "note": label, "divergence": divergence}


def analyze_macd(df: pd.DataFrame) -> dict:
    macd_line, signal_line, histogram = _macd(df["Close"])

    score = 0
    note = ""

    # Bullish crossover in last 3 candles
    for lookback in range(1, 4):
        if (macd_line.iloc[-lookback] > signal_line.iloc[-lookback] and
                macd_line.iloc[-lookback - 1] <= signal_line.iloc[-lookback - 1]):
            score = 3
            note = f"Bullish crossover {lookback} candle{'s' if lookback > 1 else ''} ago"
            break

    if score == 0:
        if histogram.iloc[-1] > 0 and histogram.iloc[-2] <= 0:
            score, note = 1, "Histogram just turned positive"
        elif (histogram.iloc[-1] > histogram.iloc[-2] > histogram.iloc[-3] and
              histogram.iloc[-1] < 0):
            score, note = 1, "MACD histogram strengthening (below zero)"
        else:
            note = f"MACD {macd_line.iloc[-1]:.3f} | Signal {signal_line.iloc[-1]:.3f}"

    return {
        "score": score,
        "macd": round(macd_line.iloc[-1], 3),
        "signal": round(signal_line.iloc[-1], 3),
        "histogram": round(histogram.iloc[-1], 3),
        "note": note,
        "macd_series": macd_line,
        "signal_series": signal_line,
        "histogram_series": histogram,
    }


def analyze_momentum(df: pd.DataFrame) -> dict:
    """
    Explicit price momentum check: is price making higher highs + higher lows recently?
    Adds up to +2 pts. Keeps momentum visible as its own signal in the breakdown.
    """
    if len(df) < 20:
        return {"score": 0, "note": "Insufficient data"}

    close = df["Close"]
    high = df["High"]
    low = df["Low"]

    # Compare last 5 candles vs prior 5 candles (short-term momentum)
    recent_high = high.iloc[-5:].max()
    prior_high = high.iloc[-10:-5].max()
    recent_low = low.iloc[-5:].min()
    prior_low = low.iloc[-10:-5].min()

    higher_highs = recent_high > prior_high
    higher_lows = recent_low > prior_low

    # 20-day rate of change (price trend direction)
    roc_20 = (float(close.iloc[-1]) - float(close.iloc[-20])) / float(close.iloc[-20]) * 100

    score = 0
    notes = []

    if higher_highs and higher_lows:
        score += 2
        notes.append(f"Higher highs + higher lows (HH/HL structure) | ROC {roc_20:+.1f}%")
    elif higher_highs or higher_lows:
        score += 1
        pattern = "Higher highs" if higher_highs else "Higher lows"
        notes.append(f"{pattern} forming | ROC {roc_20:+.1f}%")
    else:
        notes.append(f"No momentum structure | ROC {roc_20:+.1f}%")

    return {
        "score": score,
        "roc_20": round(roc_20, 1),
        "higher_highs": higher_highs,
        "higher_lows": higher_lows,
        "note": notes[0],
    }


def analyze_volume_exhaustion(df: pd.DataFrame) -> dict:
    """
    Volume dry-up while price declining = sellers running out of steam. Leading signal.
    Measures recent 5-bar avg vs prior 5-bar avg for both price and volume.
    """
    if len(df) < 15:
        return {"score": 0, "note": "Insufficient data", "vol_ratio": None}

    vol   = df["Volume"].astype(float)
    close = df["Close"].astype(float)

    recent_close = float(close.iloc[-5:].mean())
    prior_close  = float(close.iloc[-10:-5].mean())
    declining    = recent_close < prior_close

    recent_vol = float(vol.iloc[-5:].mean())
    prior_vol  = float(vol.iloc[-10:-5].mean())
    if prior_vol <= 0:
        return {"score": 0, "note": "Volume data unavailable", "vol_ratio": None}

    vol_ratio = recent_vol / prior_vol

    # Near year low amplifies signal — sellers exhausting at a key floor
    year_low   = float(df["Low"].rolling(min(252, len(df))).min().iloc[-1])
    near_low   = (float(close.iloc[-1]) - year_low) / year_low < 0.08

    if declining and vol_ratio < 0.65:
        score = 3 if near_low else 2
        return {"score": score, "vol_ratio": round(vol_ratio, 2),
                "note": (f"Volume dry-up during decline ({vol_ratio:.2f}×) — sellers exhausting"
                         + (" near year low" if near_low else ""))}
    if declining and vol_ratio < 0.80:
        return {"score": 1, "vol_ratio": round(vol_ratio, 2),
                "note": f"Mild volume decline ({vol_ratio:.2f}×) during pullback"}
    return {"score": 0, "vol_ratio": round(vol_ratio, 2),
            "note": "No volume exhaustion pattern"}


def analyze_range_contraction(df: pd.DataFrame) -> dict:
    """
    ATR compression: recent 5-bar ATR vs prior 20-bar baseline.
    Tight range = energy stored before a directional move. Leading signal.
    """
    if len(df) < 25:
        return {"score": 0, "atr_ratio": None, "note": "Insufficient data"}

    tr = pd.concat([
        df["High"] - df["Low"],
        (df["High"] - df["Close"].shift(1)).abs(),
        (df["Low"]  - df["Close"].shift(1)).abs(),
    ], axis=1).max(axis=1)

    recent_atr = float(tr.iloc[-5:].mean())
    base_atr   = float(tr.iloc[-25:-5].mean())   # prior 20 bars as baseline

    if base_atr <= 0:
        return {"score": 0, "atr_ratio": None, "note": "ATR base unavailable"}

    ratio = recent_atr / base_atr

    if ratio < 0.5:
        return {"score": 3, "atr_ratio": round(ratio, 2),
                "note": f"Strong coil — ATR {ratio:.2f}× baseline (pre-move compression)"}
    if ratio < 0.7:
        return {"score": 1, "atr_ratio": round(ratio, 2),
                "note": f"Mild range contraction — ATR {ratio:.2f}× baseline"}
    return {"score": 0, "atr_ratio": round(ratio, 2),
            "note": f"Normal volatility — ATR {ratio:.2f}× baseline"}


def analyze_hv_iv_spread(df: pd.DataFrame, iv_current: float = None) -> dict:
    """
    Volatility Risk Premium: compare realized HV20 vs current ATM IV.
    When IV < HV20, options are cheap relative to actual stock movement.
    Bakshi & Kapadia (2003): buying options when IV < HV has positive expected value.
    """
    if len(df) < 22 or iv_current is None:
        return {"score": 0, "note": "HV/IV data unavailable", "spread": None}

    # 20-day realized volatility (annualized)
    returns = df["Close"].pct_change().dropna()
    hv20 = float(returns.iloc[-20:].std() * (252 ** 0.5) * 100)
    iv_pct = iv_current  # already in percentage points

    spread = iv_pct - hv20  # positive = IV > HV (expensive); negative = IV < HV (cheap)

    if spread < -8:
        return {"score": 3, "spread": round(spread, 1), "hv20": round(hv20, 1),
                "note": f"IV {iv_pct:.1f}% << HV20 {hv20:.1f}% (spread {spread:.1f}pp) — very cheap options"}
    if spread < -3:
        return {"score": 2, "spread": round(spread, 1), "hv20": round(hv20, 1),
                "note": f"IV {iv_pct:.1f}% < HV20 {hv20:.1f}% (spread {spread:.1f}pp) — cheap options"}
    if spread < 5:
        return {"score": 1, "spread": round(spread, 1), "hv20": round(hv20, 1),
                "note": f"IV {iv_pct:.1f}% ≈ HV20 {hv20:.1f}% — fairly priced"}
    return {"score": 0, "spread": round(spread, 1), "hv20": round(hv20, 1),
            "note": f"IV {iv_pct:.1f}% >> HV20 {hv20:.1f}% (spread +{spread:.1f}pp) — expensive options"}


def analyze_momentum_12_1(df: pd.DataFrame) -> dict:
    """
    12-1 month momentum: return over past 12 months excluding last month.
    Jegadeesh-Titman (1993): strongest and most replicated quant factor.
    Positive 12-1 momentum predicts continuation over 3-12 month horizon.
    Excludes last month to avoid short-term reversal contamination.
    """
    if len(df) < 252:
        return {"score": 0, "note": "Insufficient history for 12-1 momentum", "ret_12_1": None}

    ret_12_1 = (float(df["Close"].iloc[-21]) - float(df["Close"].iloc[-252])) / float(df["Close"].iloc[-252]) * 100

    if 10 <= ret_12_1 <= 80:
        return {"score": 2, "ret_12_1": round(ret_12_1, 1),
                "note": f"12-1 momentum +{ret_12_1:.1f}% — strong positive trend (sweet spot)"}
    if 0 < ret_12_1 < 10:
        return {"score": 1, "ret_12_1": round(ret_12_1, 1),
                "note": f"12-1 momentum +{ret_12_1:.1f}% — mild positive momentum"}
    if ret_12_1 > 80:
        return {"score": 0, "ret_12_1": round(ret_12_1, 1),
                "note": f"12-1 momentum +{ret_12_1:.1f}% — extended, reversal risk in top decile"}
    return {"score": 0, "ret_12_1": round(ret_12_1, 1),
            "note": f"12-1 momentum {ret_12_1:.1f}% — negative, no momentum tailwind"}


def analyze_zscore(df: pd.DataFrame) -> dict:
    """
    Z-score of current price vs 252-day mean/std.
    Statistical extreme (z < -2) = high-probability mean reversion candidate.
    Non-redundant with RSI: RSI is momentum-based; Z-score is statistical.
    """
    if len(df) < 60:
        return {"score": 0, "note": "Insufficient history for Z-score", "zscore": None}

    window = min(252, len(df))
    mean_  = float(df["Close"].iloc[-window:].mean())
    std_   = float(df["Close"].iloc[-window:].std())
    cur    = float(df["Close"].iloc[-1])

    if std_ <= 0:
        return {"score": 0, "note": "Z-score calculation error", "zscore": None}

    z = (cur - mean_) / std_

    if z < -2.0:
        return {"score": 3, "zscore": round(z, 2),
                "note": f"Z-score {z:.2f} — statistically extreme oversold (2σ below mean)"}
    if z < -1.5:
        return {"score": 1, "zscore": round(z, 2),
                "note": f"Z-score {z:.2f} — approaching statistical oversold (1.5σ below mean)"}
    return {"score": 0, "zscore": round(z, 2),
            "note": f"Z-score {z:.2f} — within normal range"}


def analyze_mfi(df: pd.DataFrame, period: int = 14) -> dict:
    """
    Money Flow Index: volume-weighted RSI. Incorporates institutional buy/sell pressure.
    More predictive than RSI level because it confirms actual capital flow, not just price.
    Scores the SLOPE (turning up from oversold) — same philosophy as the new analyze_rsi.
    """
    if len(df) < period + 5 or "Volume" not in df.columns:
        return {"score": 0, "mfi": None, "note": "MFI data unavailable"}

    typical  = (df["High"] + df["Low"] + df["Close"]) / 3
    raw_flow = typical * df["Volume"].astype(float)
    pos_flow = raw_flow.where(typical > typical.shift(1), 0.0)
    neg_flow = raw_flow.where(typical <= typical.shift(1), 0.0)
    pos_sum  = pos_flow.rolling(period).sum()
    neg_sum  = neg_flow.rolling(period).sum()
    mfi      = 100 - (100 / (1 + pos_sum / neg_sum.replace(0, np.nan)))

    current   = float(mfi.iloc[-1])
    mfi_3_ago = float(mfi.iloc[-4])
    mfi_5_min = float(mfi.iloc[-5:].min())
    rising    = current > mfi_3_ago

    score = 0
    if mfi_5_min < 20 and rising and current < 45:
        score, note = 4, f"MFI {current:.1f} turning up from deep oversold ({mfi_5_min:.1f}) — strong institutional buying"
    elif mfi_5_min < 30 and rising and current < 50:
        score, note = 3, f"MFI {current:.1f} recovering from oversold ({mfi_5_min:.1f}) — buy pressure building"
    elif mfi_5_min < 40 and rising and current < 55:
        score, note = 2, f"MFI {current:.1f} turning up from low ({mfi_5_min:.1f})"
    elif current < 20 and not rising:
        score, note = 0, f"MFI {current:.1f} — deeply oversold but still falling, not yet a signal"
    elif current < 35:
        score, note = 1, f"MFI {current:.1f} — approaching oversold"
    else:
        score, note = 0, f"MFI {current:.1f} — neutral money flow"

    # MFI divergence (volume-weighted — stronger than RSI divergence)
    if len(df) >= 40:
        swing_lows = []
        for idx in range(5, len(df) - 5):
            if float(df["Low"].iloc[idx]) == float(df["Low"].iloc[idx-5:idx+6].min()):
                swing_lows.append(idx)
        if len(swing_lows) >= 2:
            sl1, sl2 = swing_lows[-2], swing_lows[-1]
            price_lower = float(df["Low"].iloc[sl2]) < float(df["Low"].iloc[sl1])
            mfi_higher  = float(mfi.iloc[sl2])  > float(mfi.iloc[sl1])
            if price_lower and mfi_higher and current < 50 and (len(df) - 1 - sl2) <= 10:
                score = min(score + 2, 5)
                note += " + MFI Divergence (volume-confirmed)"

    return {"score": score, "mfi": round(current, 1), "note": note}


def analyze_moving_averages(df: pd.DataFrame) -> dict:
    close = df["Close"]
    ma50 = _sma(close, 50)
    ma200 = _sma(close, 200)

    if ma50.dropna().empty or ma200.dropna().empty:
        return {"score": 0, "note": "Insufficient history for 200 MA", "ma50": None, "ma200": None}

    current = close.iloc[-1]
    m50 = ma50.iloc[-1]
    m200 = ma200.iloc[-1]
    pct_from_200 = (current - m200) / m200 * 100

    score = 0
    notes = []

    # Price vs 200 MA
    if abs(pct_from_200) <= 3 and current >= m200:
        score += 3
        notes.append(f"Testing 200 MA support (+{pct_from_200:.1f}%)")
    elif current > m200:
        score += 1
        notes.append(f"Above 200 MA (+{pct_from_200:.1f}%)")
    else:
        notes.append(f"Below 200 MA ({pct_from_200:.1f}%)")

    # 50 vs 200 MA
    if m50 > m200:
        gap = (m50 - m200) / m200 * 100
        if gap < 2:
            score += 1
            notes.append("Golden Cross forming (<2% gap)")
        else:
            score += 2
            notes.append("Golden Cross — 50 MA > 200 MA")
    else:
        gap = (m200 - m50) / m200 * 100
        if gap < 2:
            score += 1
            notes.append("Death Cross reversing — MAs converging")
        else:
            notes.append("Death Cross active")

    # Price between 50 and 200 MA (pullback zone)
    if m200 < current < m50:
        score += 1
        notes.append("Pullback to MA consolidation zone")

    return {
        "score": min(score, 7),
        "ma50": round(m50, 2),
        "ma200": round(m200, 2),
        "price": round(current, 2),
        "note": " | ".join(notes) or "No MA signal",
        "golden_cross": m50 > m200,
        "ma50_series": ma50,
        "ma200_series": ma200,
    }
