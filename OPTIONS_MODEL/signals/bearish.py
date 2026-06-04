"""
Bearish signal detection for the Put Scanner.
Mirror of the bullish signal stack — every function looks for distribution,
exhaustion, and breakdown rather than accumulation and reversal.

No LEAP puts — these stocks are long-term holds. Bearish verdicts are
Swing Put (30–90 day) and Day Trade Put only.
"""

import numpy as np
import pandas as pd


# ── indicator helpers ─────────────────────────────────────────────────────────

def _rsi(close: pd.Series, period: int = 14) -> pd.Series:
    delta = close.diff()
    gain  = delta.clip(lower=0)
    loss  = (-delta).clip(lower=0)
    ag    = gain.ewm(com=period - 1, min_periods=period, adjust=False).mean()
    al    = loss.ewm(com=period - 1, min_periods=period, adjust=False).mean()
    rs    = ag / al.replace(0, np.nan)
    return 100 - 100 / (1 + rs)


def _macd(close: pd.Series, fast=12, slow=26, signal=9):
    ema_f  = close.ewm(span=fast,   adjust=False).mean()
    ema_s  = close.ewm(span=slow,   adjust=False).mean()
    line   = ema_f - ema_s
    sig    = line.ewm(span=signal,  adjust=False).mean()
    hist   = line - sig
    return line, sig, hist


def _swing_highs(df: pd.DataFrame, lookback: int = 10):
    highs = []
    for i in range(lookback, len(df) - lookback):
        h = df["High"].iloc[i]
        if h == df["High"].iloc[i - lookback: i + lookback + 1].max():
            highs.append((df.index[i], float(h)))
    return highs


def _swing_lows(df: pd.DataFrame, lookback: int = 10):
    lows = []
    for i in range(lookback, len(df) - lookback):
        l = df["Low"].iloc[i]
        if l == df["Low"].iloc[i - lookback: i + lookback + 1].min():
            lows.append((df.index[i], float(l)))
    return lows


# ── Bearish RSI ───────────────────────────────────────────────────────────────

def analyze_rsi_bearish(df: pd.DataFrame) -> dict:
    """
    Overbought RSI = bearish setup.
    +4 = RSI > 80 (extremely overbought)
    +3 = RSI > 75
    +2 = RSI 70–75
    +2 bonus for bearish divergence (price higher high, RSI lower high)
    """
    rsi     = _rsi(df["Close"])
    current = float(rsi.iloc[-1])

    score, label = 0, f"RSI Neutral ({current:.1f})"
    if current > 80:
        score, label = 4, f"Extremely Overbought ({current:.1f}) — exhaustion likely"
    elif current > 75:
        score, label = 3, f"Overbought ({current:.1f}) — distribution risk"
    elif current > 70:
        score, label = 2, f"Approaching Overbought ({current:.1f})"

    divergence = False
    if len(df) >= 40:
        swing_highs = []
        for idx in range(5, len(df) - 5):
            if float(df["High"].iloc[idx]) == float(df["High"].iloc[idx-5:idx+6].max()):
                swing_highs.append(idx)
        if len(swing_highs) >= 2:
            sh1, sh2 = swing_highs[-2], swing_highs[-1]
            price_higher = float(df["High"].iloc[sh2]) > float(df["High"].iloc[sh1])
            rsi_lower    = float(rsi.iloc[sh2]) < float(rsi.iloc[sh1])
            if price_higher and rsi_lower and current > 50 and (len(df) - 1 - sh2) <= 10:
                divergence = True
                score = min(score + 2, 6)
                label += " + Bearish Divergence"

    return {"score": score, "rsi": round(current, 1), "note": label, "divergence": divergence}


# ── Bearish MACD ──────────────────────────────────────────────────────────────

def analyze_macd_bearish(df: pd.DataFrame) -> dict:
    """
    Bearish MACD crossover or histogram turning negative.
    +3 = bearish crossover in last 3 candles
    +1 = histogram just turned negative
    """
    line, sig, hist = _macd(df["Close"])

    score, note = 0, "No bearish MACD signal"
    for lb in range(1, 4):
        if (line.iloc[-lb] < sig.iloc[-lb] and line.iloc[-lb - 1] >= sig.iloc[-lb - 1]):
            score = 3
            note  = f"Bearish MACD crossover {lb} candle{'s' if lb > 1 else ''} ago"
            break

    if score == 0:
        if hist.iloc[-1] < 0 and hist.iloc[-2] >= 0:
            score, note = 1, "MACD histogram just turned negative"
        elif hist.iloc[-1] < hist.iloc[-2] < hist.iloc[-3] and hist.iloc[-1] > 0:
            score, note = 1, "MACD histogram weakening (still positive)"

    return {
        "score":     score,
        "note":      note,
        "macd":      round(float(line.iloc[-1]), 4),
        "signal":    round(float(sig.iloc[-1]),  4),
        "histogram": round(float(hist.iloc[-1]), 4),
    }


# ── Bearish MA ────────────────────────────────────────────────────────────────

def analyze_ma_bearish(df: pd.DataFrame) -> dict:
    """
    Price below key MAs = bearish structural context.
    +3 = below 200 MA (major trend broken)
    +3 = death cross active (50 MA < 200 MA)
    +1 = price between 50 and 200 MA (failed recovery)
    +2 = within 3% of 200 MA from below (testing broken support as resistance)
    """
    if len(df) < 200:
        return {"score": 0, "note": "Insufficient history for 200 MA",
                "ma50": None, "ma200": None}

    close  = df["Close"]
    ma50   = float(close.rolling(50).mean().iloc[-1])
    ma200  = float(close.rolling(200).mean().iloc[-1])
    cur    = float(close.iloc[-1])

    score  = 0
    notes  = []

    if cur < ma200:
        score += 3
        notes.append(f"Below 200 MA ${ma200:.2f} — major trend broken")

    if ma50 < ma200:
        score += 3
        notes.append(f"Death Cross active (50 MA ${ma50:.2f} < 200 MA ${ma200:.2f})")

    if cur < ma50 and cur > ma200:
        score += 1
        notes.append(f"Between 50 MA (${ma50:.2f}) and 200 MA (${ma200:.2f}) — failed recovery")

    pct_from_200 = (cur - ma200) / ma200 * 100
    # Only score as bearish if stock was recently BELOW the 200 MA (failed recovery attempt)
    recently_below = bool(df["Close"].iloc[-20:-1].min() < ma200)
    if 0 < pct_from_200 < 3 and cur > ma200 and recently_below:
        score += 2
        notes.append(f"Just above 200 MA +{pct_from_200:.1f}% — testing broken support as resistance")

    return {
        "score": min(score, 7),
        "note":  " | ".join(notes) or f"Price ${cur:.2f} vs 200 MA ${ma200:.2f}",
        "ma50":  round(ma50,  2),
        "ma200": round(ma200, 2),
        "pct_from_200": round(pct_from_200, 2),
    }


# ── BSL Sweep (bearish liquidity sweep) ──────────────────────────────────────

def detect_bsl_sweep(df: pd.DataFrame,
                     tolerance: float = 0.003,
                     lookback: int = 25) -> dict:
    """
    BSL Sweep: price wicks above 2+ equal highs then closes back below.
    Smart money sweeps buyside liquidity, then distributes into the move.
    +5 = swept within last 10 candles
    +2 = swept within last 25 candles
    """
    recent = df.iloc[-(lookback + 10):]
    highs  = recent["High"].values
    closes = recent["Close"].values
    n      = len(highs)

    score = 0
    note  = "No BSL sweep detected"
    sweep_price = None

    for i in range(n - 1):
        for j in range(i + 2, min(i + 16, n - 1)):
            if abs(highs[i] - highs[j]) / highs[i] > tolerance:
                continue
            bsl = (highs[i] + highs[j]) / 2
            for k in range(j + 1, n):
                if highs[k] > bsl and closes[k] < bsl:
                    days_ago        = n - 1 - k
                    candidate_score = 5 if days_ago <= 10 else 2
                    if candidate_score > score:
                        score       = candidate_score
                        sweep_price = round(bsl, 2)
                        note = (
                            f"BSL swept at ${sweep_price:.2f} ({days_ago}d ago) — "
                            f"faked buyers out, closed below"
                        )

    return {"score": score, "note": note, "sweep_price": sweep_price}


# ── Bearish FVG ───────────────────────────────────────────────────────────────

def detect_bearish_fvg(df: pd.DataFrame) -> dict:
    """
    Bearish FVG above current price acts as overhead resistance / magnet pulling price down.
    +3 = current price sitting inside or just below a bearish FVG
    +1 = unfilled bearish FVG overhead (target zone)
    """
    current = float(df["Close"].iloc[-1])
    gaps    = []

    for i in range(1, len(df) - 1):
        prev_low  = float(df["Low"].iloc[i - 1])
        next_high = float(df["High"].iloc[i + 1])
        if prev_low > next_high:
            gaps.append({
                "top":    prev_low,
                "bottom": next_high,
                "date":   df.index[i],
            })

    # Mark filled
    for g in gaps:
        subseq  = df[df.index > g["date"]]
        g["filled"] = bool((subseq["High"] >= g["top"]).any())

    unfilled = [g for g in gaps if not g["filled"] and g["bottom"] >= current]

    if not unfilled:
        return {"score": 0, "note": "No bearish FVG above price", "fvg_top": None}

    nearest = min(unfilled, key=lambda g: g["bottom"] - current)
    dist    = nearest["bottom"] - current

    if dist / current < 0.02:
        score = 3
        note  = f"Inside bearish FVG (${nearest['bottom']:.2f}–${nearest['top']:.2f}) — overhead supply"
    else:
        score = 1
        note  = f"Bearish FVG overhead at ${nearest['bottom']:.2f}–${nearest['top']:.2f} (+{dist/current*100:.1f}%)"

    return {"score": score, "note": note, "fvg_top": round(nearest["top"], 2),
            "fvg_bottom": round(nearest["bottom"], 2)}


# ── Bearish BOS ───────────────────────────────────────────────────────────────

def detect_bearish_bos(df: pd.DataFrame) -> dict:
    """
    Bearish BOS: close below most recent swing low = structural breakdown.
    CHoCH: first bearish BOS after an uptrend = high-conviction reversal.
    +4 = bearish BOS confirmed
    +2 bonus = CHoCH (first in new direction)
    """
    lows = _swing_lows(df.iloc[-60:], lookback=5)
    if not lows:
        return {"score": 0, "note": "No swing lows identified", "bos_level": None}

    last_sl   = lows[-1][1]
    cur_close = float(df["Close"].iloc[-1])

    if cur_close >= last_sl:
        return {"score": 0, "note": f"Above swing low ${last_sl:.2f} — no BOS", "bos_level": None}

    # Check if this is the first breakdown (CHoCH)
    all_highs  = _swing_highs(df.iloc[-120:], lookback=5)
    prev_trend_up = len(all_highs) >= 2 and all_highs[-1][1] > all_highs[-2][1]

    score = 4
    note  = f"Bearish BOS: close ${cur_close:.2f} below swing low ${last_sl:.2f}"
    if prev_trend_up:
        score = 6
        note  = f"Bearish CHoCH: first breakdown in uptrend below ${last_sl:.2f} — high conviction"

    return {"score": score, "note": note, "bos_level": round(last_sl, 2)}


# ── Bearish candlestick patterns ──────────────────────────────────────────────

def analyze_bearish_candles(df: pd.DataFrame, support_levels: list = None) -> dict:
    """
    Detect bearish reversal patterns on the most recent 5 candles.
    Patterns near resistance score higher.
    """
    support_levels = support_levels or []
    patterns_found = []
    total_score    = 0

    def _near_resistance(price):
        if not support_levels:
            return False
        return any(abs(price - lvl) / price < 0.03 for lvl in support_levels)

    tail_df    = df.iloc[-5:]
    tail_dates = [str(d)[:10] for d in tail_df.index]
    tail       = tail_df.reset_index(drop=True)

    for i in range(len(tail)):
        o  = float(tail["Open"].iloc[i])
        h  = float(tail["High"].iloc[i])
        l  = float(tail["Low"].iloc[i])
        c  = float(tail["Close"].iloc[i])
        body = abs(c - o)

        if i == 0:
            continue

        po = float(tail["Open"].iloc[i - 1])
        ph = float(tail["High"].iloc[i - 1])
        pl = float(tail["Low"].iloc[i - 1])
        pc = float(tail["Close"].iloc[i - 1])
        prev_body = abs(pc - po)

        bull_prev = pc > po
        bear_now  = c < o

        near = _near_resistance(h)
        mult = 1.2 if near else 1.0

        # Evening Star (3-candle): big bull → small star → big bear closing below midpoint
        if i >= 2:
            p2o = float(tail["Open"].iloc[i - 2])
            p2c = float(tail["Close"].iloc[i - 2])
            p2body = abs(p2c - p2o)
            star_body = abs(pc - po)
            if (p2c > p2o and                          # candle i-2 bullish
                    star_body < p2body * 0.3 and       # small body star
                    bear_now and                       # current bearish
                    c < (p2o + p2c) / 2):             # closes below i-2 midpoint
                score = int(4 * mult)
                total_score += score
                patterns_found.append({"name": "Evening Star", "score": score, "bar": i,
                                       "candle_date": tail_dates[i - 2], "candle_span": 3})
                continue

        # Bearish Engulfing
        if bull_prev and bear_now and o >= pc and c <= po and body > prev_body:
            score = int(3 * mult)
            total_score += score
            patterns_found.append({"name": "Bearish Engulfing", "score": score, "bar": i,
                                   "candle_date": tail_dates[i], "candle_span": 1})
            continue

        # Shooting Star: small body near low, upper wick ≥ 2× body, minimal lower wick
        upper_wick = h - max(o, c)
        lower_wick = min(o, c) - l
        if body > 0 and upper_wick >= 2 * body and lower_wick <= body * 0.3 and bear_now:
            score = int(3 * mult)
            total_score += score
            patterns_found.append({"name": "Shooting Star", "score": score, "bar": i,
                                   "candle_date": tail_dates[i], "candle_span": 1})
            continue

        # Bearish Harami: small bear inside larger bull
        if bull_prev and bear_now and o <= pc and c >= po and body < prev_body * 0.6:
            score = int(2 * mult)
            total_score += score
            patterns_found.append({"name": "Bearish Harami", "score": score, "bar": i,
                                   "candle_date": tail_dates[i], "candle_span": 1})

        # Dark Cloud Cover: bull prev, bear opens above prior high, closes below midpoint
        if bull_prev and bear_now and o > ph and c < (po + pc) / 2:
            score = int(2 * mult)
            total_score += score
            patterns_found.append({"name": "Dark Cloud Cover", "score": score, "bar": i,
                                   "candle_date": tail_dates[i], "candle_span": 1})

        # Gravestone Doji: open ≈ close ≈ low, long upper wick
        if body < (h - l) * 0.1 and upper_wick > lower_wick * 3:
            score = int(2 * mult)
            total_score += score
            patterns_found.append({"name": "Gravestone Doji", "score": score, "bar": i,
                                   "candle_date": tail_dates[i], "candle_span": 1})

    top_pattern = max(patterns_found, key=lambda p: p["score"]) if patterns_found else None
    note = (f"{top_pattern['name']} ({'+'+str(top_pattern['score'])} pts)" if top_pattern
            else "No bearish reversal patterns")

    return {
        "score":    min(total_score, 8),
        "note":     note,
        "patterns": patterns_found,
    }


# ── Bearish momentum (lower highs + lower lows) ───────────────────────────────

def analyze_bearish_momentum(df: pd.DataFrame) -> dict:
    """
    Sequence of lower highs + lower lows = confirmed downtrend structure.
    +2 = LH + LL sequence confirmed
    +1 = one of the two
    """
    if len(df) < 20:
        return {"score": 0, "note": "Insufficient data", "trend": "unknown"}

    recent = df.iloc[-20:]
    highs  = recent["High"].rolling(5).max()
    lows   = recent["Low"].rolling(5).min()

    lh = (highs.iloc[-1] < highs.iloc[-10]) and (highs.iloc[-5] < highs.iloc[-15])
    ll = (lows.iloc[-1]  < lows.iloc[-10])  and (lows.iloc[-5]  < lows.iloc[-15])

    if lh and ll:
        return {"score": 2, "note": "Lower Highs + Lower Lows — confirmed downtrend", "trend": "down"}
    if lh:
        return {"score": 1, "note": "Lower Highs forming — distribution structure", "trend": "weakening"}
    if ll:
        return {"score": 1, "note": "Lower Lows forming — demand failing", "trend": "weakening"}
    return {"score": 0, "note": "No clear downtrend structure", "trend": "mixed"}


# ── Bearish volume confirmation ───────────────────────────────────────────────

def analyze_volume_bearish(df: pd.DataFrame) -> dict:
    """Volume surge on a bearish candle = institutional distribution."""
    cur  = float(df["Volume"].iloc[-1])
    avg  = float(df["Volume"].iloc[-20:].mean())
    if avg <= 0:
        return {"score": 0, "note": "Volume unavailable", "ratio": None}
    ratio   = cur / avg
    bearish = float(df["Close"].iloc[-1]) < float(df["Open"].iloc[-1])
    if ratio >= 1.5 and bearish:
        score = 2
        note  = f"Volume {ratio:.1f}× avg on bearish candle — institutional selling"
    elif ratio >= 1.2 and bearish:
        score = 1
        note  = f"Above-average volume {ratio:.1f}× on bearish candle"
    else:
        score = 0
        note  = f"Volume {ratio:.1f}× avg"
    return {"score": score, "note": note, "ratio": round(ratio, 2)}


# ── Master bearish signal runner ──────────────────────────────────────────────

def run_bearish_signals(df: pd.DataFrame, options_data: dict = None) -> dict:
    """
    Compute all bearish daily signals. Returns raw scores dict + detail.
    """
    options_data = options_data or {}

    # Resistance levels for candle context (52W high, recent swing highs)
    h52  = float(df["High"].tail(252).max()) if len(df) >= 252 else float(df["High"].max())
    lows = _swing_lows(df.iloc[-60:], lookback=5)
    # Use swing highs as resistance for candle proximity check
    highs_list = _swing_highs(df.iloc[-60:], lookback=5)
    resistance_levels = [h[1] for h in highs_list] + [h52]

    rsi  = analyze_rsi_bearish(df)
    macd = analyze_macd_bearish(df)
    ma   = analyze_ma_bearish(df)
    mom  = analyze_bearish_momentum(df)
    bsl  = detect_bsl_sweep(df)
    fvg  = detect_bearish_fvg(df)
    bos  = detect_bearish_bos(df)
    cnd  = analyze_bearish_candles(df, support_levels=resistance_levels)
    vol  = analyze_volume_bearish(df)

    raw = {
        "rsi_bear":    rsi["score"],
        "macd_bear":   macd["score"],
        "ma_bear":     ma["score"],
        "mom_bear":    mom["score"],
        "bsl_sweep":   bsl["score"],
        "bearish_fvg": fvg["score"],
        "bearish_bos": bos["score"],
        "bear_candles":cnd["score"],
        "vol_bear":    vol["score"],
    }

    signals = {
        "rsi":   rsi,
        "macd":  macd,
        "ma":    ma,
        "mom":   mom,
        "bsl":   bsl,
        "fvg":   fvg,
        "bos":   bos,
        "candles": cnd,
        "volume": vol,
    }

    return {"raw": raw, "signals": signals}
