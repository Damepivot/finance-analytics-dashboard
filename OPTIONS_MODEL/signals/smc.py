"""ICT/SMC signals: AMD phases, Liquidity Sweeps, FVG, Break of Structure, Price Gaps."""

import numpy as np
import pandas as pd


def _swing_points(df: pd.DataFrame, lookback: int = 5):
    highs, lows = [], []
    n = len(df)
    for i in range(lookback, n - lookback):
        window_h = df["High"].iloc[i - lookback: i + lookback + 1]
        window_l = df["Low"].iloc[i - lookback: i + lookback + 1]
        if df["High"].iloc[i] == window_h.max():
            highs.append((df.index[i], float(df["High"].iloc[i])))
        if df["Low"].iloc[i] == window_l.min():
            lows.append((df.index[i], float(df["Low"].iloc[i])))
    return highs, lows


def detect_amd_phase(df: pd.DataFrame) -> dict:
    """
    ICT AMD: Accumulation → Manipulation (Judas Swing) → Distribution.
    Scored on the most advanced confirmed phase.
    """
    if len(df) < 35:
        return {"score": 0, "phase": "Insufficient data", "note": ""}

    tr = pd.concat([
        df["High"] - df["Low"],
        (df["High"] - df["Close"].shift(1)).abs(),
        (df["Low"]  - df["Close"].shift(1)).abs(),
    ], axis=1).max(axis=1)
    recent_atr = tr.iloc[-15:-5].mean()
    older_atr  = tr.iloc[-35:-15].mean()
    atr_narrowing = recent_atr < older_atr * 0.82

    recent_vol = df["Volume"].iloc[-15:-5].mean()
    older_vol = df["Volume"].iloc[-35:-15].mean()
    vol_declining = recent_vol < older_vol * 0.9 if older_vol > 0 else False

    score = 0
    phase = "No AMD signal"
    note = ""

    if atr_narrowing and vol_declining:
        score = 2
        phase = "Accumulation"
        note = "Narrowing range + declining volume — smart money accumulating"

    # Manipulation: wick below a recent swing low that closed above it (Judas Swing)
    _, recent_lows = _swing_points(df.iloc[-40:], lookback=3)
    if recent_lows:
        last_ssl = recent_lows[-1][1]
        last_10 = df.iloc[-10:]
        sweeps = last_10[(last_10["Low"] < last_ssl) & (last_10["Close"] > last_ssl)]
        if not sweeps.empty:
            phase = "Manipulation Complete"
            score = 5
            note = (
                f"Judas Swing: wick below ${last_ssl:.2f}, closed above — "
                f"classic ICT manipulation"
            )

    # Distribution: BOS up after manipulation
    highs, _ = _swing_points(df.iloc[-60:], lookback=5)
    if highs and phase == "Manipulation Complete":
        last_sh = highs[-1][1]
        if float(df["Close"].iloc[-1]) > last_sh:
            score = 7
            phase = "Distribution (Active)"
            note = (
                f"Full AMD cycle: BOS above ${last_sh:.2f} after Judas Swing — "
                f"distribution phase in progress"
            )

    return {"score": score, "phase": phase, "note": note}


def detect_liquidity_sweeps(df: pd.DataFrame,
                             tolerance: float = 0.003,
                             lookback: int = 25) -> dict:
    """
    SSL Sweep: price wicks below 2+ equal lows then closes back above.
    Strongest single signal when recent (≤10 candles ago).
    """
    recent = df.iloc[-(lookback + 10):]
    lows = recent["Low"].values
    closes = recent["Close"].values
    n = len(lows)

    score = 0
    note = "No liquidity sweep detected"
    sweep_price = None

    for i in range(n - 1):
        for j in range(i + 2, min(i + 16, n - 1)):
            # Equal lows within tolerance
            if abs(lows[i] - lows[j]) / lows[i] > tolerance:
                continue
            ssl = (lows[i] + lows[j]) / 2

            # Check post-j candles for a sweep
            for k in range(j + 1, n):
                if lows[k] < ssl and closes[k] > ssl:
                    days_ago = n - 1 - k
                    candidate_score = 5 if days_ago <= 10 else 2
                    if candidate_score > score:
                        score = candidate_score
                        sweep_price = round(ssl, 2)
                        note = (
                            f"SSL swept at ${sweep_price:.2f} "
                            f"({days_ago}d ago) — closed above"
                        )

    return {"score": score, "note": note, "sweep_price": sweep_price}


def detect_fvg(df: pd.DataFrame) -> dict:
    """
    Bullish FVG: gap where candle[i-1].High < candle[i+1].Low.
    Score if current price is inside or just above an unfilled FVG.
    """
    current = float(df["Close"].iloc[-1])
    fvgs = []

    for i in range(1, len(df) - 1):
        prev_high = float(df["High"].iloc[i - 1])
        next_low = float(df["Low"].iloc[i + 1])
        prev_low = float(df["Low"].iloc[i - 1])
        next_high = float(df["High"].iloc[i + 1])

        if prev_high < next_low:
            fvgs.append({
                "type": "bullish",
                "top": next_low,
                "bottom": prev_high,
                "date": df.index[i],
                "filled": False,
            })
        elif prev_low > next_high:
            fvgs.append({
                "type": "bearish",
                "top": prev_low,
                "bottom": next_high,
                "date": df.index[i],
                "filled": False,
            })

    # Mark filled FVGs
    for fvg in fvgs:
        subsequent = df[df.index > fvg["date"]]
        if fvg["type"] == "bullish":
            fvg["filled"] = bool((subsequent["Low"] <= fvg["bottom"]).any())
        else:
            fvg["filled"] = bool((subsequent["High"] >= fvg["top"]).any())

    unfilled_bullish = [f for f in fvgs if f["type"] == "bullish" and not f["filled"]]

    # Price sitting in or just above a bullish FVG (within 3%)
    inside = [f for f in unfilled_bullish
              if f["bottom"] <= current <= f["top"]]
    nearby = [f for f in unfilled_bullish
              if f["top"] < current <= f["top"] * 1.05]

    score = 0
    note = "No relevant FVG"
    active = None

    if inside:
        active = inside[-1]
        score = 3
        note = (
            f"Price in bullish FVG ${active['bottom']:.2f}–${active['top']:.2f} "
            f"(acting as support)"
        )
    elif nearby:
        active = sorted(nearby, key=lambda x: current - x["top"])[0]
        score = 1
        note = f"Unfilled bullish FVG below at ${active['bottom']:.2f}–${active['top']:.2f}"

    return {
        "score": score,
        "note": note,
        "active_fvg": active,
        "all_fvgs": fvgs,
    }


def detect_equal_lows(df: pd.DataFrame,
                      lookback: int = 30,
                      tolerance: float = 0.003) -> dict:
    """
    Fresh SSL pool: 2+ equal lows within tolerance that haven't been swept.
    Leading signal — fires BEFORE the sweep, not after. Price will be drawn to
    this liquidity pool, triggering retail stops before reversing.
    """
    if len(df) < lookback + 5:
        return {"score": 0, "note": "Insufficient data", "pool_level": None, "touches": 0}

    recent = df.iloc[-lookback:]
    current = float(df["Close"].iloc[-1])
    lows_arr = recent["Low"].values.astype(float)

    used = [False] * len(lows_arr)
    clusters = []
    for i in range(len(lows_arr)):
        if used[i]:
            continue
        base = lows_arr[i]
        group = [base]
        for j in range(i + 1, len(lows_arr)):
            if not used[j] and abs(lows_arr[j] - base) / base < tolerance:
                group.append(lows_arr[j])
                used[j] = True
        if len(group) >= 2:
            clusters.append({"level": float(np.mean(group)), "count": len(group)})

    # Only fresh pools: still below current price (not yet swept)
    pools = [c for c in clusters if c["level"] < current * 0.995]

    if not pools:
        return {"score": 0, "note": "No unfilled equal lows", "pool_level": None, "touches": 0}

    # Prefer: most touches, then closest to price (highest magnetic pull)
    best = max(pools, key=lambda x: x["count"] * 3 + (1 if x["level"] > current * 0.92 else 0))

    score = 3 if best["count"] >= 3 else 2
    return {
        "score": score,
        "pool_level": round(best["level"], 2),
        "touches": best["count"],
        "note": f"SSL pool at ${best['level']:.2f} ({best['count']} equal lows) — sweep pending",
    }


def detect_bos(df: pd.DataFrame) -> dict:
    """
    Bullish BOS: close above most recent swing high.
    CHoCH (Change of Character): first BOS after series of lower highs.
    """
    if len(df) < 20:
        return {"score": 0, "note": "Insufficient data", "type": None,
                "resistance_target": None, "last_swing_high": None}

    highs, lows = _swing_points(df.iloc[-80:], lookback=5)
    if not highs:
        return {"score": 0, "note": "No swing highs detected", "type": None,
                "resistance_target": None, "last_swing_high": None}

    current = float(df["Close"].iloc[-1])
    last_sh = highs[-1][1]

    if current <= last_sh:
        pct_away = (last_sh - current) / current * 100
        return {
            "score": 0,
            "note": f"No BOS — resistance at ${last_sh:.2f} ({pct_away:.1f}% away)",
            "type": None,
            "resistance_target": round(last_sh, 2),
            "last_swing_high": round(last_sh, 2),
        }

    # BOS confirmed
    prev_lows = [l[1] for l in lows[-4:]]
    descending_lows = (
        len(prev_lows) >= 2 and
        all(prev_lows[i] > prev_lows[i + 1] for i in range(len(prev_lows) - 1))
    )
    is_choch = descending_lows

    if is_choch:
        score = 6
        bos_type = "CHoCH"
        note = (
            f"CHoCH: First bullish BOS above ${last_sh:.2f} after descending lows — "
            f"high-conviction reversal signal"
        )
    else:
        score = 4
        bos_type = "BOS"
        note = f"Bullish BOS above ${last_sh:.2f} — structure broken to upside"

    # Next resistance = next swing high above current price
    above_highs = [h[1] for h in highs if h[1] > current]
    resistance = above_highs[0] if above_highs else round(current * 1.06, 2)

    return {
        "score": score,
        "note": note,
        "type": bos_type,
        "resistance_target": round(resistance, 2),
        "last_swing_high": round(last_sh, 2),
    }


def detect_price_gaps(df: pd.DataFrame,
                      lookback: int = 252,
                      min_gap_pct: float = 0.4) -> dict:
    """
    Detect open (unfilled) inter-session price gaps on the daily chart.

    A gap exists when today's open does not overlap with yesterday's close:
      Gap up:   open[i] > close[i-1]  →  unfilled zone = (close[i-1], open[i])
      Gap down: open[i] < close[i-1]  →  unfilled zone = (open[i], close[i-1])

    Gaps below current price:
      Bullish lens → support zone; price near gap = optimal entry
      Bearish lens → downside magnet; unfilled gaps attract price

    Gaps above current price:
      Bullish lens → breakout target / overhead resistance
      Bearish lens → overhead supply preventing a bounce

    Scoring
    -------
    bullish_score (0–4): for swing / LEAP tracks
      +4  price sitting within 2% ABOVE an open gap below (at gap support)
      +3  open gap 2–6% below (structural support in swing range)
      +2  open gap 6–15% below (long-term LEAP support reference)
      +1  open gap above: acts as resistance / overhead target
      Bonus +1 if 3+ unfilled gaps stacked below

    bearish_score (0–5): for put swing track
      +4  open gap below within 5% (strong near-term magnet)
      +3  open gap below 5–15%
      +2  open gap below 15–25%
      Bonus +1 if 3+ unfilled gaps stacked below (strong magnetic pull)
    """
    if len(df) < 20:
        empty = {"bullish_score": 0, "bearish_score": 0, "score": 0,
                 "gaps_below": [], "gaps_above": [], "note": "Insufficient data"}
        return empty

    closes = df["Close"].values.astype(float)
    opens  = df["Open"].values.astype(float)
    highs  = df["High"].values.astype(float)
    lows   = df["Low"].values.astype(float)
    n      = len(df)
    start  = max(1, n - lookback)

    gaps = []
    for i in range(start, n):
        prev_close = closes[i - 1]
        curr_open  = opens[i]
        if prev_close <= 0:
            continue
        gap_pct = (curr_open - prev_close) / prev_close * 100

        if abs(gap_pct) < min_gap_pct:
            continue

        if gap_pct > 0:
            zone_lo, zone_hi = prev_close, curr_open
            direction = "up"
        else:
            zone_lo, zone_hi = curr_open, prev_close
            direction = "down"

        # Check if filled by any subsequent candle
        filled = False
        for j in range(i, n):
            if lows[j] <= zone_lo and highs[j] >= zone_hi:
                filled = True
                break

        if not filled:
            gaps.append({
                "direction": direction,
                "lo": round(zone_lo, 2),
                "hi": round(zone_hi, 2),
                "pct": round(abs(gap_pct), 2),
                "date": str(df.index[i])[:10],
            })

    current = closes[-1]
    gaps_below = sorted([g for g in gaps if g["hi"] < current],
                        key=lambda g: g["hi"], reverse=True)   # nearest first
    gaps_above = sorted([g for g in gaps if g["lo"] > current],
                        key=lambda g: g["lo"])                  # nearest first

    # ── Bullish score ──────────────────────────────────────────────────────────
    bullish_score = 0
    bull_note = "No open gaps near current price"

    if gaps_below:
        nearest = gaps_below[0]
        dist_pct = (current - nearest["hi"]) / current * 100

        if dist_pct <= 2.0:
            bullish_score = 4
            bull_note = (f"Price sitting at open gap support "
                         f"${nearest['lo']}–${nearest['hi']} ({dist_pct:.1f}% below) — "
                         f"high-probability bounce zone")
        elif dist_pct <= 6.0:
            bullish_score = 3
            bull_note = (f"Open gap ${nearest['lo']}–${nearest['hi']} "
                         f"({dist_pct:.1f}% below) — structural support in swing range")
        elif dist_pct <= 15.0:
            bullish_score = 2
            bull_note = (f"Open gap ${nearest['lo']}–${nearest['hi']} "
                         f"({dist_pct:.1f}% below) — LEAP structural support")
        else:
            bullish_score = 1
            bull_note = (f"Distant open gap ${nearest['lo']}–${nearest['hi']} "
                         f"({dist_pct:.1f}% below) — long-term reference only")

        if len(gaps_below) >= 3 and bullish_score < 4:
            bullish_score = min(bullish_score + 1, 4)
            bull_note += f" | {len(gaps_below)} stacked open gaps below"

    elif gaps_above:
        nearest_up = gaps_above[0]
        dist_up = (nearest_up["lo"] - current) / current * 100
        bullish_score = 1
        bull_note = (f"Open gap above ${nearest_up['lo']}–${nearest_up['hi']} "
                     f"(+{dist_up:.1f}%) — upside target / overhead resistance")

    # ── Bearish score ──────────────────────────────────────────────────────────
    bearish_score = 0
    bear_note = "No open gaps below acting as magnets"

    if gaps_below:
        nearest = gaps_below[0]
        dist_pct = (current - nearest["hi"]) / current * 100

        if dist_pct <= 5.0:
            bearish_score = 4
            bear_note = (f"Open gap ${nearest['lo']}–${nearest['hi']} "
                         f"only {dist_pct:.1f}% below — strong near-term downside magnet")
        elif dist_pct <= 15.0:
            bearish_score = 3
            bear_note = (f"Open gap ${nearest['lo']}–${nearest['hi']} "
                         f"{dist_pct:.1f}% below — likely put trade target")
        elif dist_pct <= 25.0:
            bearish_score = 2
            bear_note = (f"Open gap ${nearest['lo']}–${nearest['hi']} "
                         f"{dist_pct:.1f}% below — longer-term fill target")

        if len(gaps_below) >= 3 and bearish_score > 0:
            bearish_score = min(bearish_score + 1, 5)
            bear_note += f" | {len(gaps_below)} stacked gaps below — layered magnetic pull"

    return {
        "bullish_score": bullish_score,
        "bearish_score": bearish_score,
        "score":         bullish_score,   # default key used by swing/LEAP call path
        "gaps_below":    gaps_below[:5],
        "gaps_above":    gaps_above[:5],
        "bull_note":     bull_note,
        "bear_note":     bear_note,
        "note":          bull_note,       # default note used by call path
    }
