"""
Intraday momentum signals for the day trading screen.
Data window: 1 trading day only (today's 5-min bars + yesterday's close for gap).
No daily/weekly history used — day trades live and die on what is happening NOW.

Signal philosophy: day trading rewards momentum confirmation, not reversal anticipation.
Every signal looks for a move ALREADY in progress, not a setup waiting to trigger.
  — ORB breakout: the range broke, you're joining the trend
  — VWAP reclaim: price crossed above institutional benchmark
  — Volume surge: institutional participation confirmed NOW
  — Relative strength: outperforming the market intraday
  — Gap: how the day opened vs yesterday's close
  — Premarket strength: opened above yesterday's high (power gap)
"""

import numpy as np
import pandas as pd
import yfinance as yf
from datetime import datetime, timedelta


# ── Data fetching ─────────────────────────────────────────────────────────────

def fetch_intraday(ticker: str, interval: str = "5m", period: str = "1d") -> pd.DataFrame:
    """Fetch intraday bars. Default: today's session only."""
    t  = yf.Ticker(ticker)
    df = t.history(period=period, interval=interval, prepost=False)
    if df.empty:
        raise ValueError(f"No intraday data for {ticker}")
    if df.index.tz is not None:
        df.index = df.index.tz_convert("America/New_York")
    return df[["Open", "High", "Low", "Close", "Volume"]].dropna()


def fetch_premarket_1m(ticker: str) -> pd.DataFrame:
    """Fetch today's pre-market 1-min bars (4:00–9:29 ET)."""
    t  = yf.Ticker(ticker)
    df = t.history(period="1d", interval="1m", prepost=True)
    if df.empty:
        return pd.DataFrame()
    if df.index.tz is not None:
        df.index = df.index.tz_convert("America/New_York")
    last_date = df.index[-1].date()
    df = df[df.index.date == last_date]
    market_open = df.index[0].replace(hour=9, minute=30, second=0, microsecond=0)
    return df[df.index < market_open][["Open", "High", "Low", "Close", "Volume"]].dropna()


def _today_session(df: pd.DataFrame) -> pd.DataFrame:
    """Filter to current (or most recent) trading session bars only."""
    if df.empty:
        return df
    last_date = df.index[-1].date()
    return df[df.index.date == last_date].copy()


# ── VWAP ──────────────────────────────────────────────────────────────────────

def compute_vwap(df: pd.DataFrame) -> pd.Series:
    """Session VWAP: cumulative (typical price × volume) / cumulative volume."""
    tp   = (df["High"] + df["Low"] + df["Close"]) / 3
    cvol = df["Volume"].cumsum()
    return (tp * df["Volume"]).cumsum() / cvol.replace(0, np.nan)


def analyze_vwap(df_today: pd.DataFrame) -> dict:
    """
    Score VWAP position and recent cross.
    +4 = just crossed above VWAP (bullish reclaim, strongest intraday signal)
    +3 = well above VWAP (>0.5%)
    +2 = just above VWAP (<0.5%)
    +0 = below VWAP (bearish bias)
    """
    if len(df_today) < 3:
        return {"score": 0, "note": "Insufficient bars", "vwap": None, "pct_from_vwap": None}

    vwap  = compute_vwap(df_today)
    cur   = float(df_today["Close"].iloc[-1])
    vwap_now = float(vwap.iloc[-1])

    if pd.isna(vwap_now) or vwap_now <= 0:
        return {"score": 0, "note": "VWAP unavailable", "vwap": None, "pct_from_vwap": None}

    pct   = (cur - vwap_now) / vwap_now * 100

    # Detect recent cross: was below VWAP 2 bars ago, now above
    recently_crossed = False
    if len(df_today) >= 3:
        prev_close = float(df_today["Close"].iloc[-2])
        prev_vwap  = float(vwap.iloc[-2])
        recently_crossed = (prev_close < prev_vwap) and (cur > vwap_now)

    if recently_crossed:
        score, note = 4, f"VWAP reclaim — just crossed above ${vwap_now:.2f} (strong momentum signal)"
    elif pct > 0.5:
        score, note = 3, f"Above VWAP +{pct:.1f}% (${vwap_now:.2f}) — bullish intraday bias"
    elif pct > 0:
        score, note = 2, f"Just above VWAP +{pct:.2f}% — holding bullish side"
    else:
        score, note = 0, f"Below VWAP {pct:.1f}% — bearish intraday bias, wait for reclaim"

    return {"score": score, "note": note, "vwap": round(vwap_now, 2), "pct_from_vwap": round(pct, 2)}


# ── Opening Range Breakout ────────────────────────────────────────────────────

def analyze_orb(df_today: pd.DataFrame, orb_minutes: int = 30) -> dict:
    """
    ORB: first 30 minutes sets the range. Breakout above = high-probability bullish.
    +5 = strong confirmed breakout (>1% above ORB high, volume surging)
    +4 = clean breakout (>0.3% above ORB high)
    +2 = approaching ORB high (<0.5% below it)
    +0 = inside range or below ORB low
    """
    n_bars = max(1, orb_minutes // 5)
    if len(df_today) < n_bars:
        return {"score": 0, "note": "Market just opened — ORB forming",
                "orb_high": None, "orb_low": None}

    orb_high = float(df_today["High"].iloc[:n_bars].max())
    orb_low  = float(df_today["Low"].iloc[:n_bars].min())
    cur      = float(df_today["Close"].iloc[-1])

    pct_above = (cur - orb_high) / orb_high * 100
    pct_below_high = (orb_high - cur) / orb_high * 100

    if pct_above > 1.0:
        score = 5
        note  = f"Strong ORB breakout: +{pct_above:.1f}% above range high ${orb_high:.2f}"
    elif pct_above > 0.3:
        score = 4
        note  = f"ORB breakout: +{pct_above:.1f}% above ${orb_high:.2f}"
    elif pct_above > 0:
        score = 3
        note  = f"Just broke ORB high ${orb_high:.2f} (+{pct_above:.2f}%) — watch for confirmation"
    elif pct_below_high < 0.5:
        score = 2
        note  = f"Approaching ORB high ${orb_high:.2f} ({pct_below_high:.1f}% below) — coiling"
    elif cur < orb_low:
        pct_below_low = (orb_low - cur) / orb_low * 100
        score = 0
        note  = f"Below ORB low ${orb_low:.2f} (-{pct_below_low:.1f}%) — bearish breakdown"
    else:
        score = 0
        note  = f"Inside ORB range (${orb_low:.2f}–${orb_high:.2f}) — no breakout yet"

    return {"score": score, "note": note, "orb_high": round(orb_high, 2), "orb_low": round(orb_low, 2),
            "pct_above_high": round(pct_above, 2)}


# ── Intraday momentum ─────────────────────────────────────────────────────────

def analyze_intraday_momentum(df_today: pd.DataFrame) -> dict:
    """
    Consecutive bullish candles + RSI on 5-min chart.
    +3 = 3+ consecutive bullish candles + RSI > 60
    +2 = 2 consecutive bullish + positive trend
    +1 = mixed but leaning bullish
    +0 = bearish momentum
    """
    if len(df_today) < 5:
        return {"score": 0, "note": "Insufficient bars", "rsi_5m": None, "consecutive_bull": 0}

    close = df_today["Close"]
    opens = df_today["Open"]

    # Count consecutive bullish 5-min candles from the right
    consecutive = 0
    for i in range(len(df_today) - 1, -1, -1):
        if float(close.iloc[i]) > float(opens.iloc[i]):
            consecutive += 1
        else:
            break

    # RSI on 5-min
    delta = close.diff()
    ag = delta.clip(lower=0).ewm(com=13, min_periods=14, adjust=False).mean()
    al = (-delta).clip(lower=0).ewm(com=13, min_periods=14, adjust=False).mean()
    rs = ag / al.replace(0, np.nan)
    rsi_series = 100 - 100 / (1 + rs)
    rsi_val = float(rsi_series.iloc[-1]) if pd.notna(rsi_series.iloc[-1]) else 50.0

    # 5-bar price trend (slope)
    recent = close.iloc[-5:].values.astype(float)
    slope  = float(np.polyfit(range(len(recent)), recent, 1)[0])
    trending_up = slope > 0

    if consecutive >= 3 and rsi_val > 60:
        score = 3
        note  = f"{consecutive} consecutive bullish candles | 5m RSI {rsi_val:.0f} — strong momentum"
    elif consecutive >= 2 and trending_up:
        score = 2
        note  = f"{consecutive} consecutive bullish candles | 5m RSI {rsi_val:.0f}"
    elif consecutive >= 1 and rsi_val > 55:
        score = 1
        note  = f"Leaning bullish ({consecutive} bull candle) | 5m RSI {rsi_val:.0f}"
    else:
        score = 0
        note  = f"No bullish momentum | 5m RSI {rsi_val:.0f}"

    return {"score": score, "note": note, "rsi_5m": round(rsi_val, 1),
            "consecutive_bull": consecutive, "trending_up": trending_up}


# ── 5-min candlestick patterns ────────────────────────────────────────────────

def analyze_intraday_candles(df_today: pd.DataFrame) -> dict:
    """
    Detect bullish reversal candlestick patterns on the 5-min chart.
    Scores only when the pattern appears near a key intraday level (VWAP or ORB).

    Patterns detected:
      Bullish Engulfing   — current candle body fully engulfs prior bearish body
      Hammer              — small body near top, lower wick ≥ 2× body, minimal upper wick
      Morning Star        — 3-candle: big bear → small doji/star → bullish close >50% of candle 1
      Bullish Harami      — small bullish candle inside a larger bearish candle
      Dragonfly Doji      — open ≈ close near high, long lower wick

    Context gate: pattern scores double if it forms within 0.5% of VWAP or ORB high.

    +5 = Morning Star at VWAP/ORB (3-candle institutional reversal at key level)
    +4 = Bullish Engulfing at VWAP/ORB
    +3 = Hammer at VWAP/ORB  |  Morning Star away from level
    +2 = Engulfing away from level  |  Hammer away from level
    +1 = Harami or Doji at any level
    +0 = no pattern
    """
    no_sig = {"score": 0, "note": "No bullish candle pattern on 5m", "pattern": None, "at_level": False}

    if len(df_today) < 4:
        return {**no_sig, "note": "Too few bars to detect patterns"}

    o = df_today["Open"].values.astype(float)
    h = df_today["High"].values.astype(float)
    l = df_today["Low"].values.astype(float)
    c = df_today["Close"].values.astype(float)
    n = len(o)

    # VWAP for level context
    vwap = compute_vwap(df_today)
    vwap_now = float(vwap.iloc[-1]) if pd.notna(vwap.iloc[-1]) else None

    # ORB high (first 6 bars = 30 min)
    orb_bars = min(6, n)
    orb_high = float(df_today["High"].iloc[:orb_bars].max())
    cur = c[-1]

    def near_level(price):
        """Is price within 0.5% of VWAP or ORB high?"""
        if vwap_now and abs(price - vwap_now) / vwap_now < 0.005:
            return True, "VWAP"
        if abs(price - orb_high) / orb_high < 0.005:
            return True, "ORB"
        return False, None

    pattern = None
    at_level = False
    level_name = None

    i = n - 1  # most recent candle

    # ── Morning Star (3-candle) ─────────────────────────────────────────────
    if n >= 3:
        o1, h1, l1, c1 = o[i-2], h[i-2], l[i-2], c[i-2]  # big bearish
        o2, h2, l2, c2 = o[i-1], h[i-1], l[i-1], c[i-1]  # small star
        o3, h3, l3, c3 = o[i],   h[i],   l[i],   c[i]    # bullish candle
        body1 = abs(c1 - o1)
        body2 = abs(c2 - o2)
        body3 = abs(c3 - o3)
        midpoint1 = (o1 + c1) / 2
        if (c1 < o1 and               # candle 1 bearish
                body2 <= body1 * 0.4 and   # candle 2 small (star)
                c3 > o3 and               # candle 3 bullish
                c3 > midpoint1 and        # closes above midpoint of candle 1
                body3 >= body1 * 0.5):    # candle 3 substantial
            pattern = "Morning Star"
            at_level, level_name = near_level(l2)  # star formed near support

    # ── Bullish Engulfing ───────────────────────────────────────────────────
    if pattern is None and n >= 2:
        prev_o, prev_c = o[i-1], c[i-1]
        curr_o, curr_c = o[i],   c[i]
        if (prev_c < prev_o and          # prior candle bearish
                curr_c > curr_o and          # current candle bullish
                curr_o <= prev_c and         # opens at or below prior close
                curr_c >= prev_o):           # closes at or above prior open
            pattern = "Bullish Engulfing"
            at_level, level_name = near_level(curr_o)

    # ── Hammer ──────────────────────────────────────────────────────────────
    if pattern is None:
        body   = abs(c[i] - o[i])
        lo_wick = min(o[i], c[i]) - l[i]
        hi_wick = h[i] - max(o[i], c[i])
        if body > 0 and lo_wick >= 2.0 * body and hi_wick <= 0.5 * body:
            pattern = "Hammer"
            at_level, level_name = near_level(l[i])

    # ── Bullish Harami ───────────────────────────────────────────────────────
    if pattern is None and n >= 2:
        if (c[i-1] < o[i-1] and     # prior bearish
                c[i] > o[i] and         # current bullish
                o[i] > c[i-1] and       # current body inside prior
                c[i] < o[i-1]):
            pattern = "Harami"
            at_level, level_name = near_level(o[i])

    # ── Dragonfly Doji ───────────────────────────────────────────────────────
    if pattern is None:
        body    = abs(c[i] - o[i])
        rng     = h[i] - l[i]
        lo_wick = min(o[i], c[i]) - l[i]
        if rng > 0 and body / rng < 0.1 and lo_wick >= rng * 0.7:
            pattern = "Dragonfly Doji"
            at_level, level_name = near_level(l[i])

    if pattern is None:
        return no_sig

    level_str = f" at {level_name}" if at_level else ""

    if pattern == "Morning Star" and at_level:
        score = 5
    elif pattern == "Morning Star":
        score = 3
    elif pattern == "Bullish Engulfing" and at_level:
        score = 4
    elif pattern == "Bullish Engulfing":
        score = 2
    elif pattern == "Hammer" and at_level:
        score = 3
    elif pattern in ("Hammer", "Dragonfly Doji"):
        score = 2
    else:
        score = 1

    note = f"{pattern}{level_str} on 5m chart — bullish reversal signal"

    return {
        "score":    score,
        "note":     note,
        "pattern":  pattern,
        "at_level": at_level,
        "level":    level_name,
    }


# ── Intraday volume ───────────────────────────────────────────────────────────

def analyze_intraday_volume(df_today: pd.DataFrame, df_context: pd.DataFrame = None) -> dict:
    """
    Current 5-min bar volume vs recent average bar volume.
    +3 = current bar > 3× avg (institutional surge)
    +2 = 2–3× avg (elevated)
    +1 = 1.5–2× avg (above average)
    +0 = below average

    Also checks if today's cumulative volume is running above/below typical pace.
    """
    if len(df_today) < 3:
        return {"score": 0, "note": "Insufficient bars", "vol_ratio": None}

    # Last bar volume vs 20-bar avg
    cur_vol  = float(df_today["Volume"].iloc[-1])
    avg_vol  = float(df_today["Volume"].iloc[-20:].mean()) if len(df_today) >= 5 else cur_vol
    if avg_vol <= 0:
        return {"score": 0, "note": "Volume data unavailable", "vol_ratio": None}

    ratio = cur_vol / avg_vol
    bull  = float(df_today["Close"].iloc[-1]) > float(df_today["Open"].iloc[-1])

    if ratio >= 3.0 and bull:
        score = 3
        note  = f"Institutional volume surge {ratio:.1f}× avg on bullish bar"
    elif ratio >= 2.0 and bull:
        score = 2
        note  = f"Elevated volume {ratio:.1f}× avg — participation confirmed"
    elif ratio >= 1.5 and bull:
        score = 1
        note  = f"Above-average volume {ratio:.1f}× avg"
    else:
        note  = f"Volume {ratio:.1f}× avg {'(bearish bar)' if not bull else '(light)'}"
        score = 0

    return {"score": score, "note": note, "vol_ratio": round(ratio, 2)}


# ── Gap analysis ──────────────────────────────────────────────────────────────

def analyze_gap(df_daily: pd.DataFrame) -> dict:
    """
    Gap from yesterday's close to today's open.
    +3 = gap up > 2% (momentum gap, institutions repositioning)
    +2 = gap up 0.5–2%
    +1 = flat open (no gap headwind)
    +0 = gap down (negative at open)
    """
    if len(df_daily) < 2:
        return {"score": 0, "note": "Insufficient daily data", "gap_pct": None}

    prev_close  = float(df_daily["Close"].iloc[-2])
    today_open  = float(df_daily["Open"].iloc[-1])
    gap_pct     = (today_open - prev_close) / prev_close * 100

    if gap_pct > 2.0:
        score = 3
        note  = f"Gap up +{gap_pct:.1f}% — strong momentum open"
    elif gap_pct > 0.5:
        score = 2
        note  = f"Gap up +{gap_pct:.1f}% — bullish open"
    elif gap_pct > -0.5:
        score = 1
        note  = f"Flat open ({gap_pct:+.1f}%) — neutral"
    else:
        score = 0
        note  = f"Gap down {gap_pct:.1f}% — bearish open, wait for recovery"

    return {"score": score, "note": note, "gap_pct": round(gap_pct, 2)}


# ── Intraday gap fill tracker ─────────────────────────────────────────────────

def analyze_intraday_gap_fill(df_today: pd.DataFrame, df_daily: pd.DataFrame) -> dict:
    """
    Track whether today's open gap (vs yesterday's close) is filling intraday.

    Gap zone = space between yesterday's close and today's open.
    Price gravitates toward this zone — knowing whether it's filling, filled,
    or holding gives a directional edge throughout the session.

    Returns bullish_score AND bearish_score — same gap, two lenses:
      Gap down + filling up  → bullish (reversal back toward yesterday's close)
      Gap up  + filling down → bearish (fade trade back toward yesterday's close)
      Gap up  + holding up   → bullish continuation (gap acting as support)
      Gap down + holding down → bearish continuation (gap acting as resistance)

    Bullish scores (0–4):
      +4 = gap down, now FULLY FILLED (price > yesterday's close) — reversal confirmed
      +3 = gap down, price past midpoint of gap (filling in progress, momentum up)
      +2 = gap down, price above today's open but < midpoint (early fill attempt)
      +2 = gap up, holding above gap zone (gap support intact, continuation)
      +1 = gap up, price in gap zone testing support
      +0 = gap down + price still falling | no meaningful gap

    Bearish scores (0–4):
      +4 = gap up, now FULLY FILLED (price < yesterday's close) — fade confirmed
      +3 = gap up, price below midpoint of gap (filling down, bearish momentum)
      +2 = gap up, price below today's open but > midpoint (early fade)
      +2 = gap down, holding below gap zone (gap resistance holding, continuation)
      +1 = gap down, price in gap zone testing resistance
      +0 = gap up + price still climbing | no meaningful gap
    """
    no_sig = {
        "bullish_score": 0, "bearish_score": 0,
        "score": 0, "note": "No significant gap", "gap_pct": 0,
        "yesterday_close": None, "today_open": None, "filled": False,
    }

    if len(df_daily) < 2 or df_today.empty:
        return no_sig

    prev_close = float(df_daily["Close"].iloc[-2])
    today_open = float(df_today["Open"].iloc[0])
    cur        = float(df_today["Close"].iloc[-1])

    if prev_close <= 0:
        return no_sig

    gap_pct = (today_open - prev_close) / prev_close * 100

    if abs(gap_pct) < 0.35:
        return {**no_sig, "note": f"Gap too small ({gap_pct:+.2f}%) — no edge"}

    midpoint = (prev_close + today_open) / 2
    gap_dir  = "up" if gap_pct > 0 else "down"

    bullish_score = 0
    bearish_score = 0
    note = ""

    if gap_dir == "down":
        # Gap down: bullish if filling up, bearish if continuing down
        if cur > prev_close:
            bullish_score = 4
            note = (f"Gap down {gap_pct:.1f}% FULLY FILLED — price ${cur:.2f} above "
                    f"yesterday's close ${prev_close:.2f} | reversal confirmed")
        elif cur > midpoint:
            bullish_score = 3
            fill_pct = (cur - today_open) / (prev_close - today_open) * 100
            note = (f"Gap down {gap_pct:.1f}% filling up {fill_pct:.0f}% — "
                    f"${cur:.2f} past midpoint ${midpoint:.2f} | target ${prev_close:.2f}")
        elif cur > today_open:
            bullish_score = 2
            note = (f"Gap down {gap_pct:.1f}% — price bouncing off open ${today_open:.2f}, "
                    f"needs to clear midpoint ${midpoint:.2f} to confirm fill")
        else:
            bearish_score = 2
            note = (f"Gap down {gap_pct:.1f}% — price ${cur:.2f} still below open "
                    f"${today_open:.2f} | gap acting as overhead resistance")

    else:
        # Gap up: bearish if filling down, bullish if holding
        if cur < prev_close:
            bearish_score = 4
            note = (f"Gap up {gap_pct:.1f}% FULLY FILLED — price ${cur:.2f} below "
                    f"yesterday's close ${prev_close:.2f} | fade confirmed")
        elif cur < midpoint:
            bearish_score = 3
            fill_pct = (today_open - cur) / (today_open - prev_close) * 100
            note = (f"Gap up {gap_pct:.1f}% filling down {fill_pct:.0f}% — "
                    f"${cur:.2f} below midpoint ${midpoint:.2f} | target ${prev_close:.2f}")
        elif cur < today_open:
            bearish_score = 2
            note = (f"Gap up {gap_pct:.1f}% — price pulling back into gap zone "
                    f"(${prev_close:.2f}–${today_open:.2f}) | watch for support or fade")
        else:
            bullish_score = 2
            note = (f"Gap up {gap_pct:.1f}% holding above open ${today_open:.2f} — "
                    f"gap support intact, bullish continuation")

    filled = (gap_dir == "down" and cur >= prev_close) or (gap_dir == "up" and cur <= prev_close)

    return {
        "bullish_score":   bullish_score,
        "bearish_score":   bearish_score,
        "score":           bullish_score,   # default for call-side raw dict
        "note":            note,
        "gap_pct":         round(gap_pct, 2),
        "gap_dir":         gap_dir,
        "yesterday_close": round(prev_close, 2),
        "today_open":      round(today_open, 2),
        "midpoint":        round(midpoint, 2),
        "filled":          filled,
    }


# ── Relative strength vs SPY ──────────────────────────────────────────────────

def analyze_relative_strength(df_today: pd.DataFrame, spy_today: pd.DataFrame) -> dict:
    """
    Is the stock outperforming SPY intraday?
    Institutional traders rotate into relative strength — it's a leading indicator.
    +3 = outperforming SPY by > 2% today
    +2 = outperforming by 0.5–2%
    +1 = roughly in line (±0.5%)
    +0 = underperforming
    """
    if df_today.empty or spy_today.empty:
        return {"score": 0, "note": "Relative strength unavailable", "rs_vs_spy": None}

    try:
        open_price  = float(df_today["Open"].iloc[0])
        cur_price   = float(df_today["Close"].iloc[-1])
        stock_chg   = (cur_price - open_price) / open_price * 100

        spy_open    = float(spy_today["Open"].iloc[0])
        spy_cur     = float(spy_today["Close"].iloc[-1])
        spy_chg     = (spy_cur - spy_open) / spy_open * 100

        rs          = stock_chg - spy_chg
    except Exception:
        return {"score": 0, "note": "RS calculation error", "rs_vs_spy": None}

    if rs > 2.0:
        score = 3
        note  = f"Strong relative strength: +{rs:.1f}% vs SPY (stock {stock_chg:+.1f}% / SPY {spy_chg:+.1f}%)"
    elif rs > 0.5:
        score = 2
        note  = f"Outperforming SPY by {rs:.1f}% — institutional buying"
    elif rs > -0.5:
        score = 1
        note  = f"In line with SPY (RS {rs:+.1f}%)"
    else:
        score = 0
        note  = f"Underperforming SPY by {abs(rs):.1f}% — avoid"

    return {"score": score, "note": note, "rs_vs_spy": round(rs, 2),
            "stock_chg_pct": round(stock_chg, 2), "spy_chg_pct": round(spy_chg, 2)}


# ── Premarket strength (from daily high/low vs open) ─────────────────────────

def analyze_premarket(df_daily: pd.DataFrame, df_today_5m: pd.DataFrame) -> dict:
    """
    Premarket volume proxy: today's first 30-min volume vs recent daily avg first-30-min.
    Also checks if today opened above yesterday's high (power gap).
    """
    if len(df_daily) < 2:
        return {"score": 0, "note": "Insufficient data", "above_prev_high": False}

    prev_high   = float(df_daily["High"].iloc[-2])
    today_open  = float(df_daily["Open"].iloc[-1])
    above_prev  = today_open > prev_high

    score = 0
    notes = []

    if above_prev:
        score += 2
        notes.append(f"Opened above yesterday's high ${prev_high:.2f} — power gap")

    # High-of-day expanding = buyers in control
    if not df_today_5m.empty:
        hod = float(df_today_5m["High"].max())
        cur = float(df_today_5m["Close"].iloc[-1])
        if cur >= hod * 0.995:
            score += 1
            notes.append("Trading at or near high of day")

    return {"score": min(score, 3), "note": " | ".join(notes) or "Normal open", "above_prev_high": above_prev}


# ── ICT Judas Swing / AMD Manipulation detector ──────────────────────────────

def analyze_judas_swing(ticker: str, df_premarket: pd.DataFrame = None) -> dict:
    """
    Detect the ICT Judas Swing (AMD manipulation leg) at market open.

    Pattern: price wicks below pre-market support in the first few minutes,
    then reverses — shaking out weak longs before the real distribution leg up.

    +5 = confirmed sweep + full recovery + now above pre-market high (distribution running)
    +4 = confirmed sweep + recovery + above today's open (distribution starting)
    +3 = confirmed sweep + holding above pre-market support (recovery confirmed)
    +2 = marginal sweep (0.2–0.4%) + recovery — possible setup, not confirmed
    +0 = no sweep or price has not recovered pre-market support
    """
    no_signal = {"score": 0, "note": "No Judas Swing detected", "swept": False,
                 "pm_low": None, "pm_high": None, "sweep_depth_pct": None}

    try:
        if df_premarket is None:
            df_premarket = fetch_premarket_1m(ticker)
    except Exception:
        return {**no_signal, "note": "Pre-market data unavailable"}

    if df_premarket is None or len(df_premarket) < 5:
        return {**no_signal, "note": "Insufficient pre-market data"}

    pm_low  = float(df_premarket["Low"].min())
    pm_high = float(df_premarket["High"].max())
    pm_open = float(df_premarket["Open"].iloc[0])

    # Fetch today's 1-min market session to inspect the open candles
    try:
        t  = yf.Ticker(ticker)
        df_1m = t.history(period="1d", interval="1m", prepost=True)
        if df_1m.empty:
            return {**no_signal, "note": "No intraday 1m data"}
        if df_1m.index.tz is not None:
            df_1m.index = df_1m.index.tz_convert("America/New_York")
        last_date = df_1m.index[-1].date()
        df_1m = df_1m[df_1m.index.date == last_date]
        market_open_time = df_1m.index[0].replace(hour=9, minute=30, second=0, microsecond=0)
        df_session = df_1m[df_1m.index >= market_open_time][["Open", "High", "Low", "Close", "Volume"]]
    except Exception:
        return {**no_signal, "note": "Could not fetch session 1m data"}

    if len(df_session) < 2:
        return {**no_signal, "note": "Market just opened — too early to detect"}

    # Look for sweep in first 10 candles
    sweep_window = df_session.head(10)
    session_low  = float(sweep_window["Low"].min())
    sweep_depth  = (pm_low - session_low) / pm_low * 100  # positive = swept below PM low

    if sweep_depth < 0.2:
        return {**no_signal, "note": f"No sweep — session held above PM low ${pm_low:.2f}"}

    # Sweep occurred — did price recover above PM low?
    cur_price = float(df_session["Close"].iloc[-1])
    recovered = cur_price > pm_low

    if not recovered:
        return {
            "score": 0,
            "note": f"Sweep detected ({sweep_depth:.2f}% below PM low ${pm_low:.2f}) — NOT recovered, price ${cur_price:.2f} still below support",
            "swept": True, "pm_low": round(pm_low, 2), "pm_high": round(pm_high, 2),
            "sweep_depth_pct": round(sweep_depth, 2),
        }

    # Score based on how far into distribution we are
    today_open = float(df_session["Open"].iloc[0])
    if cur_price > pm_high:
        score = 5
        note  = (f"JUDAS SWING confirmed — swept PM low ${pm_low:.2f} ({sweep_depth:.2f}% wick), "
                 f"recovered, now above PM high ${pm_high:.2f} — distribution running")
    elif cur_price > today_open:
        score = 4
        note  = (f"Judas Swing — swept PM low ({sweep_depth:.2f}%), recovered, "
                 f"above open ${today_open:.2f} — distribution starting")
    elif sweep_depth >= 0.4:
        score = 3
        note  = (f"Judas Swing — clean sweep ({sweep_depth:.2f}% below PM low ${pm_low:.2f}), "
                 f"price recovered — hold above ${pm_low:.2f} for continuation")
    else:
        score = 2
        note  = (f"Marginal Judas Swing — {sweep_depth:.2f}% sweep of PM low ${pm_low:.2f}, "
                 f"recovered — watch for follow-through above ${pm_high:.2f}")

    return {
        "score": score, "note": note, "swept": True,
        "pm_low": round(pm_low, 2), "pm_high": round(pm_high, 2),
        "sweep_depth_pct": round(sweep_depth, 2),
    }


# ── Intraday MFI ─────────────────────────────────────────────────────────────

def analyze_intraday_mfi(df_today: pd.DataFrame, vwap_level: float = None,
                         orb_high: float = None, orb_low: float = None,
                         period: int = 14) -> dict:
    """
    Money Flow Index on 5-min bars — volume-weighted RSI.
    Scores the SLOPE (turning from oversold), not the level.
    Bonus when turning up at VWAP or ORB — confirms institutional buying at the exact level.

    Bullish scoring:
    +5 = MFI turning up from <20 at VWAP/ORB — institutional absorption at key level confirmed
    +4 = MFI turning up from <20 (not at key level)
    +3 = MFI turning up from <30 at VWAP/ORB
    +2 = MFI turning up from <30 (away from level) | MFI < 20 still falling (pending)
    +1 = MFI approaching oversold (<40) and rising
    +0 = neutral or falling
    """
    no_sig = {"score": 0, "mfi": None, "note": "MFI unavailable", "at_level": False}

    if len(df_today) < period + 3 or "Volume" not in df_today.columns:
        return no_sig

    typical  = (df_today["High"] + df_today["Low"] + df_today["Close"]) / 3
    raw_flow = typical * df_today["Volume"].astype(float)
    pos_flow = raw_flow.where(typical > typical.shift(1), 0.0)
    neg_flow = raw_flow.where(typical <= typical.shift(1), 0.0)
    pos_sum  = pos_flow.rolling(period).sum()
    neg_sum  = neg_flow.rolling(period).sum()
    mfi      = 100 - (100 / (1 + pos_sum / neg_sum.replace(0, np.nan)))

    if mfi.dropna().empty:
        return no_sig

    current   = float(mfi.iloc[-1])
    mfi_3_ago = float(mfi.iloc[-4]) if len(mfi) >= 4 else current
    mfi_5_min = float(mfi.iloc[-5:].min())
    rising    = current > mfi_3_ago
    cur_price = float(df_today["Close"].iloc[-1])

    # Check if current price is at a key intraday level
    at_level = False
    level_name = None
    if vwap_level and abs(cur_price - vwap_level) / vwap_level < 0.005:
        at_level, level_name = True, "VWAP"
    elif orb_high and abs(cur_price - orb_high) / orb_high < 0.005:
        at_level, level_name = True, "ORB high"
    elif orb_low and abs(cur_price - orb_low) / orb_low < 0.005:
        at_level, level_name = True, "ORB low"

    level_str = f" at {level_name}" if at_level else ""

    if mfi_5_min < 20 and rising and at_level:
        score = 5
        note  = f"MFI {current:.1f} turning up from deep oversold ({mfi_5_min:.1f}){level_str} — institutional buying confirmed at key level"
    elif mfi_5_min < 20 and rising:
        score = 4
        note  = f"MFI {current:.1f} turning up from deep oversold ({mfi_5_min:.1f}) — strong buy pressure"
    elif mfi_5_min < 30 and rising and at_level:
        score = 3
        note  = f"MFI {current:.1f} recovering from oversold{level_str} — institutional absorption"
    elif mfi_5_min < 30 and rising:
        score = 2
        note  = f"MFI {current:.1f} turning up from oversold ({mfi_5_min:.1f}) — buy pressure building"
    elif current < 20 and not rising:
        score = 0
        note  = f"MFI {current:.1f} — deeply oversold but still falling, not yet"
    elif mfi_5_min < 40 and rising:
        score = 1
        note  = f"MFI {current:.1f} — approaching oversold and rising"
    else:
        score = 0
        note  = f"MFI {current:.1f} — neutral intraday money flow"

    return {"score": score, "mfi": round(current, 1), "note": note,
            "at_level": at_level, "level": level_name, "rising": rising,
            "mfi_5_min": round(mfi_5_min, 1)}


def analyze_intraday_mfi_bearish(df_today: pd.DataFrame, vwap_level: float = None,
                                  orb_high: float = None, period: int = 14) -> dict:
    """
    Bearish MFI: turning DOWN from overbought on 5-min bars.
    +5 = MFI turning down from >80 at VWAP rejection
    +4 = MFI turning down from >80
    +3 = MFI turning down from >70 at VWAP/ORB
    +2 = MFI turning down from >70
    +1 = MFI > 60 and falling
    """
    no_sig = {"score": 0, "mfi": None, "note": "MFI unavailable", "at_level": False}

    if len(df_today) < period + 3 or "Volume" not in df_today.columns:
        return no_sig

    typical  = (df_today["High"] + df_today["Low"] + df_today["Close"]) / 3
    raw_flow = typical * df_today["Volume"].astype(float)
    pos_flow = raw_flow.where(typical > typical.shift(1), 0.0)
    neg_flow = raw_flow.where(typical <= typical.shift(1), 0.0)
    pos_sum  = pos_flow.rolling(period).sum()
    neg_sum  = neg_flow.rolling(period).sum()
    mfi      = 100 - (100 / (1 + pos_sum / neg_sum.replace(0, np.nan)))

    if mfi.dropna().empty:
        return no_sig

    current   = float(mfi.iloc[-1])
    mfi_3_ago = float(mfi.iloc[-4]) if len(mfi) >= 4 else current
    mfi_5_max = float(mfi.iloc[-5:].max())
    falling   = current < mfi_3_ago
    cur_price = float(df_today["Close"].iloc[-1])

    at_level, level_name = False, None
    if vwap_level and abs(cur_price - vwap_level) / vwap_level < 0.005:
        at_level, level_name = True, "VWAP"
    elif orb_high and abs(cur_price - orb_high) / orb_high < 0.005:
        at_level, level_name = True, "ORB high"

    level_str = f" at {level_name}" if at_level else ""

    if mfi_5_max > 80 and falling and at_level:
        score = 5
        note  = f"MFI {current:.1f} turning down from overbought ({mfi_5_max:.1f}){level_str} — distribution at key level"
    elif mfi_5_max > 80 and falling:
        score = 4
        note  = f"MFI {current:.1f} rolling over from overbought ({mfi_5_max:.1f}) — sell pressure building"
    elif mfi_5_max > 70 and falling and at_level:
        score = 3
        note  = f"MFI {current:.1f} declining from high{level_str} — institutional selling"
    elif mfi_5_max > 70 and falling:
        score = 2
        note  = f"MFI {current:.1f} declining from elevated levels ({mfi_5_max:.1f})"
    elif current > 60 and falling:
        score = 1
        note  = f"MFI {current:.1f} — elevated and falling, distribution starting"
    else:
        score = 0
        note  = f"MFI {current:.1f} — neutral bearish money flow"

    return {"score": score, "mfi": round(current, 1), "note": note,
            "at_level": at_level, "level": level_name, "falling": falling}


# ── Bearish intraday signals ──────────────────────────────────────────────────

def analyze_orb_breakdown(df_today: pd.DataFrame, orb_minutes: int = 30) -> dict:
    """
    ORB breakdown: price broke below the opening range low = bearish.
    Mirror of analyze_orb() for the put side.
    +5 = strong confirmed breakdown (>1% below ORB low)
    +4 = clean breakdown (>0.3% below ORB low)
    +3 = just broke below ORB low
    +2 = approaching ORB low (<0.5% above it)
    +0 = inside or above ORB high
    """
    n_bars = max(1, orb_minutes // 5)
    if len(df_today) < n_bars:
        return {"score": 0, "note": "Market just opened — ORB forming",
                "orb_high": None, "orb_low": None}

    orb_high = float(df_today["High"].iloc[:n_bars].max())
    orb_low  = float(df_today["Low"].iloc[:n_bars].min())
    cur      = float(df_today["Close"].iloc[-1])

    pct_below = (orb_low - cur) / orb_low * 100
    pct_above_low = (cur - orb_low) / orb_low * 100

    if pct_below > 1.0:
        score = 5
        note  = f"Strong ORB breakdown: -{pct_below:.1f}% below range low ${orb_low:.2f}"
    elif pct_below > 0.3:
        score = 4
        note  = f"ORB breakdown: -{pct_below:.1f}% below ${orb_low:.2f}"
    elif pct_below > 0:
        score = 3
        note  = f"Just broke ORB low ${orb_low:.2f} (-{pct_below:.2f}%) — bearish"
    elif pct_above_low < 0.5:
        score = 2
        note  = f"Approaching ORB low ${orb_low:.2f} ({pct_above_low:.1f}% above) — coiling"
    else:
        score = 0
        note  = f"Inside or above ORB range — no breakdown"

    return {"score": score, "note": note, "orb_high": round(orb_high, 2), "orb_low": round(orb_low, 2),
            "pct_below_low": round(pct_below, 2)}


def analyze_vwap_bearish(df_today: pd.DataFrame) -> dict:
    """
    Bearish VWAP: below VWAP = institutional sell bias.
    +4 = just crossed below VWAP (bearish rejection)
    +3 = well below VWAP (>0.5%)
    +2 = just below VWAP (<0.5%)
    +0 = above VWAP
    """
    if len(df_today) < 3:
        return {"score": 0, "note": "Insufficient bars", "vwap": None, "pct_from_vwap": None}

    vwap     = compute_vwap(df_today)
    cur      = float(df_today["Close"].iloc[-1])
    vwap_now = float(vwap.iloc[-1])

    if pd.isna(vwap_now) or vwap_now <= 0:
        return {"score": 0, "note": "VWAP unavailable", "vwap": None, "pct_from_vwap": None}

    pct = (cur - vwap_now) / vwap_now * 100

    recently_crossed = False
    if len(df_today) >= 3:
        prev_close = float(df_today["Close"].iloc[-2])
        prev_vwap  = float(vwap.iloc[-2])
        recently_crossed = (prev_close > prev_vwap) and (cur < vwap_now)

    if recently_crossed:
        score, note = 4, f"VWAP rejection — just crossed below ${vwap_now:.2f} (bearish momentum)"
    elif pct < -0.5:
        score, note = 3, f"Below VWAP {pct:.1f}% (${vwap_now:.2f}) — bearish intraday bias"
    elif pct < 0:
        score, note = 2, f"Just below VWAP {pct:.2f}% — holding bearish side"
    else:
        score, note = 0, f"Above VWAP +{pct:.1f}% — bullish bias, wait for rejection"

    return {"score": score, "note": note, "vwap": round(vwap_now, 2), "pct_from_vwap": round(pct, 2)}


def analyze_intraday_bearish_momentum(df_today: pd.DataFrame) -> dict:
    """
    Consecutive bearish candles + RSI < 40 on 5-min chart.
    Mirror of analyze_intraday_momentum() for the put side.
    """
    if len(df_today) < 5:
        return {"score": 0, "note": "Insufficient bars", "rsi_5m": None, "consecutive_bear": 0}

    close  = df_today["Close"]
    opens  = df_today["Open"]

    consecutive = 0
    for i in range(len(df_today) - 1, -1, -1):
        if float(close.iloc[i]) < float(opens.iloc[i]):
            consecutive += 1
        else:
            break

    delta = close.diff()
    ag    = delta.clip(lower=0).ewm(com=13, min_periods=14, adjust=False).mean()
    al    = (-delta).clip(lower=0).ewm(com=13, min_periods=14, adjust=False).mean()
    rs    = ag / al.replace(0, np.nan)
    rsi_series = 100 - 100 / (1 + rs)
    rsi_val    = float(rsi_series.iloc[-1]) if pd.notna(rsi_series.iloc[-1]) else 50.0

    recent     = close.iloc[-5:].values.astype(float)
    slope      = float(np.polyfit(range(len(recent)), recent, 1)[0])
    trending_dn = slope < 0

    if consecutive >= 3 and rsi_val < 40:
        score = 3
        note  = f"{consecutive} consecutive bearish candles | 5m RSI {rsi_val:.0f} — strong selling"
    elif consecutive >= 2 and trending_dn:
        score = 2
        note  = f"{consecutive} consecutive bearish candles | 5m RSI {rsi_val:.0f}"
    elif consecutive >= 1 and rsi_val < 45:
        score = 1
        note  = f"Leaning bearish ({consecutive} bear candle) | 5m RSI {rsi_val:.0f}"
    else:
        score = 0
        note  = f"No bearish momentum | 5m RSI {rsi_val:.0f}"

    return {"score": score, "note": note, "rsi_5m": round(rsi_val, 1),
            "consecutive_bear": consecutive, "trending_dn": trending_dn}


def analyze_volume_bearish_intraday(df_today: pd.DataFrame) -> dict:
    """Volume surge on a bearish intraday bar = institutional distribution."""
    if len(df_today) < 3:
        return {"score": 0, "note": "Insufficient bars", "vol_ratio": None}

    cur_vol = float(df_today["Volume"].iloc[-1])
    avg_vol = float(df_today["Volume"].iloc[-20:].mean()) if len(df_today) >= 5 else cur_vol
    if avg_vol <= 0:
        return {"score": 0, "note": "Volume data unavailable", "vol_ratio": None}

    ratio   = cur_vol / avg_vol
    bearish = float(df_today["Close"].iloc[-1]) < float(df_today["Open"].iloc[-1])

    if ratio >= 3.0 and bearish:
        score = 3
        note  = f"Institutional sell volume {ratio:.1f}× avg on bearish bar"
    elif ratio >= 2.0 and bearish:
        score = 2
        note  = f"Elevated sell volume {ratio:.1f}× avg"
    elif ratio >= 1.5 and bearish:
        score = 1
        note  = f"Above-average bearish volume {ratio:.1f}× avg"
    else:
        score = 0
        note  = f"Volume {ratio:.1f}× avg {'(bullish bar)' if not bearish else '(light)'}"

    return {"score": score, "note": note, "vol_ratio": round(ratio, 2)}


def analyze_gap_bearish(df_daily: pd.DataFrame) -> dict:
    """Gap down from yesterday's close = bearish open."""
    if len(df_daily) < 2:
        return {"score": 0, "note": "Insufficient daily data", "gap_pct": None}
    prev_close = float(df_daily["Close"].iloc[-2])
    today_open = float(df_daily["Open"].iloc[-1])
    gap_pct    = (today_open - prev_close) / prev_close * 100

    if gap_pct < -2.0:
        score = 3
        note  = f"Gap down {gap_pct:.1f}% — strong bearish momentum open"
    elif gap_pct < -0.5:
        score = 2
        note  = f"Gap down {gap_pct:.1f}% — bearish open"
    elif gap_pct > -0.5:
        score = 0
        note  = f"Flat or gap up open ({gap_pct:+.1f}%) — no bearish gap"
    else:
        score = 1
        note  = f"Slight gap down {gap_pct:.1f}%"

    return {"score": score, "note": note, "gap_pct": round(gap_pct, 2)}


def analyze_premarket_bearish(df_daily: pd.DataFrame, df_today_5m: pd.DataFrame) -> dict:
    """
    Opened below yesterday's low (power breakdown) + trading near LOD.
    """
    if len(df_daily) < 2:
        return {"score": 0, "note": "Insufficient data", "below_prev_low": False}

    prev_low   = float(df_daily["Low"].iloc[-2])
    today_open = float(df_daily["Open"].iloc[-1])
    below_prev = today_open < prev_low

    score = 0
    notes = []

    if below_prev:
        score += 2
        notes.append(f"Opened below yesterday's low ${prev_low:.2f} — power breakdown")

    if not df_today_5m.empty:
        lod = float(df_today_5m["Low"].min())
        cur = float(df_today_5m["Close"].iloc[-1])
        if cur <= lod * 1.005:
            score += 1
            notes.append("Trading at or near low of day")

    return {"score": min(score, 3), "note": " | ".join(notes) or "Normal open",
            "below_prev_low": below_prev}


def analyze_relative_weakness(df_today: pd.DataFrame, spy_today: pd.DataFrame) -> dict:
    """Is the stock underperforming SPY intraday? (Put side = rel weakness)"""
    if df_today.empty or spy_today is None or spy_today.empty:
        return {"score": 0, "note": "Relative weakness unavailable", "rw_vs_spy": None}

    try:
        open_price = float(df_today["Open"].iloc[0])
        cur_price  = float(df_today["Close"].iloc[-1])
        stock_chg  = (cur_price - open_price) / open_price * 100

        spy_open   = float(spy_today["Open"].iloc[0])
        spy_cur    = float(spy_today["Close"].iloc[-1])
        spy_chg    = (spy_cur - spy_open) / spy_open * 100

        rw = spy_chg - stock_chg  # positive = stock lagging (bearish)
    except Exception:
        return {"score": 0, "note": "RW calculation error", "rw_vs_spy": None}

    if rw > 2.0:
        score = 3
        note  = f"Strong relative weakness: -{rw:.1f}% vs SPY (stock {stock_chg:+.1f}% / SPY {spy_chg:+.1f}%)"
    elif rw > 0.5:
        score = 2
        note  = f"Underperforming SPY by {rw:.1f}% — institutional selling"
    elif rw > -0.5:
        score = 1
        note  = f"In line with SPY (RW {-rw:+.1f}%)"
    else:
        score = 0
        note  = f"Outperforming SPY by {abs(rw):.1f}% — avoid puts"

    return {"score": score, "note": note, "rw_vs_spy": round(rw, 2),
            "stock_chg_pct": round(stock_chg, 2), "spy_chg_pct": round(spy_chg, 2)}


def run_bearish_daytrading_signals(ticker: str, spy_today: pd.DataFrame = None,
                                   df_today: pd.DataFrame = None,
                                   df_daily: pd.DataFrame = None,
                                   gap_fill: dict = None) -> dict:
    """
    Compute bearish intraday signals for the put day trade screen.
    Accepts pre-fetched df_today / df_daily / gap_fill to avoid duplicate work
    when called alongside run_daytrading_signals().
    """
    try:
        if df_today is None:
            raw_5m   = fetch_intraday(ticker, interval="5m", period="1d")
            df_today = _today_session(raw_5m)
        if df_daily is None:
            df_daily = yf.Ticker(ticker).history(period="2d", interval="1d", auto_adjust=True)
            if df_daily.index.tz is not None:
                df_daily.index = df_daily.index.tz_localize(None)
    except Exception as e:
        return {"error": str(e), "score": 0}

    if df_today.empty or len(df_today) < 3:
        return {"error": "Market closed or insufficient intraday bars", "score": 0}

    orb_bd = analyze_orb_breakdown(df_today)
    vwap_b = analyze_vwap_bearish(df_today)
    mom_b  = analyze_intraday_bearish_momentum(df_today)
    vol_b  = analyze_volume_bearish_intraday(df_today)
    gap_b  = analyze_gap_bearish(df_daily)
    rw     = analyze_relative_weakness(df_today, spy_today)
    pm_b   = analyze_premarket_bearish(df_daily, df_today)
    gf     = gap_fill if gap_fill is not None else analyze_intraday_gap_fill(df_today, df_daily)
    mfi_b  = analyze_intraday_mfi_bearish(df_today,
                                           vwap_level=vwap_b.get("vwap"),
                                           orb_high=orb_bd.get("orb_high"))

    raw = {
        "orb_breakdown":   orb_bd["score"],
        "vwap_below":      vwap_b["score"],
        "vol_bear":        vol_b["score"],
        "rel_weakness":    rw["score"],
        "bear_mom":        mom_b["score"],
        "gap_down":        gap_b["score"],
        "premarket_weak":  pm_b["score"],
        "gap_fill_intra":  gf["bearish_score"],
        "intraday_mfi":    mfi_b["score"],
    }

    return {
        "raw":   raw,
        "price": round(float(df_today["Close"].iloc[-1]), 2),
        "signals": {
            "orb":            orb_bd,
            "vwap":           vwap_b,
            "momentum":       mom_b,
            "volume":         vol_b,
            "gap":            gap_b,
            "gap_fill_intra": gf,
            "rel_weakness":   rw,
            "premarket":      pm_b,
            "intraday_mfi":   mfi_b,
        },
    }


# ── Master day trade scorer ───────────────────────────────────────────────────

def run_daytrading_signals(ticker: str, spy_today: pd.DataFrame = None) -> dict:
    """
    Fetch intraday data and compute all day trade signals.
    Returns raw scores dict + individual signal details.
    """
    try:
        df_today = fetch_intraday(ticker, interval="5m", period="1d")
        df_today = _today_session(df_today)
        df_daily = yf.Ticker(ticker).history(period="2d", interval="1d", auto_adjust=True)
        if df_daily.index.tz is not None:
            df_daily.index = df_daily.index.tz_localize(None)
    except Exception as e:
        return {"error": str(e), "score": 0}

    if df_today.empty or len(df_today) < 3:
        return {"error": "Market closed or insufficient intraday bars", "score": 0}

    vwap  = analyze_vwap(df_today)
    orb   = analyze_orb(df_today)
    mom   = analyze_intraday_momentum(df_today)
    vol   = analyze_intraday_volume(df_today)
    gap   = analyze_gap(df_daily)
    gf    = analyze_intraday_gap_fill(df_today, df_daily)
    rs    = analyze_relative_strength(df_today, spy_today) if spy_today is not None else \
            {"score": 0, "note": "SPY data not provided", "rs_vs_spy": None}
    pm    = analyze_premarket(df_daily, df_today)
    js    = analyze_judas_swing(ticker)
    ic    = analyze_intraday_candles(df_today)
    mfi   = analyze_intraday_mfi(df_today,
                                  vwap_level=vwap.get("vwap"),
                                  orb_high=orb.get("orb_high"),
                                  orb_low=orb.get("orb_low"))

    raw = {
        "orb":             orb["score"],
        "vwap":            vwap["score"],
        "volume_surge":    vol["score"],
        "rel_strength":    rs["score"],
        "intraday_mom":    mom["score"],
        "gap":             gap["score"],
        "gap_fill_intra":  gf["bullish_score"],
        "premarket":       pm["score"],
        "judas_swing":     js["score"],
        "intraday_candle": ic["score"],
        "intraday_mfi":    mfi["score"],
    }

    return {
        "raw":      raw,
        "price":    round(float(df_today["Close"].iloc[-1]), 2),
        "_df_today": df_today,
        "_df_daily": df_daily,
        "_gap_fill": gf,
        "signals": {
            "orb":             orb,
            "vwap":            vwap,
            "momentum":        mom,
            "volume":          vol,
            "gap":             gap,
            "gap_fill_intra":  gf,
            "rel_strength":    rs,
            "premarket":       pm,
            "judas_swing":     js,
            "intraday_candle": ic,
            "intraday_mfi":    mfi,
        },
    }
