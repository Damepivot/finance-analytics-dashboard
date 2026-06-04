"""Bullish candlestick pattern detection — algorithmic OHLC definitions."""

import numpy as np
import pandas as pd


def _near_support(price: float, supports: list, threshold: float = 0.03) -> bool:
    return any(
        abs(price - s) / s < threshold
        for s in supports
        if s and not np.isnan(s) and s > 0
    )


def detect_patterns(df: pd.DataFrame) -> dict:
    """
    Detect bullish reversal candlestick patterns in the last 5 candles.
    Patterns score higher when they appear at a key support level.
    """
    close = df["Close"]
    ma200_val = float(close.rolling(200).mean().iloc[-1]) if len(df) >= 200 else None
    year_low = float(df["Low"].rolling(min(252, len(df))).min().iloc[-1])
    ma50_val = float(close.rolling(50).mean().iloc[-1]) if len(df) >= 50 else None

    supports = [s for s in [ma200_val, year_low, ma50_val] if s]

    found = {}  # name → best {score, candle, at_support}

    def record(name: str, score: int, idx: int, at_sup: bool, span: int = 1):
        pts = score if at_sup else max(1, score - 1)
        candle_date = str(df.index[idx])[:10]
        if name not in found or pts > found[name]["score"]:
            found[name] = {
                "score": pts,
                "candle_offset": idx,
                "candle_date": candle_date,
                "candle_span": span,
                "at_support": at_sup,
            }

    for i in range(-5, 0):
        if abs(i) >= len(df):
            continue

        c = df.iloc[i]
        p = df.iloc[i - 1]

        o, h, lo, cl = float(c["Open"]), float(c["High"]), float(c["Low"]), float(c["Close"])
        po, ph, pl, pcl = float(p["Open"]), float(p["High"]), float(p["Low"]), float(p["Close"])

        body = abs(cl - o)
        total = h - lo
        lower_wick = min(o, cl) - lo
        upper_wick = h - max(o, cl)
        prev_body = abs(pcl - po)

        bullish = cl > o
        prev_bear = pcl < po
        at_sup = _near_support(lo, supports)

        if total == 0:
            continue

        # ── Hammer ──────────────────────────────────────────────────────────
        if (body > 0 and lower_wick >= 2 * body and
                upper_wick <= 0.3 * body and body / total < 0.4):
            record("Hammer", 2, i, at_sup, span=1)

        # ── Bullish Engulfing ────────────────────────────────────────────────
        if (bullish and prev_bear and o <= pcl and cl >= po and body > prev_body):
            record("Bullish Engulfing", 3, i, at_sup, span=2)

        # ── Bullish Harami ───────────────────────────────────────────────────
        if (bullish and prev_bear and po <= o and cl <= pcl and body < prev_body * 0.6):
            record("Bullish Harami", 2, i, at_sup, span=2)

        # ── Dragonfly Doji ───────────────────────────────────────────────────
        if body / total < 0.1 and lower_wick >= 0.7 * total:
            record("Dragonfly Doji", 2, i, at_sup, span=1)

        # ── Piercing Line ────────────────────────────────────────────────────
        if (prev_bear and bullish and o < pl and
                cl > (po + pcl) / 2 and cl < po):
            record("Piercing Line", 2, i, at_sup, span=2)

        # ── Morning Star (3-candle) ──────────────────────────────────────────
        if abs(i) < len(df) - 1:
            pp = df.iloc[i - 2]
            ppo, pph, ppl, ppcl = float(pp["Open"]), float(pp["High"]), float(pp["Low"]), float(pp["Close"])
            pp_body = abs(ppcl - ppo)
            star_body = prev_body
            # Require: star opens at/below first close; third opens at/above star close
            star_gap_down = float(p["Open"]) <= ppcl * 1.001
            third_gap_up  = float(c["Open"]) >= float(p["Close"]) * 0.999
            if (ppcl < ppo and star_body < pp_body * 0.4 and
                    bullish and cl > (ppo + ppcl) / 2 and
                    star_gap_down and third_gap_up):
                record("Morning Star", 4, i, at_sup, span=3)

        # ── Three White Soldiers (3-candle) ─────────────────────────────────
        if i >= -3 and abs(i) + 2 <= len(df):
            c1 = df.iloc[i - 2]
            c2 = df.iloc[i - 1]
            c3 = df.iloc[i]
            if (c1["Close"] > c1["Open"] and c2["Close"] > c2["Open"] and c3["Close"] > c3["Open"] and
                    c1["Open"] <= c2["Open"] <= c1["Close"] and
                    c2["Open"] <= c3["Open"] <= c2["Close"] and
                    c2["Close"] > c1["Close"] and c3["Close"] > c2["Close"]):
                record("Three White Soldiers", 3, i, at_sup, span=3)

    patterns = [{"name": k, **v} for k, v in found.items()]
    total = min(sum(p["score"] for p in patterns), 8)

    names = ", ".join(
        p["name"] + (" @support" if p["at_support"] else "")
        for p in sorted(patterns, key=lambda x: -x["score"])
    )

    return {
        "score": total,
        "patterns": patterns,
        "note": names if names else "No bullish patterns detected",
    }
