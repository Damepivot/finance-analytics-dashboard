"""
Short Interest module — per-ticker data via yfinance.

Fields used:
  shortPercentOfFloat  : % of float sold short (key metric)
  shortRatio           : days to cover (short interest / avg daily volume)
  sharesShort          : total shares short
  sharesShortPriorMonth: previous month shares short

Score for bullish model:
  High short interest (> 15%) + improving price = squeeze fuel (+3)
  High short interest (10-15%) = elevated squeeze potential (+2)
  Moderate (5-10%) = neutral short float
  Low (< 5%) = no squeeze fuel (0)

Score for bearish model:
  High short interest = smart money conviction (+2)
  Increasing shorts vs prior month = momentum building (+1)
"""

import yfinance as yf
from datetime import date


def fetch_short_interest(ticker: str) -> dict:
    try:
        info = yf.Ticker(ticker).info
        si_pct   = float(info.get("shortPercentOfFloat") or 0) * 100  # convert to %
        ratio    = float(info.get("shortRatio")           or 0)
        shares   = int(info.get("sharesShort")            or 0)
        prev     = int(info.get("sharesShortPriorMonth")  or 0)
        chg_pct  = ((shares - prev) / prev * 100) if prev > 0 else 0

        # Bullish score: high SI = squeeze potential = upside fuel when stock starts moving
        if si_pct >= 20:
            bull_score = 3
            squeeze_label = "HIGH — strong squeeze potential"
        elif si_pct >= 10:
            bull_score = 2
            squeeze_label = "ELEVATED — squeeze fuel present"
        elif si_pct >= 5:
            bull_score = 1
            squeeze_label = "MODERATE — limited squeeze risk"
        else:
            bull_score = 0
            squeeze_label = "LOW — minimal short interest"

        # Bearish score: shorts increasing = institutional conviction
        bear_score = 0
        if si_pct >= 10:
            bear_score += 2
        elif si_pct >= 5:
            bear_score += 1
        if chg_pct > 10:
            bear_score += 1  # shorts building = bearish momentum

        note = (f"Short float {si_pct:.1f}% | "
                f"Days to cover {ratio:.1f} | "
                f"Short chg vs prior month {chg_pct:+.1f}% | "
                f"{squeeze_label}")

        return {
            "short_pct":    round(si_pct, 2),
            "days_to_cover": round(ratio, 1),
            "shares_short": shares,
            "shares_prev":  prev,
            "chg_pct":      round(chg_pct, 1),
            "bull_score":   bull_score,
            "bear_score":   bear_score,
            "squeeze_label": squeeze_label,
            "note":         note,
        }

    except Exception as e:
        return {
            "short_pct": 0, "days_to_cover": 0, "shares_short": 0,
            "shares_prev": 0, "chg_pct": 0,
            "bull_score": 0, "bear_score": 0,
            "squeeze_label": "unavailable",
            "note": f"Short interest unavailable: {e}",
        }


def fetch_portfolio_short_interest(tickers: list) -> dict:
    return {t: fetch_short_interest(t) for t in tickers}
