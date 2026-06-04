"""
Dealer Gamma Exposure (GEX) engine.

Assumption: dealers are short gamma on both calls and puts
(they sold calls and puts to retail/institutional buyers).

Call GEX = +OI × Γ × 100 × S  (short calls → sell into rallies)
Put GEX  = -OI × Γ × 100 × S  (short puts → buy dips)
Net GEX  = Σ(Call GEX) + Σ(Put GEX)

Net GEX > 0  → dealers net long gamma → vol suppression, price pinning
Net GEX < 0  → dealers net short gamma → vol expansion, moves amplify
Net GEX = 0  → gamma flip level (most important transition zone)

Gamma wall = strike with highest call GEX (where dealers hedge hardest)
"""

import numpy as np
import pandas as pd
from scipy.stats import norm
from datetime import datetime, date
import yfinance as yf


RISK_FREE = 0.05   # 5% risk-free rate approximation
MAX_EXPIRY_DAYS = 90   # only use near-term options for GEX


def _bsm_gamma(S: float, K: float, T: float, sigma: float, r: float = RISK_FREE) -> float:
    if T < 1 / 365 or sigma < 0.005 or S <= 0 or K <= 0:
        return 0.0
    try:
        d1 = (np.log(S / K) + (r + 0.5 * sigma ** 2) * T) / (sigma * np.sqrt(T))
        return float(norm.pdf(d1) / (S * sigma * np.sqrt(T)))
    except Exception:
        return 0.0


def compute_gex(ticker: str, price: float = None) -> dict:
    """
    Compute dealer GEX for a single ticker.

    Returns
    -------
    dict with keys:
        gex_total       : net GEX in dollars (+ = positive gamma)
        gamma_wall      : strike with maximum call GEX (primary resistance/magnet)
        gamma_wall_dist : % distance from price to gamma wall (+ = wall above price)
        put_wall        : strike with maximum put GEX magnitude (support magnet)
        put_wall_dist   : % distance to put wall
        flip_level      : nearest strike where cumulative GEX crosses zero
        regime          : 'positive' | 'negative' | 'neutral'
        score           : 0-4 for bullish scoring
        put_score       : 0-4 for bearish scoring
        note            : human-readable summary
        gex_by_strike   : list of top-30 rows for charting
        price           : spot price used
    """
    try:
        tk = yf.Ticker(ticker)
        if price is None or price <= 0:
            try:
                price = float(tk.fast_info.get("lastPrice") or tk.fast_info.get("last_price") or 0)
            except Exception:
                pass
            if not price:
                hist = tk.history(period="1d")
                price = float(hist["Close"].iloc[-1]) if not hist.empty else 0
        if price <= 0:
            return _no_gex(price)

        today    = date.today()
        expiries = tk.options
        if not expiries:
            return _no_gex(price)

        gex_map: dict[float, dict] = {}

        for exp_str in expiries:
            try:
                exp_date = datetime.strptime(exp_str, "%Y-%m-%d").date()
            except ValueError:
                continue
            T = (exp_date - today).days / 365
            if T <= 0 or T > MAX_EXPIRY_DAYS / 365:
                continue

            try:
                chain = tk.option_chain(exp_str)
                calls = chain.calls[["strike", "openInterest", "impliedVolatility"]].dropna()
                puts  = chain.puts[ ["strike", "openInterest", "impliedVolatility"]].dropna()
            except Exception:
                continue

            # Filter to reasonable strike range
            lo, hi = price * 0.5, price * 2.0
            calls = calls[(calls["strike"] >= lo) & (calls["strike"] <= hi)]
            puts  = puts[ (puts["strike"]  >= lo) & (puts["strike"]  <= hi)]

            for _, row in calls.iterrows():
                K = float(row["strike"])
                oi = int(row["openInterest"])
                iv = float(row["impliedVolatility"])
                if oi <= 0 or iv <= 0:
                    continue
                g   = _bsm_gamma(price, K, T, iv)
                gex = oi * g * 100 * price
                if K not in gex_map:
                    gex_map[K] = {"call_gex": 0.0, "put_gex": 0.0}
                gex_map[K]["call_gex"] += gex

            for _, row in puts.iterrows():
                K = float(row["strike"])
                oi = int(row["openInterest"])
                iv = float(row["impliedVolatility"])
                if oi <= 0 or iv <= 0:
                    continue
                g   = _bsm_gamma(price, K, T, iv)
                gex = -oi * g * 100 * price
                if K not in gex_map:
                    gex_map[K] = {"call_gex": 0.0, "put_gex": 0.0}
                gex_map[K]["put_gex"] += gex

        if not gex_map:
            return _no_gex(price)

        rows = sorted(
            [{"strike": K, "call_gex": v["call_gex"], "put_gex": v["put_gex"],
              "total_gex": v["call_gex"] + v["put_gex"]}
             for K, v in gex_map.items()],
            key=lambda r: r["strike"]
        )
        df = pd.DataFrame(rows)

        gex_total = float(df["total_gex"].sum())

        # Gamma wall: strike with max call GEX (dealers' heaviest call hedge = resistance/TP magnet)
        gamma_wall_idx = df["call_gex"].idxmax()
        gamma_wall     = float(df.loc[gamma_wall_idx, "strike"])
        gamma_wall_dist = (gamma_wall - price) / price * 100

        # Put wall: strike with max |put GEX| (dealers' heaviest put hedge = support magnet)
        put_wall_idx  = df["put_gex"].idxmin()   # most negative = largest put gamma
        put_wall      = float(df.loc[put_wall_idx, "strike"])
        put_wall_dist = (put_wall - price) / price * 100

        # GEX flip level: nearest zero crossing below ATM (where GEX changes sign)
        atm_idx    = int((df["strike"] - price).abs().idxmin())
        cum_gex    = df["total_gex"].cumsum()
        flip_level = None
        for i in range(atm_idx, 0, -1):
            if cum_gex.iloc[i] * cum_gex.iloc[i - 1] <= 0:
                flip_level = float(df.iloc[i]["strike"])
                break

        regime = ("positive" if gex_total > 5e6 else
                  "negative" if gex_total < -5e6 else "neutral")

        # ── Bullish scoring (0–4) ─────────────────────────────────────────────
        # Negative GEX → moves amplify → reversal bounce stronger (+2 base)
        # Price approaching gamma wall from below → confirmed TP target
        regime_bull_pts = 2 if regime == "negative" else 1 if regime == "positive" else 0
        wall_dist_abs   = abs(gamma_wall_dist)
        if gamma_wall_dist > 0:   # wall above price
            wall_bull_pts = (3 if wall_dist_abs < 1.5 else
                             2 if wall_dist_abs < 3.5 else
                             1 if wall_dist_abs < 7.0 else 0)
        else:                     # wall below price — acts as support
            wall_bull_pts = 2 if wall_dist_abs < 2.0 else 1 if wall_dist_abs < 4.0 else 0
        bull_score = min(4, regime_bull_pts + wall_bull_pts)

        # ── Bearish scoring (0–4) ─────────────────────────────────────────────
        # Negative GEX → amplified moves → puts print better
        # Price below gamma wall (wall overhead as resistance) → confirms short
        regime_bear_pts = 2 if regime == "negative" else 0
        if gamma_wall_dist > 0:   # wall above price = overhead resistance
            wall_bear_pts = (2 if wall_dist_abs < 3.0 else
                             1 if wall_dist_abs < 6.0 else 0)
        else:
            wall_bear_pts = 0
        bear_score = min(4, regime_bear_pts + wall_bear_pts)

        # ── Note ──────────────────────────────────────────────────────────────
        def _fmt(v):
            a = abs(v)
            return f"${a/1e9:.1f}B" if a >= 1e9 else f"${a/1e6:.0f}M" if a >= 1e6 else f"${a/1e3:.0f}K"

        sign   = "+" if gex_total >= 0 else "−"
        note   = (f"GEX {sign}{_fmt(gex_total)} ({regime} gamma) | "
                  f"Gamma wall ${gamma_wall:.2f} ({gamma_wall_dist:+.1f}%) | "
                  f"Put wall ${put_wall:.2f} ({put_wall_dist:+.1f}%)")
        if flip_level:
            note += f" | Flip ~${flip_level:.2f}"

        # Keep top 30 strikes for chart (centered around ATM)
        start = max(0, atm_idx - 15)
        end   = min(len(rows), atm_idx + 16)
        chart_rows = rows[start:end]

        return {
            "gex_total":        round(gex_total, 0),
            "gamma_wall":       round(gamma_wall, 2),
            "gamma_wall_dist":  round(gamma_wall_dist, 2),
            "put_wall":         round(put_wall, 2),
            "put_wall_dist":    round(put_wall_dist, 2),
            "flip_level":       round(flip_level, 2) if flip_level else None,
            "regime":           regime,
            "score":            bull_score,
            "put_score":        bear_score,
            "note":             note,
            "gex_by_strike":    chart_rows,
            "price":            round(price, 2),
        }

    except Exception as e:
        return _no_gex(price or 0, error=str(e))


def _no_gex(price: float, error: str = None) -> dict:
    return {
        "gex_total": 0, "gamma_wall": None, "gamma_wall_dist": None,
        "put_wall": None, "put_wall_dist": None, "flip_level": None,
        "regime": "neutral", "score": 0, "put_score": 0,
        "note": f"GEX unavailable{': ' + error if error else ''}",
        "gex_by_strike": [], "price": round(price, 2) if price else 0,
    }


def compute_market_gamma(symbols: list = None) -> dict:
    """
    Compute aggregate market gamma regime using SPY, QQQ, IWM.
    Returns macro regime string + per-symbol GEX.
    """
    symbols = symbols or ["SPY", "QQQ", "IWM"]
    results = {}
    for sym in symbols:
        results[sym] = compute_gex(sym)

    # Aggregate: weight SPY 50%, QQQ 35%, IWM 15%
    weights = {"SPY": 0.50, "QQQ": 0.35, "IWM": 0.15}
    weighted_sum = sum(
        results.get(s, {}).get("regime") == "negative" and weights.get(s, 0)
        for s in symbols
    )
    macro_regime = ("negative" if weighted_sum >= 0.35 else
                    "positive" if weighted_sum < 0.15 else "mixed")

    return {
        "macro_regime":  macro_regime,
        "symbols":       results,
        "computed_at":   str(date.today()),
    }
