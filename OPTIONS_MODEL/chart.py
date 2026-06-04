"""
Chart generator: 1Y daily candlestick with SMC annotations.
Panels: (1) Candles + MAs + FVG boxes + sweep markers + BOS line
        (2) Volume  (3) RSI  (4) MACD histogram
Saved to OPTIONS_MODEL/reports/[TICKER]_signal_[DATE].png
"""

import os
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import mplfinance as mpf
from datetime import datetime

REPORTS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "reports")


def _rsi_series(close: pd.Series, period: int = 14) -> pd.Series:
    delta = close.diff()
    gain = delta.clip(lower=0)
    loss = (-delta).clip(lower=0)
    ag = gain.ewm(com=period - 1, min_periods=period, adjust=False).mean()
    al = loss.ewm(com=period - 1, min_periods=period, adjust=False).mean()
    rs = ag / al.replace(0, np.nan)
    return 100 - 100 / (1 + rs)


def generate_chart(result: dict, highlight_pattern: str = None) -> str:
    """
    Build annotated chart from analysis result dict.
    highlight_pattern: if set, draws a prominent circle around that pattern's candle.
    Returns path to saved PNG.
    """
    os.makedirs(REPORTS_DIR, exist_ok=True)

    ticker = result["ticker"]
    price = result["price"]
    total_score = result["total_score"]
    leap_v = result["leap_verdict"]
    swing_v = result["swing_verdict"]
    date_str = datetime.now().strftime("%Y-%m-%d")

    df = result["_df"].copy().tail(252)  # 1Y
    if df.index.tz is not None:
        df.index = df.index.tz_localize(None)

    # ── Indicators ───────────────────────────────────────────────────────────
    rsi = _rsi_series(df["Close"])
    ma50 = df["Close"].rolling(50).mean()
    ma200 = df["Close"].rolling(200).mean()

    hist_raw = result.get("_histogram_series")
    macd_raw = result.get("_macd_series")
    sig_raw = result.get("_signal_series")

    if hist_raw is not None:
        histogram = hist_raw.reindex(df.index)
        macd_line = macd_raw.reindex(df.index)
        sig_line = sig_raw.reindex(df.index)
    else:
        macd_line = sig_line = histogram = pd.Series(0, index=df.index)

    # MACD histogram split for color
    hist_pos = histogram.clip(lower=0)
    hist_neg = histogram.clip(upper=0)

    # ── addplot list ─────────────────────────────────────────────────────────
    ap = [
        mpf.make_addplot(ma50, panel=0, color="#3B82F6", width=1.2, label="50 MA"),
        mpf.make_addplot(ma200, panel=0, color="#F59E0B", width=1.5, label="200 MA"),
        mpf.make_addplot(rsi, panel=2, color="#8B5CF6", width=1.2, ylabel="RSI"),
        # RSI 30/70 reference lines
        mpf.make_addplot(pd.Series(30, index=df.index), panel=2, color="green",
                         linestyle="--", width=0.8),
        mpf.make_addplot(pd.Series(70, index=df.index), panel=2, color="red",
                         linestyle="--", width=0.8),
        mpf.make_addplot(macd_line, panel=3, color="#06B6D4", width=1.0, ylabel="MACD"),
        mpf.make_addplot(sig_line, panel=3, color="#F97316", width=1.0),
        mpf.make_addplot(hist_pos, panel=3, type="bar", color="#22C55E", alpha=0.6),
        mpf.make_addplot(hist_neg, panel=3, type="bar", color="#EF4444", alpha=0.6),
    ]

    # ── FVG boxes ─────────────────────────────────────────────────────────────
    fvgs = result.get("_fvgs", [])
    chart_start = df.index[0]
    fvg_patches = []
    for fvg in fvgs:
        if fvg.get("type") == "bullish" and not fvg.get("filled"):
            if fvg["date"] >= chart_start:
                fvg_patches.append(fvg)

    # ── Figure ────────────────────────────────────────────────────────────────
    style = mpf.make_mpf_style(
        base_mpf_style="nightclouds",
        gridstyle=":",
        gridcolor="#374151",
        facecolor="#111827",
        figcolor="#111827",
        rc={"axes.labelcolor": "#D1D5DB", "xtick.color": "#9CA3AF",
            "ytick.color": "#9CA3AF"},
    )

    leap_tag = "[STRONG]" if "STRONG" in leap_v else ("[MOD]" if "MODERATE" in leap_v else "[NONE]")
    swing_tag = "[STRONG]" if "STRONG" in swing_v else ("[MOD]" if "MODERATE" in swing_v else "[NONE]")
    title = (
        f"{ticker}  |  Score {total_score}/53  |  "
        f"LEAP {leap_tag}   SWING {swing_tag}"
    )

    fig, axes = mpf.plot(
        df,
        type="candle",
        volume=True,
        addplot=ap,
        style=style,
        title=title,
        panel_ratios=(4, 1, 1.5, 1.5),
        figsize=(16, 12),
        returnfig=True,
        tight_layout=True,
        datetime_format="%b %Y",
    )

    ax_main = axes[0]

    # ── Annotate FVG boxes on main panel ─────────────────────────────────────
    xlim = ax_main.get_xlim()
    for fvg in fvg_patches[-6:]:  # Draw last 6 unfilled bullish FVGs
        try:
            x_pos = df.index.get_loc(fvg["date"])
            rect = mpatches.FancyArrowPatch(
                posA=(x_pos, fvg["bottom"]),
                posB=(len(df) - 1, fvg["bottom"]),
            )
            ax_main.axhspan(fvg["bottom"], fvg["top"],
                            xmin=x_pos / len(df), xmax=1.0,
                            alpha=0.12, color="#10B981", zorder=1)
        except Exception:
            pass

    # ── BOS horizontal line ───────────────────────────────────────────────────
    bos_level = result.get("_bos_level")
    if bos_level:
        ax_main.axhline(bos_level, color="#F59E0B", linestyle="--",
                        linewidth=0.9, alpha=0.8, label=f"BOS ${bos_level:.2f}")

    # ── Resistance target ─────────────────────────────────────────────────────
    resistance = result.get("_resistance")
    if resistance and resistance != bos_level:
        ax_main.axhline(resistance, color="#EF4444", linestyle="--",
                        linewidth=0.9, alpha=0.7, label=f"Resistance ${resistance:.2f}")

    # ── Liquidity sweep marker ────────────────────────────────────────────────
    sweep_price = result.get("_sweep_price")
    if sweep_price:
        ax_main.axhline(sweep_price, color="#A78BFA", linestyle=":",
                        linewidth=1.0, alpha=0.8, label=f"SSL Sweep ${sweep_price:.2f}")

    # ── Current price line ────────────────────────────────────────────────────
    ax_main.axhline(price, color="#60A5FA", linestyle="-",
                    linewidth=0.6, alpha=0.5)

    # ── RSI 50 midline ────────────────────────────────────────────────────────
    ax_rsi = axes[4]
    ax_rsi.axhline(50, color="#6B7280", linestyle=":", linewidth=0.7, alpha=0.6)

    # ── Legend ────────────────────────────────────────────────────────────────
    handles = [
        mpatches.Patch(color="#3B82F6", label="50 MA"),
        mpatches.Patch(color="#F59E0B", label="200 MA"),
        mpatches.Patch(color="#10B981", alpha=0.5, label="Bullish FVG"),
    ]
    if bos_level:
        handles.append(mpatches.Patch(color="#F59E0B", label=f"BOS ${bos_level:.2f}"))
    if sweep_price:
        handles.append(mpatches.Patch(color="#A78BFA", label=f"SSL Sweep ${sweep_price:.2f}"))
    ax_main.legend(handles=handles, loc="upper left", fontsize=7,
                   framealpha=0.3, facecolor="#1F2937")

    # ── Pattern markers ───────────────────────────────────────────────────────
    patterns = result.get("signals", {}).get("candles", {}).get("patterns", [])
    pattern_colors = {
        "Morning Star": "#F59E0B",
        "Bullish Engulfing": "#10B981",
        "Three White Soldiers": "#22C55E",
        "Hammer": "#60A5FA",
        "Piercing Line": "#818CF8",
        "Bullish Harami": "#A78BFA",
        "Dragonfly Doji": "#34D399",
    }

    highlight_idx = None
    for pat in patterns:
        pat_date = pat.get("candle_date")
        if not pat_date:
            continue
        try:
            # Find index position in the 1Y chart slice
            match = df.index[df.index.astype(str).str[:10] == pat_date]
            if match.empty:
                continue
            x_idx = df.index.get_loc(match[0])
            candle_low = float(df["Low"].iloc[x_idx])
            color = pattern_colors.get(pat["name"], "#E5E7EB")

            is_highlight = (highlight_pattern and
                            pat["name"].lower().replace(" ", "_") ==
                            highlight_pattern.lower().replace(" ", "_"))

            if is_highlight:
                highlight_idx = (x_idx, candle_low, pat["name"], color)
            else:
                # Small triangle marker below the candle
                ax_main.annotate(
                    "",
                    xy=(x_idx, candle_low * 0.995),
                    xytext=(x_idx, candle_low * 0.985),
                    arrowprops=dict(arrowstyle="->", color=color, lw=1.2),
                    zorder=6,
                )
                ax_main.text(
                    x_idx, candle_low * 0.982,
                    pat["name"][:3],
                    color=color, fontsize=6, ha="center", va="top",
                    zorder=7,
                )
        except Exception:
            pass

    # Highlighted pattern — prominent circle + label
    if highlight_idx:
        x_idx, candle_low, pat_name, color = highlight_idx
        candle_high = float(df["High"].iloc[x_idx])
        candle_range = candle_high - candle_low
        pad = candle_range * 1.5 + price * 0.005

        circle = plt.Circle(
            (x_idx, (candle_high + candle_low) / 2),
            pad, color=color, fill=False, linewidth=2.0, zorder=8,
        )
        ax_main.add_patch(circle)
        ax_main.annotate(
            f"◀ {pat_name}",
            xy=(x_idx + pad, (candle_high + candle_low) / 2),
            fontsize=9, color=color, fontweight="bold", va="center", zorder=9,
        )

    # ── Save ─────────────────────────────────────────────────────────────────
    suffix = f"_{highlight_pattern}" if highlight_pattern else ""
    filename = f"{ticker}_signal_{date_str}{suffix}.png"
    filepath = os.path.join(REPORTS_DIR, filename)
    fig.savefig(filepath, dpi=150, bbox_inches="tight", facecolor="#111827")
    plt.close(fig)

    return filepath


def generate_intraday_chart(ticker: str) -> tuple:
    """
    Build 1-day 5-min candlestick chart with VWAP, prior H/L, and pattern markers.
    Returns (filepath, patterns_list) where patterns_list has name/time/index entries.
    """
    import yfinance as yf

    os.makedirs(REPORTS_DIR, exist_ok=True)
    date_str = datetime.now().strftime("%Y-%m-%d")

    t = yf.Ticker(ticker)
    df = t.history(period="1d", interval="5m", prepost=False, auto_adjust=True)
    if df.empty:
        raise ValueError(f"No intraday data for {ticker}")
    if df.index.tz is not None:
        df.index = df.index.tz_localize(None)
    df = df[["Open", "High", "Low", "Close", "Volume"]].dropna()

    # Prior session H/L
    daily = t.history(period="5d", interval="1d", auto_adjust=True)
    prior_high = round(float(daily["High"].iloc[-2]), 2) if len(daily) >= 2 else None
    prior_low  = round(float(daily["Low"].iloc[-2]),  2) if len(daily) >= 2 else None

    # VWAP
    typical = (df["High"] + df["Low"] + df["Close"]) / 3
    vwap    = (typical * df["Volume"]).cumsum() / df["Volume"].cumsum()

    # RSI (14-period on 5-min)
    rsi = _rsi_series(df["Close"], 14)

    # ── Pattern detection on 5-min bars ──────────────────────────────────────
    pat_colors = {
        "Hammer":            "#60A5FA",
        "Bullish Engulfing": "#10B981",
        "Morning Star":      "#F59E0B",
        "Dragonfly Doji":    "#34D399",
        "Bearish Engulfing": "#EF4444",
        "Shooting Star":     "#F97316",
    }
    avg_vol = float(df["Volume"].mean()) if "Volume" in df.columns else 1

    detected = []
    for i in range(2, len(df)):
        c  = df.iloc[i]
        p1 = df.iloc[i-1]
        p2 = df.iloc[i-2]
        body         = c["Close"] - c["Open"]
        total_range  = c["High"] - c["Low"]
        lower_shadow = min(c["Open"], c["Close"]) - c["Low"]
        upper_shadow = c["High"] - max(c["Open"], c["Close"])
        p1_body      = abs(p1["Close"] - p1["Open"])
        if total_range < 1e-6:
            continue

        # Volume spike check
        bar_vol    = float(c["Volume"]) if "Volume" in df.columns else 0
        vol_conf   = avg_vol > 0 and bar_vol >= avg_vol * 1.5

        name = None
        span = 1
        # Hammer: lower wick >= 2x body, upper wick <= 30% body, bullish close
        if (body > 0 and lower_shadow >= 2 * abs(body) and
                upper_shadow <= 0.3 * abs(body) and abs(body) / total_range < 0.4):
            name = "Hammer"
        # Dragonfly Doji
        elif abs(body) < total_range * 0.08 and lower_shadow > total_range * 0.65:
            name = "Dragonfly Doji"
        # Bullish Engulfing: body must exceed prior body
        elif (body > 0 and p1["Close"] < p1["Open"] and
              c["Open"] <= p1["Close"] and c["Close"] >= p1["Open"] and
              abs(body) > p1_body):
            name, span = "Bullish Engulfing", 2
        # Bearish Engulfing: body must exceed prior body
        elif (body < 0 and p1["Close"] > p1["Open"] and
              c["Open"] >= p1["Close"] and c["Close"] <= p1["Open"] and
              abs(body) > p1_body):
            name, span = "Bearish Engulfing", 2
        # Shooting Star
        elif (body < 0 and upper_shadow >= 2 * abs(body) and
              lower_shadow <= 0.3 * abs(body)):
            name = "Shooting Star"
        # Morning Star: gap requirements — star opens ≤ first close, third opens ≥ star close
        elif (p2["Close"] < p2["Open"] and
              abs(p1["Close"] - p1["Open"]) < (p2["High"] - p2["Low"]) * 0.3 and
              body > 0 and c["Close"] > (p2["Open"] + p2["Close"]) / 2 and
              float(p1["Open"]) <= float(p2["Close"]) * 1.001 and
              float(c["Open"]) >= float(p1["Close"]) * 0.999):
            name, span = "Morning Star", 3

        if name:
            time_str = str(df.index[i])[:16].replace(" ", "T")
            detected.append({"name": name, "index": i, "span": span,
                             "time": time_str, "close": round(float(c["Close"]), 2),
                             "vol_confirmed": vol_conf})

    # Deduplicate — keep last of each name within 3-bar windows
    seen, clean = {}, []
    for p in reversed(detected):
        k = p["name"]
        if k not in seen or p["index"] > seen[k] + 3:
            clean.append(p)
            seen[k] = p["index"]
    detected = list(reversed(clean))

    # ── Build chart ───────────────────────────────────────────────────────────
    ap = [
        mpf.make_addplot(vwap, panel=0, color="#F59E0B", width=1.3, linestyle="--", label="VWAP"),
        mpf.make_addplot(rsi,  panel=2, color="#8B5CF6", width=1.2, ylabel="RSI"),
        mpf.make_addplot(pd.Series(30, index=df.index), panel=2, color="green",
                         linestyle="--", width=0.7),
        mpf.make_addplot(pd.Series(70, index=df.index), panel=2, color="red",
                         linestyle="--", width=0.7),
    ]

    style = mpf.make_mpf_style(
        base_mpf_style="nightclouds",
        gridstyle=":",
        gridcolor="#374151",
        facecolor="#111827",
        figcolor="#111827",
        rc={"axes.labelcolor": "#D1D5DB", "xtick.color": "#9CA3AF",
            "ytick.color": "#9CA3AF"},
    )

    cur_price = round(float(df["Close"].iloc[-1]), 2)
    fig, axes = mpf.plot(
        df,
        type="candle",
        volume=True,
        addplot=ap,
        style=style,
        title=f"{ticker}  |  1-Day 5m  |  ${cur_price}",
        panel_ratios=(4, 1, 1.5),
        figsize=(16, 10),
        returnfig=True,
        tight_layout=True,
        datetime_format="%H:%M",
    )

    ax_main = axes[0]

    # Prior session H/L lines
    if prior_high:
        ax_main.axhline(prior_high, color="#F97316", linestyle="--",
                        linewidth=0.9, alpha=0.8, label=f"Prior H ${prior_high}")
    if prior_low:
        ax_main.axhline(prior_low, color="#22C55E", linestyle="--",
                        linewidth=0.9, alpha=0.8, label=f"Prior L ${prior_low}")
    ax_main.axhline(cur_price, color="#60A5FA", linestyle="-",
                    linewidth=0.5, alpha=0.4)

    handles = [mpatches.Patch(color="#F59E0B", label="VWAP")]
    if prior_high:
        handles.append(mpatches.Patch(color="#F97316", label=f"Prior H ${prior_high}"))
    if prior_low:
        handles.append(mpatches.Patch(color="#22C55E", label=f"Prior L ${prior_low}"))
    ax_main.legend(handles=handles, loc="upper left", fontsize=7,
                   framealpha=0.3, facecolor="#1F2937")

    # Pattern markers
    for pat in detected:
        i     = pat["index"]
        color = pat_colors.get(pat["name"], "#E5E7EB")
        candle_low = float(df["Low"].iloc[i])
        ax_main.annotate(
            "",
            xy=(i, candle_low * 0.9985),
            xytext=(i, candle_low * 0.994),
            arrowprops=dict(arrowstyle="->", color=color, lw=1.2),
            zorder=6,
        )
        ax_main.text(i, candle_low * 0.992, pat["name"][:3],
                     color=color, fontsize=6, ha="center", va="top", zorder=7)

    axes[4].axhline(50, color="#6B7280", linestyle=":", linewidth=0.7, alpha=0.6)

    filename = f"{ticker}_intraday_{date_str}.png"
    filepath = os.path.join(REPORTS_DIR, filename)
    fig.savefig(filepath, dpi=150, bbox_inches="tight", facecolor="#111827")
    plt.close(fig)

    return filepath, detected


def generate_intraday_zoom(ticker: str, pattern_index: int) -> str:
    """
    Generate a 20-candle zoom on the intraday chart centered on pattern_index.
    """
    import yfinance as yf

    os.makedirs(REPORTS_DIR, exist_ok=True)
    date_str = datetime.now().strftime("%Y-%m-%d")

    t = yf.Ticker(ticker)
    df = t.history(period="1d", interval="5m", prepost=False, auto_adjust=True)
    if df.empty:
        raise ValueError(f"No intraday data for {ticker}")
    if df.index.tz is not None:
        df.index = df.index.tz_localize(None)
    df = df[["Open", "High", "Low", "Close", "Volume"]].dropna()

    start = max(0, pattern_index - 8)
    end   = min(len(df), pattern_index + 12)
    zoom  = df.iloc[start:end].copy()
    local = pattern_index - start

    vwap_full = ((df["High"]+df["Low"]+df["Close"])/3 * df["Volume"]).cumsum() / df["Volume"].cumsum()
    vwap_zoom = vwap_full.iloc[start:end].reindex(zoom.index)

    ap = [mpf.make_addplot(vwap_zoom, panel=0, color="#F59E0B", width=1.3,
                           linestyle="--", label="VWAP")]

    style = mpf.make_mpf_style(
        base_mpf_style="nightclouds", gridstyle=":",
        gridcolor="#374151", facecolor="#111827", figcolor="#111827",
        rc={"axes.labelcolor": "#D1D5DB", "xtick.color": "#9CA3AF", "ytick.color": "#9CA3AF"},
    )

    fig, axes = mpf.plot(zoom, type="candle", volume=True, addplot=ap,
                         style=style, title=f"{ticker}  |  Intraday Zoom  |  Bar {pattern_index}",
                         panel_ratios=(5, 1), figsize=(12, 7),
                         returnfig=True, tight_layout=True, datetime_format="%H:%M")

    ax_main = axes[0]
    y_lo, y_hi  = ax_main.get_ylim()
    pr = y_hi - y_lo
    c_high = float(zoom["High"].iloc[local])
    ax_main.annotate("", xy=(local, c_high + pr*0.04),
                     xytext=(local, c_high + pr*0.13),
                     arrowprops=dict(arrowstyle="-|>", color="#F59E0B", lw=2.5,
                                     mutation_scale=20), zorder=12)

    filename = f"{ticker}_intraday_zoom_{pattern_index}_{date_str}.png"
    filepath = os.path.join(REPORTS_DIR, filename)
    fig.savefig(filepath, dpi=150, bbox_inches="tight", facecolor="#111827")
    plt.close(fig)
    return filepath


def generate_zoom_chart(result: dict, pattern_name: str) -> str:
    """
    Generate a focused 40-candle zoom chart centered on a specific pattern candle.
    Returns path to saved PNG, or raises if pattern not found.
    """
    os.makedirs(REPORTS_DIR, exist_ok=True)

    ticker = result["ticker"]
    date_str = datetime.now().strftime("%Y-%m-%d")
    df_full = result["_df"].copy().tail(252)
    if df_full.index.tz is not None:
        df_full.index = df_full.index.tz_localize(None)

    bull_patterns = result.get("signals", {}).get("candles", {}).get("patterns", [])
    bear_patterns = result.get("put_swing_signals", {}).get("candles", {}).get("patterns", [])
    patterns = bull_patterns + bear_patterns
    target_pat = None
    norm_name = pattern_name.lower().replace(" ", "_")
    for p in patterns:
        if p["name"].lower().replace(" ", "_") == norm_name:
            target_pat = p
            break

    if target_pat is None:
        raise ValueError(f"Pattern '{pattern_name}' not found in analysis results")

    pat_date = target_pat.get("candle_date", "")
    match = df_full.index[df_full.index.astype(str).str[:10] == pat_date]
    if match.empty:
        raise ValueError(f"No candle found for date {pat_date}")

    center_pos = df_full.index.get_loc(match[0])
    span_size  = target_pat.get("candle_span", 1)
    # tight window: 5 candles before pattern start, pattern candles, 5 after
    pad_before = 5
    pad_after  = 5
    start = max(0, center_pos - (span_size - 1) - pad_before)
    end   = min(len(df_full), center_pos + pad_after + 1)
    df = df_full.iloc[start:end].copy()
    pat_local_pos = center_pos - start

    ma50_full = df_full["Close"].rolling(50, min_periods=1).mean()
    ma50 = ma50_full.iloc[start:end].reindex(df.index)

    ap = [
        mpf.make_addplot(ma50, panel=0, color="#3B82F6", width=1.4, label="50 MA"),
    ]

    style = mpf.make_mpf_style(
        base_mpf_style="nightclouds",
        gridstyle=":",
        gridcolor="#374151",
        facecolor="#111827",
        figcolor="#111827",
        rc={"axes.labelcolor": "#D1D5DB", "xtick.color": "#9CA3AF",
            "ytick.color": "#9CA3AF"},
    )

    pat_colors = {
        "Morning Star": "#F59E0B",
        "Bullish Engulfing": "#10B981",
        "Three White Soldiers": "#22C55E",
        "Hammer": "#60A5FA",
        "Piercing Line": "#818CF8",
        "Bullish Harami": "#A78BFA",
        "Dragonfly Doji": "#34D399",
    }
    color = pat_colors.get(target_pat["name"], "#E5E7EB")

    title = f"{ticker}  |  {target_pat['name']}  |  {pat_date}"

    fig, axes = mpf.plot(
        df,
        type="candle",
        volume=True,
        addplot=ap,
        style=style,
        title=title,
        panel_ratios=(5, 1),
        figsize=(12, 7),
        returnfig=True,
        tight_layout=True,
        datetime_format="%b %d",
    )

    ax_main = axes[0]

    try:
        span      = target_pat.get("candle_span", 1)
        first_pos = max(0, pat_local_pos - (span - 1))

        # Arrow points DOWN from above — always has room above candles
        y_lo, y_hi  = ax_main.get_ylim()
        price_range = y_hi - y_lo
        gap      = price_range * 0.04   # space above wick → arrowhead tip
        shaft    = price_range * 0.09   # arrow shaft length

        all_highs = []
        for offset in range(span):
            ci = first_pos + offset
            if ci >= len(df):
                continue
            c_high = float(df["High"].iloc[ci])
            all_highs.append(c_high)

            tip_y   = c_high + gap           # arrowhead lands just above wick
            start_y = tip_y + shaft          # shaft starts further above

            # Arrow pointing DOWN to the candle
            ax_main.annotate(
                "",
                xy=(ci, tip_y),
                xytext=(ci, start_y),
                arrowprops=dict(
                    arrowstyle="-|>",
                    color=color,
                    lw=2.5,
                    mutation_scale=20,
                ),
                zorder=12,
            )

            # For multi-candle patterns label each arrow C1/C2/C3; single-candle needs no per-arrow label
            if span > 1:
                ax_main.text(
                    ci, start_y + price_range * 0.01,
                    f"C{offset + 1}",
                    fontsize=11, color=color, fontweight="bold",
                    ha="center", va="bottom", zorder=13,
                )

        # Pattern name in a box above everything, centered over all pattern candles
        at_sup    = target_pat.get("at_support", False)
        name_text = target_pat["name"] + (" · @ Support" if at_sup else "")
        center_x  = (first_pos + pat_local_pos) / 2
        top_y     = max(all_highs) + gap + shaft + price_range * 0.06
        ax_main.text(
            center_x, top_y,
            name_text,
            fontsize=11, color=color, fontweight="bold",
            ha="center", va="bottom",
            bbox=dict(boxstyle="round,pad=0.45", facecolor="#0d1117",
                      edgecolor=color, linewidth=2.0, alpha=0.97),
            zorder=14,
        )

    except Exception:
        pass

    filename = f"{ticker}_zoom_{norm_name}_{date_str}.png"
    filepath = os.path.join(REPORTS_DIR, filename)
    fig.savefig(filepath, dpi=150, bbox_inches="tight", facecolor="#111827")
    plt.close(fig)

    return filepath
