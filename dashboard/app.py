#!/usr/bin/env python3
"""
Finance Dashboard — Flask backend
Run: python3 app.py  →  http://localhost:5050
"""
from flask import Flask, jsonify, send_from_directory
import yfinance as yf
import json
import sys
import os
from pathlib import Path

# Options model path
_OPTIONS_MODEL_PARENT = str(Path(__file__).parent.parent)
if _OPTIONS_MODEL_PARENT not in sys.path:
    sys.path.insert(0, _OPTIONS_MODEL_PARENT)

app = Flask(__name__, static_folder="static")
BASE = Path(__file__).parent


def load_config():
    with open(BASE / "stocks_config.json") as f:
        return json.load(f)


def get_price_data(ticker):
    try:
        stock = yf.Ticker(ticker)
        fi = stock.fast_info

        # Prefer live premarket/AH price from 1-min history
        try:
            hist = stock.history(period="1d", prepost=True, interval="1m")
            live = float(hist["Close"].iloc[-1]) if not hist.empty else fi.last_price
        except Exception:
            live = fi.last_price or fi.previous_close

        prev = fi.previous_close or live
        change_pct = ((live - prev) / prev * 100) if prev else 0

        return {
            "price":      round(live, 2),
            "prev_close": round(prev, 2),
            "change_pct": round(change_pct, 2),
            "day_high":   round(fi.day_high  or live, 2),
            "day_low":    round(fi.day_low   or live, 2),
            "year_high":  round(fi.year_high or live, 2),
            "year_low":   round(fi.year_low  or live, 2),
        }
    except Exception as e:
        return {"error": str(e), "price": 0}


def get_rating(price, zones):
    if price <= 0 or not zones:
        return "N/A"
    if price >= zones["trim"]:
        return "TRIM"
    if price >= zones["hold"]:
        return "HOLD"
    if price >= zones["good_entry"]:
        return "GOOD ENTRY"
    if price >= zones["elite_buy"]:
        return "ELITE BUY"
    if price >= zones["generational"]:
        return "GENERATIONAL"
    return "PUT LIFE SAVINGS"


def get_boundaries(price, zones):
    if not zones or price <= 0:
        return {}

    levels = sorted([
        ("TRIM",        zones["trim"]),
        ("HOLD",        zones["hold"]),
        ("GOOD ENTRY",  zones["good_entry"]),
        ("ELITE BUY",   zones["elite_buy"]),
        ("GENERATIONAL",zones["generational"]),
    ], key=lambda x: x[1])

    above = next((b for b in levels            if b[1] > price), None)
    below = next((b for b in reversed(levels)  if b[1] < price), None)

    result = {}
    if above:
        result["to_above"] = {
            "zone":  above[0],
            "price": above[1],
            "dist":  round(above[1] - price, 2),
        }
    if below:
        result["to_below"] = {
            "zone":  below[0],
            "price": below[1],
            "dist":  round(price - below[1], 2),
        }
    return result


@app.route("/")
def index():
    return send_from_directory("static", "index.html")


# ── Options Scanner routes ────────────────────────────────────────────────────

def _serialize_result(r: dict) -> dict:
    """Strip non-JSON-serializable chart data before returning to frontend."""
    clean = {k: v for k, v in r.items() if not k.startswith("_")}
    # Remove any remaining pandas objects buried in signals
    def _safe(obj):
        if isinstance(obj, dict):
            return {k: _safe(v) for k, v in obj.items() if not k.endswith("_series")}
        if isinstance(obj, list):
            return [_safe(i) for i in obj]
        try:
            import pandas as pd, numpy as np
            if isinstance(obj, (pd.Series, pd.DataFrame)):
                return None
            if isinstance(obj, (np.bool_,)):
                return bool(obj)
            if isinstance(obj, (np.integer,)):
                return int(obj)
            if isinstance(obj, (np.floating,)):
                return float(obj)
            if isinstance(obj, float) and (obj != obj):  # NaN
                return None
        except ImportError:
            pass
        return obj
    return _safe(clean)


@app.route("/api/resolve-ticker/<path:query>")
def resolve_ticker_route(query):
    try:
        from OPTIONS_MODEL.data import resolve_ticker
        result = resolve_ticker(query)
        return jsonify({"ok": True, **result})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/options-scan/<ticker>")
def options_scan_single(ticker):
    try:
        from OPTIONS_MODEL.scoring import run_full_analysis
        from OPTIONS_MODEL.chart import generate_chart
        result = run_full_analysis(ticker.upper())
        chart_path = generate_chart(result)
        chart_filename = os.path.basename(chart_path)
        clean = _serialize_result(result)
        clean["chart_file"] = chart_filename
        return jsonify({"ok": True, "data": clean})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/options-scan-all")
def options_scan_all():
    try:
        from OPTIONS_MODEL.scoring import run_full_analysis
        config = load_config()
        tickers = config.get("active_tickers", [])
        results = []
        for t in tickers:
            try:
                r = run_full_analysis(t)
                results.append({
                    "ticker":           r["ticker"],
                    "price":            r["price"],
                    "leap_verdict":     r["leap_verdict"],
                    "leap_score":       r.get("leap_score", 0),
                    "leap_max":         r.get("leap_max", 0),
                    "swing_verdict":    r["swing_verdict"],
                    "swing_score":      r.get("swing_score", 0),
                    "swing_max":        r.get("swing_max", 0),
                    "daytrade_verdict": r.get("daytrade_verdict", ""),
                    "daytrade_score":   r.get("daytrade_score", 0),
                    "daytrade_max":     r.get("daytrade_max", 0),
                    "put_swing_verdict":r.get("put_swing_verdict", ""),
                    "put_swing_score":  r.get("put_swing_score", 0),
                    "put_dt_verdict":   r.get("put_dt_verdict", ""),
                    "put_dt_score":     r.get("put_dt_score", 0),
                    "market_label":     r["signals"]["market_regime"].get("label", ""),
                })
            except Exception as exc:
                results.append({"ticker": t, "error": str(exc)})
        results.sort(key=lambda x: x.get("leap_score", 0) + x.get("swing_score", 0), reverse=True)
        return jsonify({"ok": True, "data": results})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/put-scan/<ticker>")
def put_scan_single(ticker):
    try:
        from OPTIONS_MODEL.scoring import run_full_analysis
        from OPTIONS_MODEL.chart import generate_chart
        result = run_full_analysis(ticker.upper())
        chart_path = generate_chart(result)
        chart_filename = os.path.basename(chart_path)
        clean = _serialize_result(result)
        clean["chart_file"] = chart_filename
        return jsonify({"ok": True, "data": clean})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/put-scan-all")
def put_scan_all():
    try:
        from OPTIONS_MODEL.scoring import run_full_analysis
        config  = load_config()
        tickers = config.get("active_tickers", [])
        results = []
        for t in tickers:
            try:
                r = run_full_analysis(t)
                results.append({
                    "ticker":           r["ticker"],
                    "price":            r["price"],
                    "put_swing_verdict":r.get("put_swing_verdict", ""),
                    "put_swing_score":  r.get("put_swing_score", 0),
                    "put_swing_max":    r.get("put_swing_max", 0),
                    "put_dt_verdict":   r.get("put_dt_verdict", ""),
                    "put_dt_score":     r.get("put_dt_score", 0),
                    "put_dt_max":       r.get("put_dt_max", 0),
                    "market_label":     r["signals"]["market_regime"].get("label", ""),
                })
            except Exception as exc:
                results.append({"ticker": t, "error": str(exc)})
        results.sort(key=lambda x: x.get("put_swing_score", 0) + x.get("put_dt_score", 0), reverse=True)
        return jsonify({"ok": True, "data": results})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/options-chart/<filename>")
def options_chart(filename):
    chart_dir = Path(__file__).parent.parent / "OPTIONS_MODEL" / "reports"
    return send_from_directory(str(chart_dir), filename)


# ── Backtest summary route ────────────────────────────────────────────────────

@app.route("/api/backtest/summary")
def backtest_summary():
    import glob, pandas as pd, numpy as np
    reports = Path(__file__).parent.parent / "OPTIONS_MODEL" / "reports"

    def _latest(pattern):
        files = sorted(glob.glob(str(reports / pattern)))
        return files[-1] if files else None

    def _nan_safe(v):
        if v is None: return None
        try:
            f = float(v)
            return None if (f != f) else round(f, 1)
        except: return v

    try:
        # ── Call backtest ──────────────────────────────────────────────────
        call_file = _latest("backtest_*.csv")
        put_file  = _latest("put_backtest_*.csv")
        if not call_file:
            return jsonify({"ok": False, "error": "No backtest CSV found"}), 404

        dc = pd.read_csv(call_file)
        dp = pd.read_csv(put_file) if put_file else pd.DataFrame()

        # Verdict summary
        def verdict_summary(df, score_col, verdict_col, touch_col="opt_touch_50"):
            rows = []
            for v in df[verdict_col].dropna().unique():
                sub = df[df[verdict_col] == v]
                elig = sub[sub["opt_eligible"] == True] if "opt_eligible" in sub else sub
                n = len(elig)
                if n == 0: continue
                win = round(elig[touch_col].mean() * 100, 1) if touch_col in elig else None
                win10 = round(elig["opt_touch_10"].mean() * 100, 1) if "opt_touch_10" in elig else None
                avg_score = round(elig[score_col].mean(), 1)
                rows.append({"verdict": v, "n": n, "avg_score": avg_score,
                             "win_10": win10, "win_50": win})
            return sorted(rows, key=lambda x: x["avg_score"], reverse=True)

        # Score sensitivity
        def sensitivity(df, score_col, touch_col="opt_touch_50"):
            thresholds = list(range(12, 45, 3))
            rows = []
            elig = df[df["opt_eligible"] == True] if "opt_eligible" in df else df
            for t in thresholds:
                sub = elig[elig[score_col] >= t]
                n = len(sub)
                if n < 5: continue
                rows.append({
                    "score_min": t,
                    "n": n,
                    "win_10":  _nan_safe(sub["opt_touch_10"].mean() * 100) if "opt_touch_10" in sub else None,
                    "win_25":  _nan_safe(sub["opt_touch_25"].mean() * 100) if "opt_touch_25" in sub else None,
                    "win_50":  _nan_safe(sub[touch_col].mean() * 100),
                    "win_100": _nan_safe(sub["opt_touch_100"].mean() * 100) if "opt_touch_100" in sub else None,
                    "avg_peak":_nan_safe(sub["opt_peak_pct"].mean()),
                })
            return rows

        # Year-by-year for prime signals
        def year_by_year(df, score_col, verdict_col, prime_label, touch_col="opt_touch_50"):
            elig = df[(df[verdict_col] == prime_label) & (df["opt_eligible"] == True)] if "opt_eligible" in df else df[df[verdict_col] == prime_label]
            elig = elig.copy()
            elig["year"] = pd.to_datetime(elig["date"]).dt.year
            rows = []
            for yr, grp in elig.groupby("year"):
                rows.append({
                    "year": int(yr), "n": len(grp),
                    "win_50": _nan_safe(grp[touch_col].mean() * 100),
                    "win_10": _nan_safe(grp["opt_touch_10"].mean() * 100) if "opt_touch_10" in grp else None,
                    "avg_score": _nan_safe(grp[score_col].mean()),
                })
            return rows

        # Multi-horizon
        def multi_horizon(df, verdict_col, prime_label):
            sub = df[df[verdict_col] == prime_label]
            windows = [("1d",1), ("7d",7), ("30d",30), ("90d",90), ("180d",180), ("365d",365)]
            rows = []
            for label, days in windows:
                col = f"mw_touch50_{label}"
                ecol = f"mw_elig_{label}"
                if col not in sub.columns: continue
                elig = sub[sub[ecol] == True] if ecol in sub.columns else sub
                n = len(elig)
                if n == 0: continue
                rows.append({"window": label, "days": days, "n": n,
                             "win_50": _nan_safe(elig[col].mean() * 100)})
            return rows

        call_date = Path(call_file).stem.replace("backtest_", "")
        put_date  = Path(put_file).stem.replace("put_backtest_", "") if put_file else None

        result = {
            "call": {
                "date": call_date,
                "total_signals": len(dc),
                "verdicts":      verdict_summary(dc, "swing_score", "swing_verdict"),
                "sensitivity":   sensitivity(dc, "swing_score"),
                "year_by_year":  year_by_year(dc, "swing_score", "swing_verdict", "STRONG SWING"),
                "multi_horizon": multi_horizon(dc, "swing_verdict", "STRONG SWING"),
            },
            "put": {
                "date": put_date,
                "total_signals": len(dp) if not dp.empty else 0,
                "verdicts":      verdict_summary(dp, "put_score", "put_verdict") if not dp.empty else [],
                "sensitivity":   sensitivity(dp, "put_score") if not dp.empty else [],
                "year_by_year":  year_by_year(dp, "put_score", "put_verdict", "PRIME PUT") if not dp.empty else [],
                "multi_horizon": multi_horizon(dp, "put_verdict", "PRIME PUT") if not dp.empty else [],
            },
        }
        return jsonify({"ok": True, **result})

    except Exception as e:
        import traceback
        return jsonify({"ok": False, "error": str(e), "trace": traceback.format_exc()}), 500


# ── Forward test routes ───────────────────────────────────────────────────────

@app.route("/api/forward-test/scan", methods=["POST"])
def forward_test_scan():
    try:
        from OPTIONS_MODEL.forward_test import scan
        rows = scan(verbose=False)
        return jsonify({"ok": True, "signals": rows, "count": len(rows)})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/forward-test/settle", methods=["POST"])
def forward_test_settle():
    try:
        from OPTIONS_MODEL.forward_test import settle
        n = settle(verbose=False)
        return jsonify({"ok": True, "settled": n})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/forward-test/stats")
def forward_test_stats():
    try:
        from OPTIONS_MODEL.forward_test import stats, _read_log
        s = stats(verbose=False)
        log = _read_log()
        recent = log.sort_values("date").tail(50).to_dict(orient="records")
        return jsonify({"ok": True, "stats": s, "recent": recent})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/forward-test/log")
def forward_test_log():
    try:
        from OPTIONS_MODEL.forward_test import _read_log
        log = _read_log()
        return jsonify({"ok": True, "rows": log.to_dict(orient="records"), "count": len(log)})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/intraday-scan/<ticker>")
def intraday_scan(ticker):
    """Generate 1-day 5m chart with pattern detection. Returns chart filename + patterns."""
    try:
        from OPTIONS_MODEL.chart import generate_intraday_chart
        filepath, patterns = generate_intraday_chart(ticker.upper())
        return jsonify({
            "ok": True,
            "chart_file": os.path.basename(filepath),
            "patterns": patterns,
        })
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/intraday-zoom/<ticker>/<int:pattern_index>")
def intraday_zoom(ticker, pattern_index):
    """Generate zoomed intraday chart around a specific bar index."""
    try:
        from OPTIONS_MODEL.chart import generate_intraday_zoom
        filepath = generate_intraday_zoom(ticker.upper(), pattern_index)
        return jsonify({"ok": True, "chart_file": os.path.basename(filepath)})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/options-highlight/<ticker>/<pattern_name>")
def options_highlight(ticker, pattern_name):
    """Regenerate chart with a specific pattern circled. Returns filename."""
    try:
        from OPTIONS_MODEL.scoring import run_full_analysis
        from OPTIONS_MODEL.chart import generate_chart
        result = run_full_analysis(ticker.upper())
        chart_path = generate_chart(result, highlight_pattern=pattern_name)
        return jsonify({"ok": True, "chart_file": os.path.basename(chart_path)})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/options-zoom/<ticker>/<pattern_name>")
def options_zoom(ticker, pattern_name):
    """Generate a 40-candle zoom chart centered on a pattern candle."""
    try:
        from OPTIONS_MODEL.scoring import run_full_analysis
        from OPTIONS_MODEL.chart import generate_zoom_chart
        result = run_full_analysis(ticker.upper())
        chart_path = generate_zoom_chart(result, pattern_name)
        return jsonify({"ok": True, "chart_file": os.path.basename(chart_path)})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/options-lean")
def options_lean():
    """
    Lightweight call/put lean for each portfolio ticker.
    Runs daily signals only (no options chain fetch) — fast enough for dashboard overlay.
    Returns: {ticker: {swing_score, put_score, lean: 'calls'|'puts'|'neutral'}}
    """
    try:
        import yfinance as yf
        import pandas as pd
        from OPTIONS_MODEL.signals.classical import (
            analyze_rsi, analyze_moving_averages, analyze_momentum,
            analyze_range_contraction, analyze_volume_exhaustion, analyze_macd,
        )
        from OPTIONS_MODEL.signals.smc import (
            detect_amd_phase, detect_liquidity_sweeps, detect_fvg,
            detect_bos, detect_equal_lows,
        )
        from OPTIONS_MODEL.signals.candles import detect_patterns
        from OPTIONS_MODEL.signals.bearish import run_bearish_signals
        from OPTIONS_MODEL.scoring import (
            SWING_WEIGHTS, PUT_SWING_WEIGHTS, _weighted, score_volume,
        )
        from concurrent.futures import ThreadPoolExecutor, as_completed

        config  = load_config()
        tickers = config.get("active_tickers", [])

        def _score_ticker(ticker):
            try:
                t  = yf.Ticker(ticker)
                df = t.history(period="2y", interval="1d", auto_adjust=True)
                if df.empty or len(df) < 60:
                    return ticker, {"lean": "neutral", "swing_score": 0, "put_score": 0}
                if df.index.tz is not None:
                    df.index = df.index.tz_localize(None)
                df.index = pd.to_datetime(df.index).normalize()

                raw = {
                    "rsi":               analyze_rsi(df)["score"],
                    "macd":              analyze_macd(df)["score"],
                    "ma":                analyze_moving_averages(df)["score"],
                    "momentum":          analyze_momentum(df)["score"],
                    "amd":               detect_amd_phase(df)["score"],
                    "sweep":             detect_liquidity_sweeps(df)["score"],
                    "fvg":               detect_fvg(df)["score"],
                    "bos":               detect_bos(df)["score"],
                    "candles":           detect_patterns(df)["score"],
                    "iv":                0, "earnings": 0,
                    "volume":            score_volume(df)["score"],
                    "range_contraction": analyze_range_contraction(df)["score"],
                    "volume_dryup":      analyze_volume_exhaustion(df)["score"],
                }
                swing_score = _weighted(raw, SWING_WEIGHTS)

                bear = run_bearish_signals(df, {})
                bear_raw = {**bear["raw"], "iv": 0, "earnings": 0,
                            "range_contraction": raw["range_contraction"]}
                put_score = max(0, _weighted(bear_raw, PUT_SWING_WEIGHTS))

                gap  = swing_score - put_score
                lean = "calls" if gap > 4 else ("puts" if gap < -4 else "neutral")
                return ticker, {
                    "swing_score": round(swing_score, 1),
                    "put_score":   round(put_score,   1),
                    "lean":        lean,
                }
            except Exception:
                return ticker, {"lean": "neutral", "swing_score": 0, "put_score": 0}

        result = {}
        with ThreadPoolExecutor(max_workers=6) as pool:
            futures = {pool.submit(_score_ticker, t): t for t in tickers}
            for fut in as_completed(futures):
                ticker, data = fut.result()
                result[ticker] = data

        return jsonify({"ok": True, "data": result})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/data")
def api_data():
    config = load_config()
    tickers = config.get("active_tickers", [])
    stocks_cfg = config.get("stocks", {})

    result = {}
    for ticker in tickers:
        price_data = get_price_data(ticker)
        cfg = stocks_cfg.get(ticker, {})
        price = price_data.get("price", 0)
        zones = cfg.get("zones", {})

        upcoming = cfg.get("upcoming_events", [])
        if not upcoming:
            nc = cfg.get("next_catalyst", {})
            if nc and nc.get("event"):
                upcoming = [nc]

        result[ticker] = {
            **price_data,
            "name":            cfg.get("name", ticker),
            "rating":          get_rating(price, zones),
            "zones":           zones,
            "thesis":          cfg.get("thesis", []),
            "next_catalyst":   cfg.get("next_catalyst", {}),
            "upcoming_events": upcoming,
            "key_supports":    cfg.get("key_supports", []),
            "key_resistances": cfg.get("key_resistances", []),
            "boundaries":      get_boundaries(price, zones),
        }

    return jsonify({"stocks": result, "tickers": tickers})


@app.route("/api/market-intel")
def market_intel():
    """
    Market Intelligence — COT, Dealer Gamma, Short Interest.
    Returns macro gamma regime + per-portfolio-ticker gamma/SI snapshot.
    """
    try:
        import sys as _sys
        _FINANCE = str(Path(__file__).parent.parent)
        if _FINANCE not in _sys.path:
            _sys.path.insert(0, _FINANCE)

        from MARKET_INTEL.gamma import compute_market_gamma, compute_gex
        from MARKET_INTEL.cot import fetch_cot
        from MARKET_INTEL.short_interest import fetch_short_interest

        config  = load_config()
        tickers = [t for t in config.get("active_tickers", []) if t not in config.get("ignore", [])]

        # Macro gamma (SPY / QQQ / IWM)
        macro_gamma = compute_market_gamma()

        # COT positioning
        try:
            cot = fetch_cot()
        except Exception as ce:
            cot = {"error": str(ce)}

        # Per-ticker GEX + short interest
        ticker_intel = {}
        for t in tickers:
            try:
                gex = compute_gex(t)
                si  = fetch_short_interest(t)
                ticker_intel[t] = {
                    "ticker":          t,
                    "price":           gex.get("price", 0),
                    "gex_total":       gex.get("gex_total", 0),
                    "gamma_wall":      gex.get("gamma_wall"),
                    "gamma_wall_dist": gex.get("gamma_wall_dist"),
                    "put_wall":        gex.get("put_wall"),
                    "put_wall_dist":   gex.get("put_wall_dist"),
                    "flip_level":      gex.get("flip_level"),
                    "regime":          gex.get("regime", "neutral"),
                    "gex_score":       gex.get("score", 0),
                    "gex_note":        gex.get("note", ""),
                    "gex_by_strike":   gex.get("gex_by_strike", []),
                    "short_pct":       si.get("short_pct", 0),
                    "days_to_cover":   si.get("days_to_cover", 0),
                    "si_note":         si.get("note", ""),
                    "squeeze_label":   si.get("squeeze_label", ""),
                }
            except Exception as te:
                ticker_intel[t] = {"ticker": t, "error": str(te)}

        return jsonify({
            "ok":           True,
            "macro_gamma":  macro_gamma,
            "cot":          cot,
            "tickers":      ticker_intel,
            "computed_at":  str(Path(__file__).parent),  # placeholder
        })
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


def _get_econ_calendar(today_str):
    """Return macro economic events for today and next 4 calendar days."""
    from datetime import date, timedelta
    today = date.fromisoformat(today_str)
    end   = today + timedelta(days=4)

    EVENTS = [
        # FOMC
        {"date":"2026-06-17","event":"FOMC Meeting Day 1","impact":"High","time":"All Day"},
        {"date":"2026-06-18","event":"FOMC Rate Decision","impact":"Very High","time":"2:00 PM ET"},
        {"date":"2026-07-29","event":"FOMC Meeting Day 1","impact":"High","time":"All Day"},
        {"date":"2026-07-30","event":"FOMC Rate Decision","impact":"Very High","time":"2:00 PM ET"},
        {"date":"2026-09-16","event":"FOMC Meeting Day 1","impact":"High","time":"All Day"},
        {"date":"2026-09-17","event":"FOMC Rate Decision","impact":"Very High","time":"2:00 PM ET"},
        {"date":"2026-10-28","event":"FOMC Meeting Day 1","impact":"High","time":"All Day"},
        {"date":"2026-10-29","event":"FOMC Rate Decision","impact":"Very High","time":"2:00 PM ET"},
        {"date":"2026-12-09","event":"FOMC Meeting Day 1","impact":"High","time":"All Day"},
        {"date":"2026-12-10","event":"FOMC Rate Decision","impact":"Very High","time":"2:00 PM ET"},
        # CPI
        {"date":"2026-06-11","event":"CPI — May 2026","impact":"Very High","time":"8:30 AM ET"},
        {"date":"2026-07-14","event":"CPI — Jun 2026","impact":"Very High","time":"8:30 AM ET"},
        {"date":"2026-08-13","event":"CPI — Jul 2026","impact":"Very High","time":"8:30 AM ET"},
        {"date":"2026-09-10","event":"CPI — Aug 2026","impact":"Very High","time":"8:30 AM ET"},
        {"date":"2026-10-14","event":"CPI — Sep 2026","impact":"Very High","time":"8:30 AM ET"},
        {"date":"2026-11-12","event":"CPI — Oct 2026","impact":"Very High","time":"8:30 AM ET"},
        {"date":"2026-12-10","event":"CPI — Nov 2026","impact":"Very High","time":"8:30 AM ET"},
        # NFP
        {"date":"2026-06-05","event":"Non-Farm Payrolls — May 2026","impact":"Very High","time":"8:30 AM ET"},
        {"date":"2026-07-10","event":"Non-Farm Payrolls — Jun 2026","impact":"Very High","time":"8:30 AM ET"},
        {"date":"2026-08-07","event":"Non-Farm Payrolls — Jul 2026","impact":"Very High","time":"8:30 AM ET"},
        {"date":"2026-09-04","event":"Non-Farm Payrolls — Aug 2026","impact":"Very High","time":"8:30 AM ET"},
        {"date":"2026-10-02","event":"Non-Farm Payrolls — Sep 2026","impact":"Very High","time":"8:30 AM ET"},
        {"date":"2026-11-06","event":"Non-Farm Payrolls — Oct 2026","impact":"Very High","time":"8:30 AM ET"},
        {"date":"2026-12-04","event":"Non-Farm Payrolls — Nov 2026","impact":"Very High","time":"8:30 AM ET"},
        # PCE
        {"date":"2026-06-26","event":"PCE Price Index — May 2026","impact":"High","time":"8:30 AM ET"},
        {"date":"2026-07-31","event":"PCE Price Index — Jun 2026","impact":"High","time":"8:30 AM ET"},
        {"date":"2026-08-28","event":"PCE Price Index — Jul 2026","impact":"High","time":"8:30 AM ET"},
        {"date":"2026-09-25","event":"PCE Price Index — Aug 2026","impact":"High","time":"8:30 AM ET"},
        {"date":"2026-10-30","event":"PCE Price Index — Sep 2026","impact":"High","time":"8:30 AM ET"},
        {"date":"2026-11-25","event":"PCE Price Index — Oct 2026","impact":"High","time":"8:30 AM ET"},
        # GDP
        {"date":"2026-06-25","event":"GDP Q1 2026 — Final","impact":"High","time":"8:30 AM ET"},
        {"date":"2026-09-30","event":"GDP Q2 2026 — Advance","impact":"High","time":"8:30 AM ET"},
    ]

    result = []
    for ev in EVENTS:
        ev_date = date.fromisoformat(ev["date"])
        if today <= ev_date <= end:
            result.append({**ev, "is_today": ev_date == today, "days_away": (ev_date - today).days})
    return sorted(result, key=lambda x: x["date"])


def _fetch_premarket_ticker(ticker):
    """Pre-market price, gap, volume, ORB levels for a single ticker."""
    import pandas as pd
    try:
        t     = yf.Ticker(ticker)
        intra = t.history(period="2d", prepost=True, interval="1m", auto_adjust=True)
        daily = t.history(period="32d", interval="1d", auto_adjust=True)

        if daily.empty or len(daily) < 2:
            return {"error": "insufficient data"}

        if not intra.empty:
            if intra.index.tz is None:
                intra.index = intra.index.tz_localize("America/New_York")
            else:
                intra.index = intra.index.tz_convert("America/New_York")

        now_et      = pd.Timestamp.now(tz="America/New_York")
        today_et    = now_et.normalize()
        market_open = today_et + pd.Timedelta(hours=9, minutes=30)

        prev_close = round(float(daily["Close"].iloc[-1]), 2)
        cur_price  = round(float(intra["Close"].iloc[-1]), 2) if not intra.empty else prev_close
        gap_pct    = round((cur_price - prev_close) / prev_close * 100, 2)

        today_bars = intra[intra.index >= today_et] if not intra.empty else pd.DataFrame()
        pm_bars    = today_bars[today_bars.index < market_open] if not today_bars.empty else pd.DataFrame()
        pm_vol     = int(pm_bars["Volume"].sum()) if not pm_bars.empty else 0

        avg_vol    = float(daily["Volume"].iloc[-30:].mean())
        pm_vol_pct = round(pm_vol / avg_vol * 100, 1) if avg_vol > 0 else 0

        prior_high = round(float(daily["High"].iloc[-1]), 2)
        prior_low  = round(float(daily["Low"].iloc[-1]),  2)
        pm_high    = round(float(pm_bars["High"].max()),  2) if not pm_bars.empty else None
        pm_low     = round(float(pm_bars["Low"].min()),   2) if not pm_bars.empty else None

        return {
            "price":       cur_price,
            "prev_close":  prev_close,
            "gap_pct":     gap_pct,
            "pm_vol":      pm_vol,
            "avg_vol_30d": round(avg_vol),
            "pm_vol_pct":  pm_vol_pct,
            "prior_high":  prior_high,
            "prior_low":   prior_low,
            "pm_high":     pm_high,
            "pm_low":      pm_low,
        }
    except Exception as e:
        return {"error": str(e)}


def _check_level_flag(price, zones):
    if not zones or not price:
        return []
    names = {"trim": "TRIM", "hold": "HOLD", "good_entry": "GOOD ENTRY",
             "elite_buy": "ELITE BUY", "generational": "GENERATIONAL"}
    flags = []
    for key, label in names.items():
        level = zones.get(key)
        if level and abs(price - level) / level < 0.02:
            flags.append(f"Near {label}")
    return flags


def _get_earnings_soon(tickers_list, today_str, days=7):
    """Return tickers with earnings within `days` days."""
    from datetime import date, timedelta
    today = date.fromisoformat(today_str)
    end   = today + timedelta(days=days)
    hits  = []
    for ticker in tickers_list:
        try:
            cal = yf.Ticker(ticker).calendar
            if cal is None or (hasattr(cal, 'empty') and cal.empty):
                continue
            for col in (cal.columns if hasattr(cal, 'columns') else []):
                if "earnings" in col.lower() and "date" in col.lower():
                    raw = cal[col].iloc[0]
                    import pandas as pd
                    dt = pd.Timestamp(raw).date()
                    if today <= dt <= end:
                        hits.append({
                            "ticker": ticker,
                            "date": str(dt),
                            "days_away": (dt - today).days,
                            "is_today": dt == today,
                        })
                    break
        except Exception:
            pass
    return sorted(hits, key=lambda x: x["date"])


@app.route("/api/premarket")
def premarket_route():
    """
    Morning Prep: pre-market gaps, vol, ORB levels, econ calendar, earnings soon.
    """
    try:
        import pandas as pd
        from concurrent.futures import ThreadPoolExecutor, as_completed

        config      = load_config()
        tickers     = config.get("active_tickers", [])
        stocks_cfg  = config.get("stocks", {})
        today_str   = pd.Timestamp.now(tz="America/New_York").date().isoformat()

        # SPY for relative strength baseline
        spy_raw = _fetch_premarket_ticker("SPY")
        spy_gap = spy_raw.get("gap_pct", 0) if "error" not in spy_raw else 0

        results = {}
        with ThreadPoolExecutor(max_workers=6) as pool:
            futures = {pool.submit(_fetch_premarket_ticker, t): t for t in tickers}
            for fut in as_completed(futures):
                ticker = futures[fut]
                data   = fut.result()
                if "error" not in data:
                    zones             = stocks_cfg.get(ticker, {}).get("zones", {})
                    data["zone"]      = get_rating(data["price"], zones)
                    data["rel_str"]   = round(data["gap_pct"] - spy_gap, 2)
                    data["flags"]     = _check_level_flag(data["price"], zones)
                    data["name"]      = stocks_cfg.get(ticker, {}).get("name", ticker)
                results[ticker] = data

        econ_events     = _get_econ_calendar(today_str)
        earnings_soon   = _get_earnings_soon(tickers, today_str, days=7)

        return jsonify({
            "ok":            True,
            "tickers":       results,
            "tickers_order": tickers,
            "spy_gap":       spy_gap,
            "econ_events":   econ_events,
            "earnings_soon": earnings_soon,
            "as_of":         pd.Timestamp.now(tz="America/New_York").strftime("%-I:%M %p ET"),
            "date":          today_str,
        })
    except Exception as e:
        import traceback
        return jsonify({"ok": False, "error": str(e), "trace": traceback.format_exc()}), 500


if __name__ == "__main__":
    print("Dashboard running at http://localhost:5050")
    app.run(debug=False, port=5050, host="0.0.0.0")
