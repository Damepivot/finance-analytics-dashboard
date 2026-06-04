"""
Walk-forward backtest for the options signal model.

Primary metric: option premium gain touch rate within 30 calendar days (daily close basis).
At each signal date we:
  1. Compute entry BS call premium (ATM strike, 30-day expiry, realized-vol as IV proxy)
  2. Walk each subsequent close for 30 calendar days, repricing the option as T decays
  3. Record whether the option CLOSED at ≥+10% / +25% / +50% / +100% at any point
  4. That touch = a win for that threshold

"Don't count partial windows" — if a signal date is too recent to have 30 full calendar
days of forward data available, it is marked ineligible and excluded from win-rate stats.
Stock price returns (30/60/90d) are kept as a secondary reference column only.

Run:
    cd /path/to/finance-analytics-dashboard
    python3 -m OPTIONS_MODEL.backtest                    # 3-year history (default)
    python3 -m OPTIONS_MODEL.backtest --recent           # extend through ~2 weeks ago
    python3 -m OPTIONS_MODEL.backtest --months 36        # explicit 3-year window
    python3 -m OPTIONS_MODEL.backtest --compare          # 4-config weight comparison
    python3 -m OPTIONS_MODEL.backtest --tickers NVDA NFLX AMZN
"""

import argparse
import numpy as np
import pandas as pd
import yfinance as yf
from datetime import datetime, timedelta
from pathlib import Path
from scipy.stats import norm

from .signals.classical import (analyze_rsi, analyze_macd, analyze_moving_averages,
                                analyze_momentum, analyze_range_contraction,
                                analyze_volume_exhaustion)
from .signals.smc import (detect_amd_phase, detect_liquidity_sweeps, detect_fvg,
                           detect_bos, detect_equal_lows)
from .signals.candles import detect_patterns
from .scoring import (
    LEAP_WEIGHTS, SWING_WEIGHTS, LEAP_MAX, SWING_MAX, _RAW_MAXES,
    PUT_SWING_WEIGHTS, PUT_SWING_MAX,
    _weighted, score_volume,
)

# Verdict buckets (backtest grouping; live model uses PRIME/BUILDING/EXTENDED)
LEAP_STRONG_THR  = 22
LEAP_MOD_THR     = 17
SWING_STRONG_THR = 22
SWING_MOD_THR    = 16

REPORTS_DIR = Path(__file__).parent / "reports"
REPORTS_DIR.mkdir(exist_ok=True)

DEFAULT_TICKERS = ["NVDA", "NFLX", "AMZN", "LITE", "NOW", "META", "GOOGL",
                   "HOOD", "SMH", "GDX", "DRAM", "SPY", "QQQ"]
DEFAULT_FORWARD_DAYS = [30, 60, 90]
OPT_WINDOW_DAYS      = 30          # calendar days for option touch window
OPT_TOUCH_THRESHOLDS = [10, 25, 50, 100]   # option % gain levels to test
WIN_THRESHOLD        = 5.0         # stock % gain threshold (secondary reference)
RISK_FREE_RATE       = 0.053
MULTI_WINDOWS        = [1, 7, 30, 90, 180, 365]  # multi-horizon window sizes (calendar days)


# ── Black-Scholes helpers ─────────────────────────────────────────────────────

def _realized_vol(close: pd.Series, window: int = 20) -> float:
    """Annualized realized vol from daily log returns (IV proxy for backtest)."""
    lr = np.log(close / close.shift(1)).dropna()
    if len(lr) < 5:
        return 0.30
    return max(0.10, float(lr.iloc[-window:].std() * np.sqrt(252)))


def _bs_call(S: float, K: float, T_cal_days: int,
             sigma: float, r: float = RISK_FREE_RATE) -> float:
    """Black-Scholes ATM call price. T_cal_days = calendar days remaining to expiry."""
    T = T_cal_days / 365.0
    if T <= 0:
        return max(0.0, S - K)
    if sigma <= 0 or S <= 0 or K <= 0:
        return max(0.0, S - K)
    d1 = (np.log(S / K) + (r + 0.5 * sigma ** 2) * T) / (sigma * np.sqrt(T))
    d2 = d1 - sigma * np.sqrt(T)
    return float(S * norm.cdf(d1) - K * np.exp(-r * T) * norm.cdf(d2))


def _atm_strike(price: float) -> float:
    """Round to nearest $5 increment — realistic ATM strike for most chains."""
    return round(price / 5) * 5


def _bs_put(S: float, K: float, T_cal_days: int,
            sigma: float, r: float = RISK_FREE_RATE) -> float:
    """Black-Scholes ATM put price."""
    T = T_cal_days / 365.0
    if T <= 0:
        return max(0.0, K - S)
    if sigma <= 0 or S <= 0 or K <= 0:
        return max(0.0, K - S)
    d1 = (np.log(S / K) + (r + 0.5 * sigma ** 2) * T) / (sigma * np.sqrt(T))
    d2 = d1 - sigma * np.sqrt(T)
    return float(K * np.exp(-r * T) * norm.cdf(-d2) - S * norm.cdf(-d1))


def _option_path_multi(full: pd.DataFrame, entry_pos: int,
                       K: float, sigma: float,
                       windows: list = MULTI_WINDOWS) -> dict:
    """
    Single forward walk testing +50% touch for multiple holding windows simultaneously.
    Returns dict keyed by window size (int days) → {P0, peak_pct, touch_50, eligible}.
    """
    entry_date = full.index[entry_pos]
    S0         = float(full["Close"].iloc[entry_pos])
    max_w      = max(windows)
    max_end    = entry_date + timedelta(days=max_w + 10)
    forward    = full[(full.index > entry_date) & (full.index <= max_end)]

    results = {}
    for w in windows:
        end_w    = entry_date + timedelta(days=max(w, 2))
        eligible = end_w <= full.index[-1]
        P0       = _bs_call(S0, K, max(1, w), sigma)
        results[w] = {"P0": round(P0, 2), "peak_pct": 0.0,
                      "touch_50": False, "eligible": eligible}

    for dt, row in forward.iterrows():
        cal_elapsed = (dt - entry_date).days
        Si = float(row["Close"])
        for w in windows:
            if cal_elapsed > w or results[w]["P0"] < 0.01:
                continue
            T_rem = max(1, w - cal_elapsed)
            Pi    = _bs_call(Si, K, T_rem, sigma)
            pct   = (Pi - results[w]["P0"]) / results[w]["P0"] * 100
            if pct > results[w]["peak_pct"]:
                results[w]["peak_pct"] = pct
            if pct >= 50:
                results[w]["touch_50"] = True

    for w in windows:
        results[w]["peak_pct"] = round(results[w]["peak_pct"], 1)
    return results


def _option_path(full: pd.DataFrame, entry_pos: int,
                 K: float, sigma: float,
                 window_cal: int = OPT_WINDOW_DAYS) -> dict:
    """
    Walk daily closes for `window_cal` calendar days after entry_pos.
    Uses constant entry-date realized vol as IV proxy (no historical IV available).
    Returns peak gain % and touch flags for each threshold.
    'eligible' = False when the full window hasn't completed yet — these rows are
    excluded from win-rate calculations (no partial-window bias).
    """
    null = {
        "P0": 0.0, "peak_pct": 0.0, "eligible": False,
        "touch_10": False, "touch_25": False,
        "touch_50": False, "touch_100": False,
        "touch_day_10": None,
    }

    entry_date = full.index[entry_pos]
    S0 = float(full["Close"].iloc[entry_pos])
    P0 = _bs_call(S0, K, window_cal, sigma)
    if P0 < 0.02:
        return null

    end_date   = entry_date + timedelta(days=window_cal)
    eligible   = end_date <= full.index[-1]
    forward    = full[(full.index > entry_date) & (full.index <= end_date)]

    if forward.empty:
        return {**null, "P0": round(P0, 2), "eligible": eligible}

    peak_pct     = 0.0
    touch_10     = touch_25 = touch_50 = touch_100 = False
    touch_day_10 = None

    for dt, row in forward.iterrows():
        cal_elapsed = (dt - entry_date).days
        T_rem = max(1, window_cal - cal_elapsed)
        Pi    = _bs_call(float(row["Close"]), K, T_rem, sigma)
        pct   = (Pi - P0) / P0 * 100.0

        if pct > peak_pct:
            peak_pct = pct
        if pct >= 10 and not touch_10:
            touch_10     = True
            touch_day_10 = cal_elapsed
        if pct >= 25:
            touch_25 = True
        if pct >= 50:
            touch_50 = True
        if pct >= 100:
            touch_100 = True

    return {
        "P0": round(P0, 2), "peak_pct": round(peak_pct, 1), "eligible": eligible,
        "touch_10": touch_10, "touch_25": touch_25,
        "touch_50": touch_50, "touch_100": touch_100,
        "touch_day_10": touch_day_10,
    }


# ── Put option path walkers ───────────────────────────────────────────────────

def _put_option_path(full: pd.DataFrame, entry_pos: int,
                     K: float, sigma: float,
                     window_cal: int = OPT_WINDOW_DAYS) -> dict:
    """Walk forward pricing an ATM put. Stock going DOWN = put gains value."""
    null = {
        "P0": 0.0, "peak_pct": 0.0, "eligible": False,
        "touch_10": False, "touch_25": False,
        "touch_50": False, "touch_100": False,
        "touch_day_10": None,
    }
    entry_date = full.index[entry_pos]
    S0 = float(full["Close"].iloc[entry_pos])
    P0 = _bs_put(S0, K, window_cal, sigma)
    if P0 < 0.02:
        return null

    end_date = entry_date + timedelta(days=window_cal)
    eligible = end_date <= full.index[-1]
    forward  = full[(full.index > entry_date) & (full.index <= end_date)]

    if forward.empty:
        return {**null, "P0": round(P0, 2), "eligible": eligible}

    peak_pct = 0.0
    touch_10 = touch_25 = touch_50 = touch_100 = False
    touch_day_10 = None

    for dt, row in forward.iterrows():
        cal_elapsed = (dt - entry_date).days
        T_rem = max(1, window_cal - cal_elapsed)
        Pi    = _bs_put(float(row["Close"]), K, T_rem, sigma)
        pct   = (Pi - P0) / P0 * 100.0

        if pct > peak_pct:
            peak_pct = pct
        if pct >= 10 and not touch_10:
            touch_10     = True
            touch_day_10 = cal_elapsed
        if pct >= 25:
            touch_25 = True
        if pct >= 50:
            touch_50 = True
        if pct >= 100:
            touch_100 = True

    return {
        "P0": round(P0, 2), "peak_pct": round(peak_pct, 1), "eligible": eligible,
        "touch_10": touch_10, "touch_25": touch_25,
        "touch_50": touch_50, "touch_100": touch_100,
        "touch_day_10": touch_day_10,
    }


def _put_option_path_multi(full: pd.DataFrame, entry_pos: int,
                           K: float, sigma: float,
                           windows: list = MULTI_WINDOWS) -> dict:
    """Multi-window put path. Returns {window_days: {P0, peak_pct, touch_50, eligible}}."""
    entry_date = full.index[entry_pos]
    S0         = float(full["Close"].iloc[entry_pos])
    max_w      = max(windows)
    max_end    = entry_date + timedelta(days=max_w + 10)
    forward    = full[(full.index > entry_date) & (full.index <= max_end)]

    results = {}
    for w in windows:
        end_w    = entry_date + timedelta(days=max(w, 2))
        eligible = end_w <= full.index[-1]
        P0       = _bs_put(S0, K, max(1, w), sigma)
        results[w] = {"P0": round(P0, 2), "peak_pct": 0.0,
                      "touch_50": False, "eligible": eligible}

    for dt, row in forward.iterrows():
        cal_elapsed = (dt - entry_date).days
        Si = float(row["Close"])
        for w in windows:
            if cal_elapsed > w or results[w]["P0"] < 0.01:
                continue
            T_rem = max(1, w - cal_elapsed)
            Pi    = _bs_put(Si, K, T_rem, sigma)
            pct   = (Pi - results[w]["P0"]) / results[w]["P0"] * 100
            if pct > results[w]["peak_pct"]:
                results[w]["peak_pct"] = pct
            if pct >= 50:
                results[w]["touch_50"] = True

    for w in windows:
        results[w]["peak_pct"] = round(results[w]["peak_pct"], 1)
    return results


# ── Bear signal runner (backtest, no IV/earnings) ─────────────────────────────

def _bear_signals(df: pd.DataFrame, reg: dict) -> dict | None:
    """Compute bearish signals and put swing score. IV/earnings excluded (unavailable historically)."""
    if len(df) < 60:
        return None
    try:
        from .signals.bearish import (
            analyze_rsi_bearish, analyze_macd_bearish, analyze_ma_bearish,
            detect_bsl_sweep, detect_bearish_fvg, detect_bearish_bos,
            analyze_bearish_candles, analyze_bearish_momentum, analyze_volume_bearish,
        )
        from .signals.classical import analyze_range_contraction
        rsi  = analyze_rsi_bearish(df)
        macd = analyze_macd_bearish(df)
        ma   = analyze_ma_bearish(df)
        mom  = analyze_bearish_momentum(df)
        bsl  = detect_bsl_sweep(df)
        fvg  = detect_bearish_fvg(df)
        bos  = detect_bearish_bos(df)
        cnd  = analyze_bearish_candles(df)
        vol  = analyze_volume_bearish(df)
        rc   = analyze_range_contraction(df)
    except Exception:
        return None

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
        "range_contraction": rc["score"],
        "iv":      0,
        "earnings": 0,
    }

    # Regime: bullish tailwind penalises puts slightly
    regime_pen = reg.get("swing_adj", 0) * -0.5
    score = max(0, _weighted(raw, PUT_SWING_WEIGHTS) + regime_pen)

    has_trigger = raw["bearish_bos"] >= 4 or raw["bsl_sweep"] >= 2

    PUT_STRONG_THR  = PUT_SWING_MAX * 0.27
    PUT_MOD_THR     = PUT_SWING_MAX * 0.19

    if   score >= PUT_STRONG_THR and has_trigger: verdict = "PRIME PUT"
    elif score >= PUT_STRONG_THR:                 verdict = "PUT SETUP"
    elif score >= PUT_MOD_THR:                    verdict = "PUT BUILDING"
    else:                                         verdict = "NO PUT"

    return {
        "raw": raw, "put_score": round(score, 1), "put_verdict": verdict,
        "bear_s": round(raw["bearish_bos"] + raw["bsl_sweep"] + raw["bearish_fvg"], 1),
        "candle_s": raw["bear_candles"],
    }


# ── Per-ticker put backtest ───────────────────────────────────────────────────

def _backtest_put_ticker(ticker: str, full: pd.DataFrame,
                         spy: pd.DataFrame, qqq: pd.DataFrame,
                         test_dates: list, forward_days: list) -> list:
    rows = []
    for td in test_dates:
        sl = full[full.index <= td]
        if len(sl) < 80:
            continue
        actual = sl.index[-1]
        price  = float(sl["Close"].iloc[-1])

        try:
            entry_pos = full.index.get_loc(actual)
        except KeyError:
            entry_pos = max(0, full.index.searchsorted(actual, side="right") - 1)

        reg = _regime(spy[spy.index <= td] if spy is not None else None,
                      qqq[qqq.index <= td] if qqq is not None else None)
        bear = _bear_signals(sl, reg)
        if bear is None:
            continue

        # Forward stock returns (bearish reference: negative = win)
        fwd = {}
        for d in forward_days:
            target = td + timedelta(days=d)
            future = full[full.index >= target]
            fwd[f"ret_{d}d"] = (round((float(future["Close"].iloc[0]) - price) / price * 100, 2)
                                if not future.empty else None)

        sigma = _realized_vol(sl["Close"])
        K     = _atm_strike(price)
        opt   = _put_option_path(full, entry_pos, K, sigma)
        opt_multi = _put_option_path_multi(full, entry_pos, K, sigma)

        multi_cols = {}
        for w in MULTI_WINDOWS:
            r = opt_multi.get(w, {})
            multi_cols[f"mw_touch50_{w}d"] = r.get("touch_50",  False)
            multi_cols[f"mw_elig_{w}d"]    = r.get("eligible",  False)
            multi_cols[f"mw_peak_{w}d"]    = r.get("peak_pct",  0.0)
            multi_cols[f"mw_P0_{w}d"]      = r.get("P0",        0.0)

        rows.append({
            "ticker": ticker, "date": str(actual)[:10],
            "price": round(price, 2),
            "put_score":   bear["put_score"],
            "put_verdict": bear["put_verdict"],
            "regime":      reg["label"],
            "sigma_pct":   round(sigma * 100, 1),
            "strike": K,
            "rsi_bear":   bear["raw"]["rsi_bear"],
            "ma_bear":    bear["raw"]["ma_bear"],
            "bos_bear":   bear["raw"]["bearish_bos"],
            "bsl_bear":   bear["raw"]["bsl_sweep"],
            "candle_bear":bear["raw"]["bear_candles"],
            "opt_P0":          opt["P0"],
            "opt_peak_pct":    opt["peak_pct"],
            "opt_eligible":    opt["eligible"],
            "opt_touch_10":    opt["touch_10"],
            "opt_touch_25":    opt["touch_25"],
            "opt_touch_50":    opt["touch_50"],
            "opt_touch_100":   opt["touch_100"],
            "opt_touch_day_10":opt["touch_day_10"],
            **multi_cols,
            **fwd,
        })
    return rows


# ── Put backtest summary ──────────────────────────────────────────────────────

def _put_summary(df: pd.DataFrame, forward_days: list) -> pd.DataFrame:
    verdicts = ["PRIME PUT", "PUT SETUP", "PUT BUILDING", "NO PUT"]
    records  = []
    for v in verdicts:
        sub = df[df["put_verdict"] == v]
        if sub.empty:
            continue
        rec = {"verdict": v, "n": len(sub),
               "avg_score": round(sub["put_score"].mean(), 1),
               "min_score": round(sub["put_score"].min(),  1),
               "max_score": round(sub["put_score"].max(),  1)}
        for d in forward_days:
            rets = sub[f"ret_{d}d"].dropna()
            # for puts: win = stock went DOWN (negative return)
            rec[f"avg_ret_{d}d"]  = round(rets.mean(), 1) if len(rets) >= 3 else None
            rec[f"win_pct_{d}d"]  = round((rets <= -5.0).mean() * 100, 0) if len(rets) >= 3 else None
        elig = sub[sub["opt_eligible"] == True]
        rec["opt_n_elig"] = len(elig)
        if not elig.empty:
            rec["opt_peak_avg"] = round(elig["opt_peak_pct"].mean(), 1)
            for thr in OPT_TOUCH_THRESHOLDS:
                tcol = f"opt_touch_{thr}"
                rec[f"opt_win_{thr}"] = round(elig[tcol].mean() * 100, 0) if tcol in elig.columns else None
            t10 = elig[elig["opt_touch_10"] == True]["opt_touch_day_10"].dropna()
            rec["opt_avg_touch_day"] = round(t10.mean(), 1) if not t10.empty else None
        else:
            rec["opt_peak_avg"] = rec["opt_avg_touch_day"] = None
            for thr in OPT_TOUCH_THRESHOLDS:
                rec[f"opt_win_{thr}"] = None
        records.append(rec)
    return pd.DataFrame(records)


# ── Put backtest main runner ──────────────────────────────────────────────────

def run_puts(tickers=None, months_back=36, step_days=10,
             forward_days=None, end_offset_days=None):
    """Walk-forward backtest for the bearish put scanner."""
    tickers      = tickers or DEFAULT_TICKERS
    forward_days = forward_days or DEFAULT_FORWARD_DAYS
    today        = pd.Timestamp.today().normalize()
    start_bt, end_bt, offset = _backtest_window(today, months_back, forward_days, end_offset_days)
    window_label = f"{str(start_bt)[:10]} → {str(end_bt)[:10]}"
    all_dates    = pd.date_range(start=start_bt, end=end_bt, freq=f"{step_days}B")
    date_str     = str(today)[:10]

    print(f"\nPUT BACKTEST")
    print(f"Window   : {window_label}")
    print(f"Tickers  : {', '.join(tickers)}")
    print(f"Signals  : {len(all_dates)} dates per ticker, step {step_days}B")
    print(f"\nDownloading data...")

    try:
        spy = _fetch("SPY"); qqq = _fetch("QQQ")
        print("  SPY/QQQ downloaded")
    except Exception as e:
        print(f"  SPY/QQQ error: {e}"); spy = qqq = None

    all_rows = []
    for i, ticker in enumerate(tickers):
        print(f"  [{i+1}/{len(tickers)}] {ticker}...", end=" ", flush=True)
        try:
            full = _fetch(ticker)
            rows = _backtest_put_ticker(ticker, full, spy, qqq, list(all_dates), forward_days)
            all_rows.extend(rows)
            print(f"{len(rows)} signals")
        except Exception as e:
            print(f"ERROR: {e}")

    if not all_rows:
        print("No results."); return

    df   = pd.DataFrame(all_rows).sort_values(["ticker", "date"]).reset_index(drop=True)
    summ = _put_summary(df, forward_days)

    csv_path = REPORTS_DIR / f"put_backtest_{date_str}.csv"
    df.to_csv(csv_path, index=False)

    print(f"\n  Total signals   : {len(df)}")
    n_elig = int(df["opt_eligible"].sum())
    print(f"  Eligible for opt: {n_elig}")

    verdict_order = ["PRIME PUT", "PUT SETUP", "PUT BUILDING", "NO PUT"]

    print(f"\n{'='*90}")
    print(f"  PUT OPTION TOUCH WIN RATES  |  ATM 30d put, realized vol as IV proxy")
    print(f"  Win = put premium gained ≥ threshold within 30 calendar days")
    print(f"{'='*90}")
    _print_opt_table(summ, verdict_order)

    print(f"\n  PUT SCORE SENSITIVITY  (+50% put premium touch within 30d)")
    print(f"  {'Score ≥':<10} {'N':>5}  {'Elig':>5}  {'+10%':>6}  {'+25%':>6}  {'+50%':>6}  {'PeakAvg':>8}  {'Regime'}")
    print(f"  {'-'*80}")
    for thr in range(8, 40, 3):
        sub  = df[df["put_score"] >= thr]
        elig = sub[sub["opt_eligible"] == True]
        if len(elig) < 3:
            break
        w10  = round(elig["opt_touch_10"].mean() * 100, 0)
        w25  = round(elig["opt_touch_25"].mean() * 100, 0)
        w50  = round(elig["opt_touch_50"].mean() * 100, 0)
        peak = round(elig["opt_peak_pct"].mean(), 1)
        # Regime breakdown
        reg_bull = sub[sub["regime"].str.contains("Bullish|Tailwind", na=False)]
        reg_bear = sub[sub["regime"].str.contains("Bearish|Headwind", na=False)]
        bull_n   = len(reg_bull); bear_n = len(reg_bear)
        print(f"  {thr:<10} {len(sub):>5}  {len(elig):>5}  "
              f"{w10:>5.0f}%  {w25:>5.0f}%  {w50:>5.0f}%  {peak:>+7.1f}%  "
              f"Bull:{bull_n} Bear:{bear_n}")

    print(f"\n  MULTI-HORIZON: +50% put premium touch by holding window")
    print(f"  {'Window':<12}  {'PRIME PUT':>12}  {'PUT SETUP':>12}  {'PUT BUILD':>12}  {'NO PUT':>10}")
    print(f"  {'-'*65}")
    w_labels = {1:"1 day",7:"1 week",30:"1 month",90:"3 months",180:"6 months",365:"1 year"}
    for w in MULTI_WINDOWS:
        ecol = f"mw_elig_{w}d"; tcol = f"mw_touch50_{w}d"
        if ecol not in df.columns:
            continue
        row = f"  {w_labels[w]:<12}"
        for v in ["PRIME PUT","PUT SETUP","PUT BUILDING","NO PUT"]:
            sub_e = df[(df["put_verdict"] == v) & (df[ecol] == True)]
            if sub_e.empty:
                row += f"  {'—':>12}"
            else:
                rate = round(sub_e[tcol].mean() * 100, 1)
                flag = "✅" if rate >= 70 else ("⚠️" if rate >= 55 else "  ")
                row += f"  {rate:>5.1f}% {flag:<6}"
        print(row)

    # Year-by-year
    df["year"] = pd.to_datetime(df["date"]).dt.year
    prime = df[df["put_verdict"] == "PRIME PUT"].copy()
    print(f"\n  YEAR-BY-YEAR — PRIME PUT — +50% touch at 30d")
    print(f"  {'Year':<6} {'WinRate':>8}  {'N':>5}")
    print(f"  {'-'*25}")
    for yr in sorted(df["year"].unique()):
        sub = prime[(prime["year"] == yr) & (prime["opt_eligible"] == True)]
        if len(sub) < 3:
            print(f"  {yr:<6} {'(n<3)':>8}  {len(sub):>5}")
            continue
        wr = round(sub["opt_touch_50"].mean() * 100, 1)
        print(f"  {yr:<6} {wr:>7.1f}%  {len(sub):>5}")

    # Candle gate analysis for puts
    print(f"\n  CANDLE GATE — does a bearish candle improve put win rate?")
    buy_zone = prime[prime["opt_eligible"] == True]
    with_c  = buy_zone[buy_zone["candle_bear"] > 0]
    no_c    = buy_zone[buy_zone["candle_bear"] == 0]
    if len(with_c) >= 3 and len(no_c) >= 3:
        print(f"  With bearish candle (n={len(with_c)}): {with_c['opt_touch_50'].mean()*100:.1f}% 30d win")
        print(f"  No candle           (n={len(no_c)}):  {no_c['opt_touch_50'].mean()*100:.1f}% 30d win")

    print(f"\nCSV : {csv_path}\n")


# ── Backtest plumbing ─────────────────────────────────────────────────────────

def _parse_forward_days(spec: str) -> list[int]:
    days = sorted({int(x.strip()) for x in spec.split(",") if x.strip()})
    if not days or any(d <= 0 for d in days):
        raise ValueError("forward days must be positive integers, e.g. 30,60,90")
    return days


def _default_end_offset(forward_days: list[int]) -> int:
    return max(forward_days) + 30


def _backtest_window(today, months_back, forward_days, end_offset_days=None):
    start_bt = today - timedelta(days=int(months_back * 30.4))
    offset   = end_offset_days if end_offset_days is not None else _default_end_offset(forward_days)
    end_bt   = today - timedelta(days=offset)
    return start_bt, end_bt, offset


def _fetch(ticker: str, period: str = "5y") -> pd.DataFrame:
    t  = yf.Ticker(ticker)
    df = t.history(period=period, interval="1d", auto_adjust=True)
    if df.empty:
        raise ValueError(f"No data returned for {ticker}")
    if df.index.tz is not None:
        df.index = df.index.tz_localize(None)
    df.index = pd.to_datetime(df.index).normalize()
    return df[["Open", "High", "Low", "Close", "Volume"]].dropna()


def _rsi_val(close: pd.Series, period: int = 14) -> float:
    delta = close.diff()
    ag = delta.clip(lower=0).ewm(com=period-1, min_periods=period, adjust=False).mean()
    al = (-delta).clip(lower=0).ewm(com=period-1, min_periods=period, adjust=False).mean()
    s  = 100 - 100 / (1 + ag / al.replace(0, np.nan))
    v  = s.iloc[-1]
    return float(v) if pd.notna(v) else 50.0


def _regime(spy: pd.DataFrame, qqq: pd.DataFrame) -> dict:
    """
    Regime adjustment — MUST match market_regime.py exactly so backtest scores
    are calibrated to the same scale as live model thresholds (PRIME/BUILDING/EXTENDED).

    live market_regime.py values:
      Both bullish  → swing_adj=4, leap_adj=2
      One bullish   → swing_adj=2, leap_adj=1
      Mixed/neutral → swing_adj=0, leap_adj=0
      One bearish   → swing_adj=-2, leap_adj=-1
      Both bearish  → swing_adj=-3, leap_adj=-2
    """
    if spy is None or len(spy) < 50:
        return {"score_adj": 0, "leap_adj": 0, "swing_adj": 0, "label": "Unknown"}

    def _bullish(df):
        """Returns True if this ETF is in a bullish regime (above 50 MA, above 200 MA, RSI > 45)."""
        c    = df["Close"]
        m50  = c.rolling(50).mean()
        m200 = c.rolling(200, min_periods=60).mean()
        above_50  = c.iloc[-1] > m50.iloc[-1]
        above_200 = pd.notna(m200.iloc[-1]) and c.iloc[-1] > m200.iloc[-1]
        rsi_ok    = _rsi_val(c) > 45
        return above_50 and above_200 and rsi_ok

    def _bearish(df):
        """Returns True if this ETF is clearly bearish (below 50 MA, below 200 MA, RSI < 45)."""
        c    = df["Close"]
        m50  = c.rolling(50).mean()
        m200 = c.rolling(200, min_periods=60).mean()
        below_50  = c.iloc[-1] < m50.iloc[-1]
        below_200 = pd.notna(m200.iloc[-1]) and c.iloc[-1] < m200.iloc[-1]
        rsi_weak  = _rsi_val(c) < 45
        return below_50 and below_200 and rsi_weak

    spy_bull = _bullish(spy)
    spy_bear = _bearish(spy)
    qqq_available = qqq is not None and len(qqq) >= 50
    qqq_bull = _bullish(qqq) if qqq_available else spy_bull
    qqq_bear = _bearish(qqq) if qqq_available else spy_bear

    bullish_count = int(spy_bull) + int(qqq_bull)
    bearish_count = int(spy_bear) + int(qqq_bear)

    if   bullish_count == 2:
        return {"score_adj": 6, "leap_adj": 2, "swing_adj": 4, "label": "Bullish Tailwind",
                "combined": "bullish"}
    elif bullish_count == 1 and bearish_count == 0:
        return {"score_adj": 3, "leap_adj": 1, "swing_adj": 2, "label": "Mild Tailwind",
                "combined": "mild_bullish"}
    elif bearish_count == 2:
        return {"score_adj": -5, "leap_adj": -2, "swing_adj": -3, "label": "Bearish Headwind",
                "combined": "bearish"}
    elif bearish_count == 1 and bullish_count == 0:
        return {"score_adj": -3, "leap_adj": -1, "swing_adj": -2, "label": "Weak Market",
                "combined": "mild_bearish"}
    else:
        return {"score_adj": 0, "leap_adj": 0, "swing_adj": 0, "label": "Neutral",
                "combined": "neutral"}


def _signals(df: pd.DataFrame, reg: dict) -> dict | None:
    if len(df) < 60:
        return None
    try:
        rsi  = analyze_rsi(df)
        macd = analyze_macd(df)
        ma   = analyze_moving_averages(df)
        mom  = analyze_momentum(df)
        rc   = analyze_range_contraction(df)
        vd   = analyze_volume_exhaustion(df)
        amd  = detect_amd_phase(df)
        swp  = detect_liquidity_sweeps(df)
        fvg  = detect_fvg(df)
        bos  = detect_bos(df)
        el   = detect_equal_lows(df)
        cdl  = detect_patterns(df)
        vol  = score_volume(df)
    except Exception:
        return None

    raw = {
        "rsi": rsi["score"], "macd": macd["score"], "ma": ma["score"],
        "momentum": mom["score"], "amd": amd["score"], "sweep": swp["score"],
        "fvg": fvg["score"], "bos": bos["score"], "candles": cdl["score"],
        "iv": 0, "earnings": 0,
        "volume": vol["score"],
        "range_contraction": rc["score"],
        "equal_lows":        el["score"],
        "volume_dryup":      vd["score"],
        "unusual_oi":        0,
    }

    leap_s  = _weighted(raw, LEAP_WEIGHTS)  + reg.get("leap_adj",  0)
    swing_s = _weighted(raw, SWING_WEIGHTS) + reg.get("swing_adj", 0)
    has_smc = any(raw[k] > 0 for k in ("amd", "sweep", "fvg", "bos"))

    if   leap_s  >= LEAP_STRONG_THR  and has_smc:  leap_v  = "STRONG LEAP"
    elif leap_s  >= LEAP_MOD_THR:                   leap_v  = "MOD LEAP"
    else:                                           leap_v  = "NO LEAP"

    if   swing_s >= SWING_STRONG_THR:               swing_v = "STRONG SWING"
    elif swing_s >= SWING_MOD_THR:                  swing_v = "MOD SWING"
    else:                                           swing_v = "NO SWING"

    return {
        "raw": raw, "leap_s": round(leap_s, 1), "swing_s": round(swing_s, 1),
        "leap_v": leap_v, "swing_v": swing_v,
        "smc_s": raw["amd"] + raw["sweep"] + raw["fvg"] + raw["bos"],
    }


# ── Per-ticker backtest ───────────────────────────────────────────────────────

def _backtest_ticker(ticker: str, full: pd.DataFrame,
                     spy: pd.DataFrame, qqq: pd.DataFrame,
                     test_dates: list, forward_days: list[int]) -> list:
    rows = []
    for td in test_dates:
        sl = full[full.index <= td]
        if len(sl) < 80:
            continue
        actual_entry_date = sl.index[-1]
        price = float(sl["Close"].iloc[-1])

        try:
            entry_pos = full.index.get_loc(actual_entry_date)
        except KeyError:
            entry_pos = max(0, full.index.searchsorted(actual_entry_date, side="right") - 1)

        reg = _regime(spy[spy.index <= td] if spy is not None else None,
                      qqq[qqq.index <= td] if qqq is not None else None)
        sig = _signals(sl, reg)
        if sig is None:
            continue

        # Stock forward returns (secondary reference)
        fwd = {}
        for d in forward_days:
            target = td + timedelta(days=d)
            future = full[full.index >= target]
            fwd[f"ret_{d}d"] = (round((float(future["Close"].iloc[0]) - price) / price * 100, 2)
                                if not future.empty else None)

        # Option path: realized vol as IV proxy, ATM strike
        sigma     = _realized_vol(sl["Close"])
        K         = _atm_strike(price)
        opt       = _option_path(full, entry_pos, K, sigma)           # single 30d (detailed)
        opt_multi = _option_path_multi(full, entry_pos, K, sigma)     # all windows

        multi_cols = {}
        for w in MULTI_WINDOWS:
            r = opt_multi.get(w, {})
            multi_cols[f"mw_touch50_{w}d"]  = r.get("touch_50",  False)
            multi_cols[f"mw_elig_{w}d"]     = r.get("eligible",  False)
            multi_cols[f"mw_peak_{w}d"]     = r.get("peak_pct",  0.0)
            multi_cols[f"mw_P0_{w}d"]       = r.get("P0",        0.0)

        rows.append({
            "ticker": ticker, "date": str(actual_entry_date)[:10],
            "price": round(price, 2),
            "leap_score": sig["leap_s"], "swing_score": sig["swing_s"],
            "leap_verdict": sig["leap_v"], "swing_verdict": sig["swing_v"],
            "regime": reg["label"],
            "sigma_pct": round(sigma * 100, 1),
            "strike": K,
            "rsi_s": sig["raw"]["rsi"], "macd_s": sig["raw"]["macd"],
            "ma_s": sig["raw"]["ma"],   "smc_s": sig["smc_s"],
            "candle_s": sig["raw"]["candles"],
            # Single 30d option path (detailed thresholds)
            "opt_P0":          opt["P0"],
            "opt_peak_pct":    opt["peak_pct"],
            "opt_eligible":    opt["eligible"],
            "opt_touch_10":    opt["touch_10"],
            "opt_touch_25":    opt["touch_25"],
            "opt_touch_50":    opt["touch_50"],
            "opt_touch_100":   opt["touch_100"],
            "opt_touch_day_10": opt["touch_day_10"],
            **multi_cols,
            **fwd,
        })
    return rows


# ── Summary stats ─────────────────────────────────────────────────────────────

def _summary(df: pd.DataFrame, forward_days: list[int]) -> pd.DataFrame:
    verdict_order = ["STRONG SWING", "MOD SWING", "NO SWING",
                     "STRONG LEAP",  "MOD LEAP",  "NO LEAP"]
    records = []
    for vtype in ["swing", "leap"]:
        col = f"{vtype}_verdict"
        for v in [x for x in verdict_order if vtype.upper() in x]:
            sub = df[df[col] == v].copy()
            if sub.empty:
                continue
            row = {"verdict": v, "n": len(sub)}
            sv  = sub[f"{vtype}_score"]
            row["avg_score"] = round(sv.mean(), 1)
            row["min_score"] = round(sv.min(), 1)
            row["max_score"] = round(sv.max(), 1)

            # Stock return metrics (secondary)
            for d in forward_days:
                rets = sub[f"ret_{d}d"].dropna()
                if not rets.empty:
                    row[f"avg_ret_{d}d"] = round(rets.mean(), 1)
                    row[f"win_pct_{d}d"] = round((rets >= WIN_THRESHOLD).mean() * 100, 0)
                else:
                    row[f"avg_ret_{d}d"] = row[f"win_pct_{d}d"] = None

            # Option touch metrics (primary — eligible entries only)
            elig = sub[sub["opt_eligible"] == True]
            row["opt_n_elig"] = len(elig)
            if not elig.empty:
                row["opt_peak_avg"] = round(elig["opt_peak_pct"].mean(), 1)
                for thr in OPT_TOUCH_THRESHOLDS:
                    tcol = f"opt_touch_{thr}"
                    row[f"opt_win_{thr}"] = (
                        round(elig[tcol].mean() * 100, 0) if tcol in elig.columns else None)
                touched10 = elig[elig["opt_touch_10"] == True]["opt_touch_day_10"].dropna()
                row["opt_avg_touch_day"] = round(touched10.mean(), 1) if not touched10.empty else None
            else:
                row["opt_peak_avg"] = row["opt_avg_touch_day"] = None
                for thr in OPT_TOUCH_THRESHOLDS:
                    row[f"opt_win_{thr}"] = None

            records.append(row)
    return pd.DataFrame(records)


# ── HTML helpers ──────────────────────────────────────────────────────────────

_HTML_STYLE = """
  body  { background:#0d1117; color:#c9d1d9; font-family:-apple-system,sans-serif; padding:32px; max-width:1300px; margin:0 auto; }
  h1    { color:#f0f6fc; font-size:22px; margin-bottom:4px; }
  .sub  { color:#8b949e; font-size:13px; margin-bottom:28px; }
  h2    { color:#58a6ff; font-size:15px; margin:36px 0 12px; border-bottom:1px solid #21262d; padding-bottom:6px; }
  h3    { color:#79c0ff; font-size:13px; margin:24px 0 8px; }
  table { border-collapse:collapse; width:100%; font-size:13px; margin-bottom:8px; }
  th    { background:#161b22; color:#8b949e; padding:9px 13px; text-align:left;
          border-bottom:2px solid #30363d; font-size:11px; text-transform:uppercase; letter-spacing:.5px; }
  td    { padding:8px 13px; border-bottom:1px solid #21262d; vertical-align:middle; }
  tr:last-child td { border-bottom:none; }
  tr:hover td      { background:#161b22; }
  .v-strong { color:#22c55e; font-weight:700; }
  .v-mod    { color:#d29922; font-weight:700; }
  .v-no     { color:#6e7681; }
  .win-hi   { color:#22c55e; font-weight:700; }
  .win-mid  { color:#d29922; }
  .win-lo   { color:#6e7681; }
  .bar      { display:inline-block; height:8px; border-radius:3px; margin-right:5px; vertical-align:middle; }
  .note     { color:#6e7681; font-size:11px; margin-top:5px; }
  .tag      { display:inline-block; background:#21262d; border:1px solid #30363d; border-radius:4px;
              padding:2px 8px; font-size:11px; color:#8b949e; margin:2px 3px 2px 0; }
  .tag.new  { border-color:#388bfd44; color:#79c0ff; background:#1c2d3f; }
  .w-hi     { color:#22c55e; }
  .w-lo     { color:#6e7681; }
  .raw-tbl  { font-size:11px; }
  .raw-tbl th { font-size:10px; }
  .grid2    { display:grid; grid-template-columns:1fr 1fr; gap:24px; }
  .hero     { font-size:28px; font-weight:700; }
  .hero-lbl { color:#8b949e; font-size:12px; }
"""


def _bar(pct, color):
    w = int((pct or 0) * 0.7)
    return f'<span class="bar" style="width:{w}px;background:{color}"></span>'


def _win_cls(pct):
    if pct is None:
        return "win-lo"
    return "win-hi" if pct >= 70 else ("win-mid" if pct >= 55 else "win-lo")


def _fmt(val, suffix=""):
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return "—"
    return f"{val}{suffix}"


def _sign(x):
    if isinstance(x, (int, float)):
        return f"+{x}%" if x >= 0 else f"{x}%"
    return "—"


def _opt_rows_html(summ: pd.DataFrame) -> str:
    out = ""
    for _, r in summ.iterrows():
        v   = r["verdict"]
        cls = "v-strong" if "STRONG" in v else ("v-mod" if "MOD" in v else "v-no")
        color = "#22c55e" if "STRONG" in v else ("#d29922" if "MOD" in v else "#6e7681")

        w10  = r.get("opt_win_10");  w25 = r.get("opt_win_25")
        w50  = r.get("opt_win_50");  w100 = r.get("opt_win_100")
        peak = r.get("opt_peak_avg"); tday = r.get("opt_avg_touch_day")

        def _w(val):
            if val is None or (isinstance(val, float) and np.isnan(val)):
                return "—"
            v2 = int(val)
            c = _win_cls(v2)
            return f'<span class="{c}">{v2}%</span>'

        out += f"""<tr>
          <td><span class="{cls}">{v}</span></td>
          <td>{int(r['n'])}</td>
          <td>{int(r.get('opt_n_elig', 0))}</td>
          <td>{r['avg_score']} <span style="color:#6e7681;font-size:11px">({r['min_score']}–{r['max_score']})</span></td>
          <td>{_bar(w10 if w10 is not None else 0, color)}{_w(w10)}</td>
          <td>{_w(w25)}</td>
          <td>{_w(w50)}</td>
          <td>{_w(w100)}</td>
          <td>{_fmt(peak, '%')}</td>
          <td>{_fmt(tday, 'd')}</td>
        </tr>"""
    return out


def _stock_rows_html(summ: pd.DataFrame, forward_days: list[int]) -> str:
    out = ""
    for _, r in summ.iterrows():
        v   = r["verdict"]
        cls = "v-strong" if "STRONG" in v else ("v-mod" if "MOD" in v else "v-no")
        color = "#22c55e" if "STRONG" in v else ("#d29922" if "MOD" in v else "#6e7681")
        cells = ""
        for d in forward_days:
            w = r.get(f"win_pct_{d}d")
            a = r.get(f"avg_ret_{d}d")
            cells += (f"<td>{_sign(a)}</td>"
                      f"<td>{_bar(w if w is not None else 0, color)}"
                      f"{_fmt(w, '%') if w != '—' else '—'}</td>")
        out += f"""<tr>
          <td><span class="{cls}">{v}</span></td>
          <td>{int(r['n'])}</td>
          <td>{r['avg_score']}</td>
          {cells}
        </tr>"""
    return out


def _weights_table_html(label: str, weights: dict) -> str:
    rows = ""
    for sig, w in sorted(weights.items(), key=lambda x: -x[1]):
        raw_max = _RAW_MAXES.get(sig, 0)
        max_pts = round(w * raw_max, 1)
        w_cls   = "w-hi" if w >= 1.5 else ("w-lo" if w < 0.5 else "")
        new_sigs = {"range_contraction", "volume_dryup", "equal_lows", "unusual_oi"}
        sig_disp = (f'<span class="tag new">{sig}</span>' if sig in new_sigs
                    else f'<span class="tag">{sig}</span>')
        rows += (f"<tr><td>{sig_disp}</td>"
                 f"<td class='{w_cls}'><b>{w}</b></td>"
                 f"<td style='color:#6e7681'>{raw_max}</td>"
                 f"<td style='color:#8b949e'>{max_pts}</td></tr>")
    return f"""<div>
<h3>{label}</h3>
<table><thead><tr><th>Signal</th><th>Weight</th><th>Raw Max</th><th>Max Pts</th></tr></thead>
<tbody>{rows}</tbody></table></div>"""


# ── HTML report ───────────────────────────────────────────────────────────────

def _html_report(raw_df: pd.DataFrame, summ: pd.DataFrame, date_str: str,
                 forward_days: list[int], window_label: str) -> Path:
    opt_rows   = _opt_rows_html(summ)
    stk_rows   = _stock_rows_html(summ, forward_days)
    horizon_hdr = "".join(f"<th>Avg {d}d</th><th>Win% {d}d</th>" for d in forward_days)

    total_elig  = int(raw_df["opt_eligible"].sum()) if "opt_eligible" in raw_df.columns else 0
    total_rows  = len(raw_df)
    tickers_str = ", ".join(sorted(raw_df["ticker"].unique()))

    leap_w_html  = _weights_table_html("LEAP Weights (1-year+ expiry)", LEAP_WEIGHTS)
    swing_w_html = _weights_table_html("SWING Weights (30–90 day)", SWING_WEIGHTS)

    raw_cols = ["ticker", "date", "price", "sigma_pct", "strike", "opt_P0",
                "leap_verdict", "leap_score", "swing_verdict", "swing_score",
                "opt_eligible", "opt_peak_pct", "opt_touch_10", "opt_touch_25",
                "opt_touch_50", "regime"]
    raw_cols  = [c for c in raw_cols if c in raw_df.columns]
    raw_html  = raw_df[raw_cols].tail(120).to_html(index=False, border=0,
                  classes="raw-tbl", na_rep="—")

    html = f"""<!DOCTYPE html>
<html lang="en">
<head><meta charset="UTF-8">
<title>Options Backtest — {date_str}</title>
<style>{_HTML_STYLE}</style>
</head>
<body>
<h1>Options Signal Model — Walk-Forward Backtest</h1>
<p class="sub">
  {date_str} &nbsp;·&nbsp; {tickers_str} &nbsp;·&nbsp; Signals {window_label}
  &nbsp;·&nbsp; {total_rows} total signals &nbsp;·&nbsp; {total_elig} eligible for option test
  &nbsp;·&nbsp; Primary win = option closed ≥+10% at any point within {OPT_WINDOW_DAYS}d
  &nbsp;·&nbsp; IV proxy = 20-day realized vol &nbsp;·&nbsp; IV Rank &amp; Earnings excluded
</p>

<h2>Signal Weight Configuration</h2>
<div class="grid2">{leap_w_html}{swing_w_html}</div>

<h2>PRIMARY — Option Premium Touch Win Rates ({OPT_WINDOW_DAYS}-day window, ATM call)</h2>
<p class="note">
  Each entry: ATM call (nearest $5 strike), 30-day expiry, priced with Black-Scholes using 20-day realized vol as IV proxy.
  "Eligible" = had full 30 calendar days of forward data. Win% = closed at that gain level at any daily close within 30d.
  <b>Target: 75%+ on +10% touch for STRONG tier setups.</b>
</p>
<table>
<thead><tr>
  <th>Verdict</th><th>Signals (N)</th><th>Eligible</th><th>Score avg (range)</th>
  <th>+10% touch</th><th>+25% touch</th><th>+50% touch</th><th>+100% touch</th>
  <th>Avg peak gain</th><th>Avg touch day</th>
</tr></thead>
<tbody>{opt_rows}</tbody>
</table>
<p class="note">
  +10% touch = option premium up 10% at any close within 30d. With a 30d ATM call, delta ≈ 0.50,
  so a ~1–3% stock move typically gets you there. +25% = 2–5% stock move. +50% = 4–8% move.
  Avg touch day = how many calendar days until first +10% hit (for winners only).
</p>

<h2>SECONDARY — Stock Price Returns (reference)</h2>
<p class="note">Stock ≥+{WIN_THRESHOLD}% = old win condition. Kept for reference. Primary metric is option touch above.</p>
<table>
<thead><tr>
  <th>Verdict</th><th>N</th><th>Score avg</th>
  {horizon_hdr}
</tr></thead>
<tbody>{stk_rows}</tbody>
</table>

<h2>Signal Weight Configuration</h2>
<p class="note">Highlighted = signals added beyond original model. ≥1.5 weight = green. &lt;0.5 = grey.</p>
<div class="grid2">{leap_w_html}{swing_w_html}</div>

<h2>All Signals — Recent 120</h2>
{raw_html}
</body></html>"""

    out = REPORTS_DIR / f"backtest_{date_str}.html"
    out.write_text(html)
    return out


# ── Comparison configs ────────────────────────────────────────────────────────

_LEGACY_LEAP_W = {
    "rsi": 1.0, "macd": 0.2, "ma": 1.5, "momentum": 0.4, "amd": 1.5,
    "sweep": 1.0, "fvg": 1.5, "bos": 1.0, "candles": 0.9,
    "iv": 1.5, "earnings": 0.5, "volume": 1.0,
}
_LEGACY_SWING_W = {
    "rsi": 1.5, "macd": 0.8, "ma": 0.7, "momentum": 1.5, "amd": 0.6,
    "sweep": 1.5, "fvg": 1.0, "bos": 2.0, "candles": 2.0,
    "iv": 1.0, "earnings": 1.5, "volume": 2.0,
}


def _build_config(name, leap_w, swing_w, added=None, notes=""):
    lmax = sum(_RAW_MAXES.get(k, 0) * w for k, w in leap_w.items())
    smax = sum(_RAW_MAXES.get(k, 0) * w for k, w in swing_w.items())
    return {
        "name": name, "leap_w": leap_w, "swing_w": swing_w,
        "lmax": lmax, "smax": smax,
        "l_strong": lmax * 0.28, "l_mod": lmax * 0.21,
        "s_strong": smax * 0.27, "s_mod": smax * 0.19,
        "added": added or [], "notes": notes,
    }


COMPARISON_CONFIGS = [
    _build_config("v1 — legacy", _LEGACY_LEAP_W, _LEGACY_SWING_W,
                  notes="Original weights. No leading signals."),
    _build_config("v2 — +range_contraction",
                  {**_LEGACY_LEAP_W,  "range_contraction": 1.2},
                  {**_LEGACY_SWING_W, "range_contraction": 1.8},
                  added=["range_contraction (leap 1.2 / swing 1.8)"],
                  notes="Added ATR coil signal."),
    _build_config("v3 — +vol_dryup",
                  {**_LEGACY_LEAP_W,  "range_contraction": 1.2, "volume_dryup": 0.8},
                  {**_LEGACY_SWING_W, "range_contraction": 1.8, "volume_dryup": 2.0},
                  added=["range_contraction", "volume_dryup (swing 2.0)"],
                  notes="Sellers exhausting = reversal NOW. Backtest winner."),
    _build_config("v4 — full (current)", LEAP_WEIGHTS, SWING_WEIGHTS,
                  added=["range_contraction", "volume_dryup", "equal_lows"],
                  notes="Current live model."),
]


def _verdict(raw, reg, cfg):
    leap_s  = _weighted(raw, cfg["leap_w"])  + reg.get("leap_adj",  0)
    swing_s = _weighted(raw, cfg["swing_w"]) + reg.get("swing_adj", 0)
    has_smc = any(raw.get(k, 0) > 0 for k in ("amd", "sweep", "fvg", "bos"))
    lv = ("STRONG LEAP" if leap_s  >= cfg["l_strong"] and has_smc else
          "MOD LEAP"    if leap_s  >= cfg["l_mod"]             else "NO LEAP")
    sv = ("STRONG SWING" if swing_s >= cfg["s_strong"] else
          "MOD SWING"    if swing_s >= cfg["s_mod"]    else "NO SWING")
    return lv, sv, round(leap_s, 1), round(swing_s, 1)


# ── Print helpers ─────────────────────────────────────────────────────────────

def _print_opt_table(summ: pd.DataFrame, verdict_order: list[str], indent: str = "") -> None:
    hdr = (f"{indent}{'Verdict':<18} {'N':>4}  {'Elig':>5}  {'Score':>12}  "
           f"{'+10%':>7} {'+25%':>7} {'+50%':>7} {'+100%':>7}  {'PeakAvg':>8}  {'TouchDay':>9}")
    print(hdr)
    print(f"{indent}{'-' * 85}")

    for v in verdict_order:
        row = summ[summ["verdict"] == v]
        if row.empty:
            continue
        r = row.iloc[0]
        score_str = f"{r['avg_score']} ({r['min_score']}–{r['max_score']})"

        def _p(k):
            val = r.get(k)
            if val is None or (isinstance(val, float) and np.isnan(val)):
                return "  —  "
            return f"{int(val):>4}%"

        peak = r.get("opt_peak_avg")
        tday = r.get("opt_avg_touch_day")
        peak_s = f"{peak:>+7.1f}%" if peak is not None and not np.isnan(peak) else "      —"
        tday_s = f"{tday:>6.1f}d"  if tday is not None and not np.isnan(tday) else "       —"

        line = (f"{indent}{v:<18} {int(r['n']):>4}  {int(r.get('opt_n_elig', 0)):>5}  "
                f"{score_str:>12}  "
                f"{_p('opt_win_10')} {_p('opt_win_25')} {_p('opt_win_50')} {_p('opt_win_100')}  "
                f"{peak_s}  {tday_s}")
        print(line)


def _print_stock_table(summ: pd.DataFrame, forward_days: list[int],
                       verdict_order: list[str], indent: str = "") -> None:
    hdr = f"{indent}{'Verdict':<18} {'N':>4}  {'Score':>12}  "
    for d in forward_days:
        hdr += f"{f'{d}d avg':>7} {f'{d}d win%':>8}  "
    print(hdr)
    print(f"{indent}{'-' * (42 + 17 * len(forward_days))}")

    for v in verdict_order:
        row = summ[summ["verdict"] == v]
        if row.empty:
            continue
        r = row.iloc[0]
        score_str = f"{r['avg_score']} ({r['min_score']}–{r['max_score']})"
        line = f"{indent}{v:<18} {int(r['n']):>4}  {score_str:>12}  "
        for d in forward_days:
            a = r.get(f"avg_ret_{d}d"); w = r.get(f"win_pct_{d}d")
            a_s = _sign(a) if a is not None and not (isinstance(a, float) and np.isnan(a)) else "—"
            w_s = f"{int(w)}%" if w is not None and not (isinstance(w, float) and np.isnan(w)) else "—"
            line += f"{a_s:>7} {w_s:>8}  "
        print(line)


# ── Comparison runner ─────────────────────────────────────────────────────────

def _summ_from_rows(rows, forward_days):
    df    = pd.DataFrame(rows)
    order = ["STRONG SWING","MOD SWING","NO SWING","STRONG LEAP","MOD LEAP","NO LEAP"]
    records = []
    for vtype in ["swing","leap"]:
        vcol = f"{vtype}_v"
        for v in [x for x in order if vtype.upper() in x]:
            sub = df[df[vcol] == v]
            if sub.empty:
                continue
            rec = {"verdict": v, "n": len(sub),
                   "avg_score": round(sub[f"{vtype}_s"].mean(), 1),
                   "min_score": round(sub[f"{vtype}_s"].min(),  1),
                   "max_score": round(sub[f"{vtype}_s"].max(),  1)}
            for d in forward_days:
                rets = sub[f"ret_{d}d"].dropna()
                rec[f"avg_ret_{d}d"] = round(rets.mean(), 1) if len(rets) >= 3 else None
                rec[f"win_pct_{d}d"] = round((rets >= WIN_THRESHOLD).mean()*100, 0) if len(rets) >= 3 else None
            elig = sub[sub["opt_eligible"] == True] if "opt_eligible" in sub.columns else pd.DataFrame()
            rec["opt_n_elig"] = len(elig)
            if not elig.empty:
                rec["opt_peak_avg"] = round(elig["opt_peak_pct"].mean(), 1)
                for thr in OPT_TOUCH_THRESHOLDS:
                    tcol = f"opt_touch_{thr}"
                    rec[f"opt_win_{thr}"] = round(elig[tcol].mean()*100, 0) if tcol in elig.columns else None
                t10 = elig[elig["opt_touch_10"]==True]["opt_touch_day_10"].dropna()
                rec["opt_avg_touch_day"] = round(t10.mean(), 1) if not t10.empty else None
            else:
                rec["opt_peak_avg"] = rec["opt_avg_touch_day"] = None
                for thr in OPT_TOUCH_THRESHOLDS:
                    rec[f"opt_win_{thr}"] = None
            records.append(rec)
    return pd.DataFrame(records)


def run_comparison(tickers=None, months_back=36, step_days=10,
                   forward_days=None, end_offset_days=None):
    tickers      = tickers or DEFAULT_TICKERS
    forward_days = forward_days or DEFAULT_FORWARD_DAYS
    today        = pd.Timestamp.today().normalize()
    start_bt, end_bt, offset = _backtest_window(today, months_back, forward_days, end_offset_days)
    all_dates = pd.date_range(start=start_bt, end=end_bt, freq=f"{step_days}B")

    print(f"\n{'='*78}")
    print(f"  SIGNAL COMPARISON — {len(COMPARISON_CONFIGS)} configs  |  {str(start_bt)[:10]} → {str(end_bt)[:10]}")
    print(f"  Win = option closed ≥+10% within {OPT_WINDOW_DAYS}d  |  unusual_oi excluded\n")

    try:
        spy = _fetch("SPY"); qqq = _fetch("QQQ")
        print("  SPY/QQQ downloaded")
    except Exception:
        spy = qqq = None

    all_points = []
    for i, ticker in enumerate(tickers):
        print(f"  [{i+1}/{len(tickers)}] {ticker}...", end=" ", flush=True)
        try:
            full = _fetch(ticker)
            count = 0
            for td in all_dates:
                sl = full[full.index <= td]
                if len(sl) < 80:
                    continue
                actual = sl.index[-1]
                try:
                    ep = full.index.get_loc(actual)
                except KeyError:
                    ep = max(0, full.index.searchsorted(actual, side="right") - 1)
                reg = _regime(spy[spy.index <= td] if spy is not None else None,
                              qqq[qqq.index <= td] if qqq is not None else None)
                sig = _signals(sl, reg)
                if sig is None:
                    continue
                fwd = {}
                for d in forward_days:
                    fut = full[full.index >= td + timedelta(days=d)]
                    fwd[f"ret_{d}d"] = (round((float(fut["Close"].iloc[0]) -
                                               float(sl["Close"].iloc[-1])) /
                                              float(sl["Close"].iloc[-1]) * 100, 2)
                                        if not fut.empty else None)
                sigma = _realized_vol(sl["Close"])
                K     = _atm_strike(float(sl["Close"].iloc[-1]))
                opt   = _option_path(full, ep, K, sigma)
                all_points.append({"raw": sig["raw"], "reg": reg,
                                   **{k: opt[k] for k in opt},
                                   **fwd})
                count += 1
            print(f"{count} points")
        except Exception as e:
            print(f"ERROR: {e}")

    if not all_points:
        print("No data."); return

    verdict_order = ["STRONG SWING","MOD SWING","NO SWING","STRONG LEAP","MOD LEAP","NO LEAP"]
    for cfg in COMPARISON_CONFIGS:
        rows = []
        for pt in all_points:
            lv, sv, ls, ss = _verdict(pt["raw"], pt["reg"], cfg)
            rows.append({"leap_v": lv, "swing_v": sv, "leap_s": ls, "swing_s": ss,
                         **{k: pt[k] for k in pt if k.startswith("ret_") or k.startswith("opt_")}})
        summ = _summ_from_rows(rows, forward_days)
        print(f"\n  ── {cfg['name']} ──")
        _print_opt_table(summ, verdict_order, indent="  ")

    print(f"\n{'='*78}")
    print(f"  NOTE: unusual_oi = live-only. IV proxy = realized vol (no historical IV).\n")


# ── Main run ──────────────────────────────────────────────────────────────────

def run(tickers=None, months_back=36, step_days=10,
        forward_days=None, end_offset_days=None):
    tickers      = tickers or DEFAULT_TICKERS
    forward_days = forward_days or DEFAULT_FORWARD_DAYS
    today        = pd.Timestamp.today().normalize()
    start_bt, end_bt, offset = _backtest_window(today, months_back, forward_days, end_offset_days)
    window_label = f"{str(start_bt)[:10]} → {str(end_bt)[:10]}"
    all_dates    = pd.date_range(start=start_bt, end=end_bt, freq=f"{step_days}B")

    print(f"\nBacktest window : {window_label}")
    print(f"End offset      : {offset}d before today")
    print(f"Forward horizons: {forward_days} calendar days")
    print(f"Signal dates    : {len(all_dates)} per ticker")
    print(f"Tickers         : {', '.join(tickers)}")
    print(f"Option test     : ATM call, {OPT_WINDOW_DAYS}d window, IV = 20-day realized vol")
    print(f"\nDownloading data...")

    try:
        spy = _fetch("SPY"); qqq = _fetch("QQQ")
        print("  SPY/QQQ downloaded")
    except Exception as e:
        print(f"  SPY/QQQ error: {e}"); spy = qqq = None

    all_rows = []
    for i, ticker in enumerate(tickers):
        print(f"  [{i+1}/{len(tickers)}] {ticker}...", end=" ", flush=True)
        try:
            full = _fetch(ticker)
            rows = _backtest_ticker(ticker, full, spy, qqq, list(all_dates), forward_days)
            all_rows.extend(rows)
            print(f"{len(rows)} signals")
        except Exception as e:
            print(f"ERROR: {e}")

    if not all_rows:
        print("No results."); return

    df       = pd.DataFrame(all_rows).sort_values(["ticker", "date"]).reset_index(drop=True)
    summ     = _summary(df, forward_days)
    date_str = str(today)[:10]

    n_elig   = int(df["opt_eligible"].sum()) if "opt_eligible" in df.columns else 0
    print(f"\n  Total signals   : {len(df)}")
    print(f"  Eligible for opt: {n_elig}  (excluded if <{OPT_WINDOW_DAYS}d of forward data)")
    for d in forward_days:
        col = f"ret_{d}d"
        print(f"  {d}d stock ret available: {int(df[col].notna().sum())}/{len(df)}")

    csv_path  = REPORTS_DIR / f"backtest_{date_str}.csv"
    df.to_csv(csv_path, index=False)
    html_path = _html_report(df, summ, date_str, forward_days, window_label)

    verdict_order = ["STRONG SWING", "MOD SWING", "NO SWING",
                     "STRONG LEAP",  "MOD LEAP",  "NO LEAP"]

    print(f"\n{'='*90}")
    print(f"  OPTION TOUCH WIN RATES  |  {date_str}  |  ATM 30d call, realized vol as IV proxy")
    print(f"  Primary target: 75%+ on +10% touch for STRONG tier")
    print(f"{'='*90}")
    _print_opt_table(summ, verdict_order)

    print(f"\n{'='*90}")
    print(f"  STOCK RETURNS (secondary reference)  |  stock ≥+{WIN_THRESHOLD}% = old win condition")
    print(f"{'='*90}")
    _print_stock_table(summ, forward_days, verdict_order)

    # ── Score sensitivity (option touch primary metric) ───────────────────────
    swing_h = 60 if 60 in forward_days else forward_days[-1]

    print(f"\n  SWING SCORE SENSITIVITY  (option +10% touch within {OPT_WINDOW_DAYS}d | stock ≥+{WIN_THRESHOLD}% at {swing_h}d)")
    print(f"  {'Score ≥':<10} {'N':>5}  {'Elig':>5}  {'+10%':>6}  {'+25%':>6}  {'+50%':>6}  {'PeakAvg':>8}  {'Stk-win':>8}")
    print(f"  {'-'*68}")
    for thr in range(15, 50, 3):
        sub  = df[df["swing_score"] >= thr]
        elig = sub[sub["opt_eligible"] == True] if "opt_eligible" in sub.columns else pd.DataFrame()
        if len(elig) < 3:
            break
        w10  = round(elig["opt_touch_10"].mean() * 100, 0)
        w25  = round(elig["opt_touch_25"].mean() * 100, 0)
        w50  = round(elig["opt_touch_50"].mean() * 100, 0)
        peak = round(elig["opt_peak_pct"].mean(), 1)
        rets = sub[f"ret_{swing_h}d"].dropna()
        sw   = f"{round((rets >= WIN_THRESHOLD).mean()*100, 0):.0f}%" if len(rets) >= 3 else "—"
        print(f"  {thr:<10} {len(sub):>5}  {len(elig):>5}  "
              f"{w10:>5.0f}%  {w25:>5.0f}%  {w50:>5.0f}%  {peak:>+7.1f}%  {sw:>8}")

    print(f"\n  LEAP SCORE SENSITIVITY   (option +10% touch within {OPT_WINDOW_DAYS}d | stock ≥+{WIN_THRESHOLD}% at 90d)")
    print(f"  {'Score ≥':<10} {'N':>5}  {'Elig':>5}  {'+10%':>6}  {'+25%':>6}  {'+50%':>6}  {'PeakAvg':>8}  {'Stk-win':>8}")
    print(f"  {'-'*68}")
    leap_h = 90 if 90 in forward_days else forward_days[-1]
    for thr in range(10, 40, 2):
        sub  = df[df["leap_score"] >= thr]
        elig = sub[sub["opt_eligible"] == True] if "opt_eligible" in sub.columns else pd.DataFrame()
        if len(elig) < 3:
            break
        w10  = round(elig["opt_touch_10"].mean() * 100, 0)
        w25  = round(elig["opt_touch_25"].mean() * 100, 0)
        w50  = round(elig["opt_touch_50"].mean() * 100, 0)
        peak = round(elig["opt_peak_pct"].mean(), 1)
        rets = sub[f"ret_{leap_h}d"].dropna()
        sw   = f"{round((rets >= WIN_THRESHOLD).mean()*100, 0):.0f}%" if len(rets) >= 3 else "—"
        print(f"  {thr:<10} {len(sub):>5}  {len(elig):>5}  "
              f"{w10:>5.0f}%  {w25:>5.0f}%  {w50:>5.0f}%  {peak:>+7.1f}%  {sw:>8}")

    # ── Multi-horizon option window analysis ─────────────────────────────────
    print(f"\n{'='*90}")
    print(f"  MULTI-HORIZON: +50% option touch win rate by holding window")
    print(f"  (ATM call entry, constant realized vol as IV proxy, each window = option expiry)")
    print(f"{'='*90}")

    w_labels = {1: "1 day", 7: "1 week", 30: "1 month", 90: "3 months", 180: "6 months", 365: "1 year"}
    print(f"\n  {'Window':<12} {'':>4}  ", end="")
    for v in ["STRONG SWING", "MOD SWING", "NO SWING", "STRONG LEAP", "MOD LEAP", "NO LEAP"]:
        print(f"  {v[:12]:<14}", end="")
    print()
    print(f"  {'-'*115}")

    for w in MULTI_WINDOWS:
        ecol  = f"mw_elig_{w}d"
        tcol  = f"mw_touch50_{w}d"
        pcol  = f"mw_peak_{w}d"
        if ecol not in df.columns:
            continue
        print(f"  {w_labels[w]:<12} (T={w:>3}d)  ", end="")
        for v in ["STRONG SWING", "MOD SWING", "NO SWING", "STRONG LEAP", "MOD LEAP", "NO LEAP"]:
            vtype = "swing" if "SWING" in v else "leap"
            vcol  = f"{vtype}_verdict"
            sub_e = df[(df[vcol] == v) & (df[ecol] == True)]
            if sub_e.empty:
                print(f"  {'—':>14}", end="")
                continue
            rate  = round(sub_e[tcol].mean() * 100, 1)
            flag  = "✅" if rate >= 75 else ("⚠️" if rate >= 65 else "  ")
            print(f"  {rate:>5.1f}% {flag:<7}", end="")
        print()

    print(f"\n  KEY: ✅ = ≥75% (target)  ⚠️ = 65-74%  blank = <65%")
    print(f"  Longer windows give the option more time → higher touch rates")
    print(f"  1d = next-close only  |  1w = 5 trading days  |  1y = LEAP territory")

    print(f"\n{'='*90}")
    print(f"\nCSV  : {csv_path}")
    print(f"HTML : {html_path}")
    print(f"Open : open '{html_path}'\n")


# ── RSI experiment helpers ────────────────────────────────────────────────────

def _rsi_series(close: pd.Series, period: int = 14) -> pd.Series:
    delta = close.diff()
    ag = delta.clip(lower=0).ewm(com=period-1, min_periods=period, adjust=False).mean()
    al = (-delta).clip(lower=0).ewm(com=period-1, min_periods=period, adjust=False).mean()
    return 100 - 100 / (1 + ag / al.replace(0, np.nan))


def _rsi_slope_based(df: pd.DataFrame, period: int = 14) -> int:
    """Slope-based RSI (current logic). Shared for period variants."""
    rsi = _rsi_series(df["Close"], period=period)
    if len(rsi.dropna()) < 5:
        return 0
    current   = float(rsi.iloc[-1])
    rsi_5_min = float(rsi.iloc[-5:].min())
    rsi_3_ago = float(rsi.iloc[-4]) if len(rsi) >= 4 else current
    turning_up = current > rsi_3_ago
    if rsi_5_min < 30 and turning_up and current < 50: return 4
    if rsi_5_min < 35 and turning_up and current < 50: return 3
    if rsi_5_min < 40 and turning_up and current < 55: return 2
    if current < 40:                                   return 1
    return 0


def _rsi_level_only(df: pd.DataFrame) -> int:
    """Level-only: no slope gate, just how low is RSI right now."""
    rsi = _rsi_series(df["Close"])
    if len(rsi.dropna()) < 2:
        return 0
    v = float(rsi.iloc[-1])
    if v < 25: return 4
    if v < 30: return 3
    if v < 35: return 2
    if v < 40: return 1
    return 0


def _rsi_divergence_only(df: pd.DataFrame) -> int:
    """Only score bullish RSI divergence at swing lows. Level/slope = 0."""
    if len(df) < 40:
        return 0
    rsi = _rsi_series(df["Close"])
    current = float(rsi.iloc[-1])
    if current >= 50:
        return 0
    swing_lows = [idx for idx in range(5, len(df) - 5)
                  if float(df["Low"].iloc[idx]) == float(df["Low"].iloc[idx-5:idx+6].min())]
    if len(swing_lows) >= 2:
        sl1, sl2 = swing_lows[-2], swing_lows[-1]
        price_lower = float(df["Low"].iloc[sl2]) < float(df["Low"].iloc[sl1])
        rsi_higher  = float(rsi.iloc[sl2]) > float(rsi.iloc[sl1])
        if price_lower and rsi_higher and (len(df) - 1 - sl2) <= 10:
            return 2
    return 0


_RSI_CONFIGS = {
    "A_current_14p":    lambda df: _rsi_slope_based(df, 14),
    "B_level_only":     _rsi_level_only,
    "C_removed":        lambda df: 0,
    "D_fast_9p":        lambda df: _rsi_slope_based(df, 9),
    "E_slow_21p":       lambda df: _rsi_slope_based(df, 21),
    "F_divergence_only": _rsi_divergence_only,
}

_RSI_WEIGHT = 1.5   # matches SWING_WEIGHTS["rsi"]


def run_rsi_experiment(tickers=None, months_back=36, step_days=10,
                       forward_days=None, end_offset_days=None):
    """
    Test 6 RSI scoring configurations on the same signal data.
    For each date point: swap out the raw RSI score, recompute swing_score,
    re-assign verdicts, compare option win rates.
    Downloads data once — no duplicate fetching.
    """
    from .scoring import SWING_WEIGHTS
    tickers      = tickers or DEFAULT_TICKERS
    forward_days = forward_days or DEFAULT_FORWARD_DAYS
    today        = pd.Timestamp.today().normalize()
    start_bt, end_bt, _ = _backtest_window(today, months_back, forward_days, end_offset_days)
    all_dates    = pd.date_range(start=start_bt, end=end_bt, freq=f"{step_days}B")
    date_str     = str(today)[:10]

    print(f"\n{'='*80}")
    print(f"  RSI EXPERIMENT — 6 scoring configurations")
    print(f"  Window: {str(start_bt)[:10]} → {str(end_bt)[:10]}  |  {len(tickers)} tickers")
    print(f"  Primary win = option +50% touch within 30d (ATM call)")
    print(f"{'='*80}")

    try:
        spy = _fetch("SPY"); qqq = _fetch("QQQ")
        print("  SPY/QQQ downloaded")
    except Exception:
        spy = qqq = None

    # Collect raw signal data for every date point
    points = []
    for i, ticker in enumerate(tickers):
        print(f"  [{i+1}/{len(tickers)}] {ticker}...", end=" ", flush=True)
        try:
            full = _fetch(ticker)
            count = 0
            for td in all_dates:
                sl = full[full.index <= td]
                if len(sl) < 80:
                    continue
                actual = sl.index[-1]
                try:
                    ep = full.index.get_loc(actual)
                except KeyError:
                    ep = max(0, full.index.searchsorted(actual, side="right") - 1)
                reg = _regime(spy[spy.index <= td] if spy is not None else None,
                              qqq[qqq.index <= td] if qqq is not None else None)
                sig = _signals(sl, reg)
                if sig is None:
                    continue
                opt = _option_path(full, ep, _atm_strike(float(sl["Close"].iloc[-1])),
                                   _realized_vol(sl["Close"]))
                # Compute RSI score for all 6 configs at this date
                rsi_scores = {k: fn(sl) for k, fn in _RSI_CONFIGS.items()}
                points.append({
                    "swing_score_base": sig["swing_s"],
                    "rsi_base":         sig["raw"]["rsi"],
                    "swing_adj":        reg.get("swing_adj", 0),
                    "opt_eligible":     opt["eligible"],
                    "opt_touch_50":     opt["touch_50"],
                    "opt_touch_10":     opt["touch_10"],
                    "opt_peak_pct":     opt["peak_pct"],
                    **{f"rsi_{k}": v for k, v in rsi_scores.items()},
                })
                count += 1
            print(f"{count} pts")
        except Exception as e:
            print(f"ERROR: {e}")

    if not points:
        print("No data."); return

    pts = pd.DataFrame(points)
    elig = pts[pts["opt_eligible"] == True].copy()

    print(f"\n  Total points: {len(pts)}  |  Eligible: {len(elig)}")
    print(f"\n  {'Config':<22}  {'STRONG n':>9}  {'WIN50':>7}  {'WIN10':>7}  {'PeakAvg':>8}  {'vs baseline':>12}")
    print(f"  {'-'*72}")

    base_win50 = None
    for cfg_key in _RSI_CONFIGS:
        rsi_col   = f"rsi_{cfg_key}"
        # Recompute swing_score: remove old RSI contribution, add new
        new_swing = (elig["swing_score_base"]
                     - elig["rsi_base"] * _RSI_WEIGHT
                     + elig[rsi_col]    * _RSI_WEIGHT)
        strong_mask = new_swing >= SWING_STRONG_THR
        strong = elig[strong_mask]
        if len(strong) < 3:
            print(f"  {cfg_key:<22}  {'(n<3)':>9}")
            continue
        win50 = strong["opt_touch_50"].mean() * 100
        win10 = strong["opt_touch_10"].mean() * 100
        peak  = strong["opt_peak_pct"].mean()
        if base_win50 is None:
            base_win50 = win50
            delta = "  (baseline)"
        else:
            delta = f"  {win50-base_win50:+.1f}pp"
        print(f"  {cfg_key:<22}  {len(strong):>9}  {win50:>6.1f}%  {win10:>6.1f}%  {peak:>+7.1f}%{delta}")

    # Sensitivity: for config A vs C (removed), show win rate by swing score band
    print(f"\n  SCORE BAND BREAKDOWN — Config A (current) vs Config C (RSI removed)")
    print(f"  {'Score band':<14}  {'A win50':>8}  {'C win50':>8}  {'A n':>6}  {'C n':>6}")
    print(f"  {'-'*48}")
    for lo, hi in [(15,20),(20,24),(24,27),(27,31),(31,40)]:
        for lbl, cfg in [("A", "A_current_14p"), ("C", "C_removed")]:
            rsi_col   = f"rsi_{cfg}"
            new_swing = (elig["swing_score_base"]
                         - elig["rsi_base"] * _RSI_WEIGHT
                         + elig[rsi_col]    * _RSI_WEIGHT)
            sub = elig[(new_swing >= lo) & (new_swing < hi)]
            if lbl == "A":
                a_win = sub["opt_touch_50"].mean()*100 if len(sub) >= 3 else None
                a_n   = len(sub)
            else:
                c_win = sub["opt_touch_50"].mean()*100 if len(sub) >= 3 else None
                c_n   = len(sub)
        a_s = f"{a_win:.1f}%" if a_win is not None else "—"
        c_s = f"{c_win:.1f}%" if c_win is not None else "—"
        print(f"  {lo}-{hi:<10}  {a_s:>8}  {c_s:>8}  {a_n:>6}  {c_n:>6}")

    print(f"\n  KEY: SWING_STRONG_THR={SWING_STRONG_THR} | RSI weight={_RSI_WEIGHT}")
    print(f"  Configs: A=14p-slope(current) B=level-only C=removed D=9p-slope E=21p-slope F=divergence-only")
    print(f"{'='*80}\n")


# ── CLI ───────────────────────────────────────────────────────────────────────

def _resolve_backtest_args(args):
    forward_days = _parse_forward_days(args.forward_days)
    end_offset   = args.end_offset
    if args.recent:
        end_offset = args.end_offset if args.end_offset is not None else 14
    return forward_days, end_offset


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Backtest options signal model")
    parser.add_argument("--tickers",      nargs="+", help="Tickers to test")
    parser.add_argument("--months",       type=int, default=36,
                        help="Months of signal history (default: 36 = 3 years)")
    parser.add_argument("--step-days",    type=int, default=10,
                        help="Business days between signal dates (default: 10)")
    parser.add_argument("--forward-days", default="30,60,90",
                        help="Comma-sep forward stock return horizons (default: 30,60,90)")
    parser.add_argument("--end-offset",   type=int, default=None,
                        help="Days before today for last signal (default: max(fwd)+30)")
    parser.add_argument("--recent",       action="store_true",
                        help="Include signals through ~2 weeks ago (end-offset=14)")
    parser.add_argument("--compare",      action="store_true",
                        help="Run 4-config weight comparison")
    parser.add_argument("--puts",         action="store_true",
                        help="Run bearish put scanner backtest")
    parser.add_argument("--rsi-compare",  action="store_true",
                        help="Run 6-config RSI scoring experiment")
    args = parser.parse_args()
    forward_days, end_offset = _resolve_backtest_args(args)
    kwargs = dict(tickers=args.tickers, months_back=args.months,
                  step_days=args.step_days, forward_days=forward_days,
                  end_offset_days=end_offset)
    if args.compare:
        run_comparison(**kwargs)
    elif args.puts:
        run_puts(**kwargs)
    elif args.rsi_compare:
        run_rsi_experiment(**kwargs)
    else:
        run(**kwargs)
