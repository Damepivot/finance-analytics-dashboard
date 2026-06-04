"""
Day Trade Forward Test Logger
==============================
Logs every PRIME / WATCH day trade signal, then settles each trade at end of day
by replaying the 5-min bar sequence to determine realistic outcome.

Usage:
  python3 -m OPTIONS_MODEL.forward_test --scan          # morning: log today's signals
  python3 -m OPTIONS_MODEL.forward_test --settle        # EOD: settle open trades
  python3 -m OPTIONS_MODEL.forward_test --stats         # print running performance summary
  python3 -m OPTIONS_MODEL.forward_test --scan --settle # do both in one shot

Log file: OPTIONS_MODEL/reports/forward_test_log.csv
"""

import argparse
import csv
import os
import sys
from datetime import datetime, date, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import yfinance as yf

# ── Paths ─────────────────────────────────────────────────────────────────────

_HERE   = Path(__file__).parent
_PARENT = _HERE.parent
if str(_PARENT) not in sys.path:
    sys.path.insert(0, str(_PARENT))

LOG_PATH = _HERE / "reports" / "forward_test_log.csv"

_LOG_FIELDS = [
    "date", "signal_time", "ticker", "verdict",
    "entry_price", "stop_price", "tp1_price", "tp2_price",
    "score", "score_max", "score_pct",
    "orb_high", "orb_low", "vwap",
    "orb_note", "vwap_note", "vol_note", "rs_note",
    "status",                     # OPEN / TP2_HIT / TP1_HIT / STOPPED / EXPIRED
    "outcome_price", "outcome_time",
    "pnl_pct",                    # % gain/loss from entry to outcome
    "tp1_hit", "tp2_hit",         # bool
    "stop_hit",
    "bars_to_tp1",                # how many 5-min bars until TP1
]

ET = ZoneInfo("America/New_York")

# ── CSV helpers ───────────────────────────────────────────────────────────────

def _read_log() -> pd.DataFrame:
    if not LOG_PATH.exists():
        return pd.DataFrame(columns=_LOG_FIELDS)
    df = pd.read_csv(LOG_PATH, dtype=str)
    for c in _LOG_FIELDS:
        if c not in df.columns:
            df[c] = ""
    return df


def _write_log(df: pd.DataFrame):
    LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
    df[_LOG_FIELDS].to_csv(LOG_PATH, index=False)


def _append_rows(rows: list[dict]):
    """Append new signal rows to the log, avoiding duplicates on (date, ticker)."""
    log  = _read_log()
    today_str = str(date.today())
    # Drop any stale OPEN rows for today's tickers (re-scan overwrites)
    existing_open = (log["date"] == today_str) & (log["status"] == "OPEN")
    tickers_new   = {r["ticker"] for r in rows}
    drop_mask     = existing_open & log["ticker"].isin(tickers_new)
    log           = log[~drop_mask].copy()

    new_df = pd.DataFrame(rows)
    for c in _LOG_FIELDS:
        if c not in new_df.columns:
            new_df[c] = ""
    log = pd.concat([log, new_df[_LOG_FIELDS]], ignore_index=True)
    _write_log(log)
    return len(rows)


# ── Scan ──────────────────────────────────────────────────────────────────────

def _load_tickers() -> list[str]:
    import json
    cfg_path = _PARENT / "dashboard" / "stocks_config.json"
    if cfg_path.exists():
        with open(cfg_path) as f:
            cfg = json.load(f)
        return cfg.get("active_tickers", [])
    return ["NVDA", "NFLX", "AMZN", "META", "GOOGL", "HOOD", "SMH", "GDX", "SPY", "QQQ"]


def scan(tickers: list[str] = None, verbose: bool = True) -> list[dict]:
    """
    Run the day trading scanner on all tickers.
    Returns list of signal dicts for PRIME and WATCH verdicts.
    Logs results to CSV.
    """
    from OPTIONS_MODEL.scoring import build_daytrade_verdict, DAYTRADING_MAX, DAYTRADING_WEIGHTS
    from OPTIONS_MODEL.signals.daytrading import (
        run_daytrading_signals, fetch_intraday, _today_session,
    )

    tickers   = tickers or _load_tickers()
    now_et    = datetime.now(ET)
    today_str = str(date.today())
    time_str  = now_et.strftime("%H:%M:%S ET")

    # Fetch SPY once for relative strength
    spy_today = None
    try:
        spy_raw = yf.Ticker("SPY").history(period="1d", interval="5m")
        if spy_raw.index.tz is not None:
            spy_raw.index = spy_raw.index.tz_convert("America/New_York")
        spy_today = spy_raw[spy_raw.index.date == spy_raw.index[-1].date()].copy()
        if spy_today.empty:
            spy_today = None
    except Exception:
        pass

    rows = []
    for ticker in tickers:
        try:
            dt_raw = run_daytrading_signals(ticker, spy_today)
        except Exception as e:
            if verbose:
                print(f"  {ticker}: error — {e}")
            continue

        if "error" in dt_raw or dt_raw.get("score", -1) == 0:
            continue

        result = build_daytrade_verdict(
            ticker, dt_raw["price"], dt_raw["raw"], dt_raw["signals"]
        )
        verdict = result.get("daytrade_verdict", "NO SETUP")
        if verdict not in ("PRIME DAY TRADE", "DAY TRADE WATCH"):
            continue

        price   = dt_raw["price"]
        detail  = result.get("daytrade", {})
        score   = result.get("daytrade_score", 0)
        sigs    = dt_raw.get("signals", {})
        orb     = sigs.get("orb", {})
        vwap    = sigs.get("vwap", {})

        # Derive stop/TP from the verdict detail (already computed in scoring.py)
        stop_pct = 0.5
        tp1_pct  = 1.0
        tp2_pct  = 2.0
        stop  = round(price * (1 - stop_pct / 100), 2)
        tp1   = round(price * (1 + tp1_pct / 100), 2)
        tp2   = round(price * (1 + tp2_pct / 100), 2)

        row = {
            "date":         today_str,
            "signal_time":  time_str,
            "ticker":       ticker,
            "verdict":      verdict,
            "entry_price":  price,
            "stop_price":   stop,
            "tp1_price":    tp1,
            "tp2_price":    tp2,
            "score":        round(score, 1),
            "score_max":    round(DAYTRADING_MAX, 0),
            "score_pct":    f"{score / DAYTRADING_MAX * 100:.0f}%",
            "orb_high":     orb.get("orb_high", ""),
            "orb_low":      orb.get("orb_low", ""),
            "vwap":         vwap.get("vwap", ""),
            "orb_note":     orb.get("note", ""),
            "vwap_note":    vwap.get("note", ""),
            "vol_note":     sigs.get("volume", {}).get("note", ""),
            "rs_note":      sigs.get("rel_strength", {}).get("note", ""),
            "status":       "OPEN",
            "outcome_price": "",
            "outcome_time":  "",
            "pnl_pct":       "",
            "tp1_hit":       "",
            "tp2_hit":       "",
            "stop_hit":      "",
            "bars_to_tp1":   "",
        }
        rows.append(row)

        if verbose:
            flag = "★ PRIME" if verdict == "PRIME DAY TRADE" else "◎ WATCH"
            print(f"  {flag}  {ticker:6s}  ${price:.2f}  stop ${stop:.2f}  TP1 ${tp1:.2f}  TP2 ${tp2:.2f}  score {score:.1f}")

    if rows:
        n = _append_rows(rows)
        if verbose:
            print(f"\n  → {n} signal(s) logged to {LOG_PATH}")
    elif verbose:
        print("  No PRIME or WATCH signals found.")

    return rows


# ── Settle ────────────────────────────────────────────────────────────────────

def _settle_ticker(row: dict) -> dict:
    """
    Replay 5-min bars for the signal's date and determine outcome.
    Rules (applied bar by bar, signal-time-forward):
      1. If Low touches stop first → STOPPED
      2. If High touches TP1 first → TP1_HIT
         Then continue walking — if High touches TP2 → TP2_HIT
      3. If neither hit by EOD → EXPIRED (outcome = last close)
    """
    ticker      = row["ticker"]
    signal_date = row["date"]
    entry       = float(row["entry_price"])
    stop        = float(row["stop_price"])
    tp1         = float(row["tp1_price"])
    tp2         = float(row["tp2_price"])
    signal_time = row.get("signal_time", "09:35:00")

    try:
        # Fetch the full day's 5-min bars
        start = pd.Timestamp(signal_date, tz="America/New_York")
        end   = start + timedelta(days=1)
        df = yf.Ticker(ticker).history(
            start=start.strftime("%Y-%m-%d"),
            end=end.strftime("%Y-%m-%d"),
            interval="5m",
            prepost=False,
        )
        if df.empty:
            return {**row, "status": "NO_DATA"}
        if df.index.tz is None:
            df.index = df.index.tz_localize("America/New_York")
        else:
            df.index = df.index.tz_convert("America/New_York")
    except Exception as e:
        return {**row, "status": f"ERROR:{e}"}

    # Filter to bars after signal time
    try:
        sig_dt = pd.Timestamp(f"{signal_date} {signal_time.replace(' ET','')}", tz="America/New_York")
    except Exception:
        sig_dt = start.replace(hour=9, minute=35)
    df = df[df.index >= sig_dt]

    if df.empty:
        return {**row, "status": "NO_DATA"}

    tp1_hit     = False
    tp2_hit     = False
    stop_hit    = False
    outcome_px  = None
    outcome_tm  = None
    bars_to_tp1 = None

    for i, (ts, bar) in enumerate(df.iterrows()):
        lo = float(bar["Low"])
        hi = float(bar["High"])
        cl = float(bar["Close"])

        if not tp1_hit:
            # Check stop first (assume stop triggers at open if gap-down)
            if lo <= stop:
                stop_hit    = True
                outcome_px  = stop
                outcome_tm  = str(ts)[:16]
                break
            if hi >= tp1:
                tp1_hit     = True
                bars_to_tp1 = i + 1
                outcome_px  = tp1
                outcome_tm  = str(ts)[:16]
        else:
            # Already past TP1 — check TP2
            if hi >= tp2:
                tp2_hit    = True
                outcome_px = tp2
                outcome_tm = str(ts)[:16]
                break

    # Expired — no target hit
    if outcome_px is None:
        last = df.iloc[-1]
        outcome_px = float(last["Close"])
        outcome_tm = str(df.index[-1])[:16]

    pnl_pct = round((outcome_px - entry) / entry * 100, 2)

    if stop_hit:
        status = "STOPPED"
    elif tp2_hit:
        status = "TP2_HIT"
    elif tp1_hit:
        status = "TP1_HIT"
    else:
        status = "EXPIRED"

    return {
        **row,
        "status":        status,
        "outcome_price": round(outcome_px, 2),
        "outcome_time":  outcome_tm,
        "pnl_pct":       pnl_pct,
        "tp1_hit":       tp1_hit,
        "tp2_hit":       tp2_hit,
        "stop_hit":      stop_hit,
        "bars_to_tp1":   bars_to_tp1 if bars_to_tp1 is not None else "",
    }


def settle(target_date: str = None, verbose: bool = True) -> int:
    """
    Settle all OPEN trades for target_date (default: today).
    Returns count of settled trades.
    """
    log         = _read_log()
    target_date = target_date or str(date.today())
    open_mask   = (log["status"] == "OPEN") & (log["date"] == target_date)
    open_rows   = log[open_mask]

    if open_rows.empty:
        if verbose:
            print(f"  No open trades to settle for {target_date}.")
        return 0

    if verbose:
        print(f"  Settling {len(open_rows)} open trade(s) for {target_date}…")

    settled = 0
    for idx, row in open_rows.iterrows():
        updated = _settle_ticker(row.to_dict())
        for col, val in updated.items():
            if col in log.columns:
                log.at[idx, col] = val
        status = updated.get("status", "?")
        pnl    = updated.get("pnl_pct", "?")
        if verbose:
            icon = "✅" if "TP" in str(status) else ("🛑" if status == "STOPPED" else "⏱")
            print(f"    {icon}  {row['ticker']:6s}  {status:12s}  PnL {pnl:+.2f}%" if isinstance(pnl, float) else f"    {icon}  {row['ticker']:6s}  {status}")
        settled += 1

    _write_log(log)
    if verbose:
        print(f"\n  → {settled} trade(s) settled.")
    return settled


# ── Stats ─────────────────────────────────────────────────────────────────────

def stats(verbose: bool = True) -> dict:
    """
    Compute running accuracy stats from all settled trades.
    Splits by verdict tier (PRIME vs WATCH) for comparison.
    """
    log = _read_log()
    settled = log[log["status"].isin(["TP1_HIT", "TP2_HIT", "STOPPED", "EXPIRED"])].copy()

    if settled.empty:
        if verbose:
            print("  No settled trades yet. Run --scan daily and --settle each EOD.")
        return {}

    settled["pnl_pct"] = pd.to_numeric(settled["pnl_pct"], errors="coerce")
    settled["entry_price"] = pd.to_numeric(settled["entry_price"], errors="coerce")
    settled["tp1_hit"]  = settled["tp1_hit"].map({"True": True, "False": False, True: True, False: False})
    settled["stop_hit"] = settled["stop_hit"].map({"True": True, "False": False, True: True, False: False})
    settled["tp2_hit"]  = settled["tp2_hit"].map({"True": True, "False": False, True: True, False: False})

    def _tier_stats(df: pd.DataFrame, label: str) -> dict:
        if df.empty:
            return {}
        n         = len(df)
        tp1_wins  = df["tp1_hit"].sum()
        tp2_wins  = df["tp2_hit"].sum()
        stops     = df["stop_hit"].sum()
        expired   = (df["status"] == "EXPIRED").sum()
        win_rate  = tp1_wins / n * 100 if n else 0
        avg_pnl   = df["pnl_pct"].mean()
        best      = df["pnl_pct"].max()
        worst     = df["pnl_pct"].min()
        # Profit factor: sum of winners / abs sum of losers
        winners   = df[df["pnl_pct"] > 0]["pnl_pct"].sum()
        losers    = df[df["pnl_pct"] < 0]["pnl_pct"].abs().sum()
        pf        = winners / losers if losers > 0 else float("inf")

        result = {
            "label": label, "n": n,
            "tp1_win_rate": round(win_rate, 1),
            "tp2_rate":     round(tp2_wins / n * 100, 1) if n else 0,
            "stop_rate":    round(stops / n * 100, 1) if n else 0,
            "expired_rate": round(expired / n * 100, 1) if n else 0,
            "avg_pnl":      round(avg_pnl, 2) if not np.isnan(avg_pnl) else 0,
            "best":         round(best, 2) if not np.isnan(best) else 0,
            "worst":        round(worst, 2) if not np.isnan(worst) else 0,
            "profit_factor": round(pf, 2) if pf != float("inf") else "∞",
        }

        if verbose:
            print(f"\n  {'─'*52}")
            print(f"  {label}  (n={n})")
            print(f"  {'─'*52}")
            print(f"  TP1 win rate    : {win_rate:.1f}%  ({int(tp1_wins)}/{n})")
            print(f"  TP2 rate        : {tp2_wins/n*100:.1f}%  (of total; subset of TP1)")
            print(f"  Stop rate       : {stops/n*100:.1f}%  ({int(stops)}/{n})")
            print(f"  Expired (no hit): {expired/n*100:.1f}%")
            print(f"  Avg PnL/trade   : {avg_pnl:+.2f}%")
            print(f"  Best / Worst    : {best:+.2f}% / {worst:+.2f}%")
            print(f"  Profit factor   : {result['profit_factor']}")
        return result

    out = {}
    if verbose:
        print(f"\n{'='*56}")
        print(f"  DAY TRADE FORWARD TEST — {str(date.today())}")
        print(f"  Total settled trades: {len(settled)}")
        print(f"  Date range: {settled['date'].min()} → {settled['date'].max()}")
        print(f"{'='*56}")

    prime = settled[settled["verdict"] == "PRIME DAY TRADE"]
    watch = settled[settled["verdict"] == "DAY TRADE WATCH"]
    out["prime"] = _tier_stats(prime, "PRIME DAY TRADE")
    out["watch"] = _tier_stats(watch, "DAY TRADE WATCH")
    out["all"]   = _tier_stats(settled, "ALL SIGNALS")

    if verbose and len(settled) >= 5:
        # Rolling 10-trade win rate (most recent)
        recent = settled.sort_values("date").tail(10)
        recent_wr = recent["tp1_hit"].sum() / len(recent) * 100
        print(f"\n  Last 10 trades win rate: {recent_wr:.0f}%")

        # By ticker breakdown
        print(f"\n  By ticker:")
        for tkr, grp in settled.groupby("ticker"):
            wr = grp["tp1_hit"].sum() / len(grp) * 100
            avg = grp["pnl_pct"].mean()
            print(f"    {tkr:6s}  n={len(grp):2d}  win={wr:.0f}%  avg {avg:+.2f}%")

        print(f"\n{'='*56}\n")

    return out


# ── CLI ───────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Day trade forward test logger")
    parser.add_argument("--scan",    action="store_true", help="Scan tickers and log signals")
    parser.add_argument("--settle",  action="store_true", help="Settle open trades for today")
    parser.add_argument("--stats",   action="store_true", help="Print performance summary")
    parser.add_argument("--date",    type=str, default=None, help="Target date for settle (YYYY-MM-DD)")
    parser.add_argument("--tickers", nargs="+", default=None, help="Override ticker list")
    args = parser.parse_args()

    if not any([args.scan, args.settle, args.stats]):
        parser.print_help()
        sys.exit(0)

    now_et = datetime.now(ET)
    print(f"\nDay Trade Forward Test  |  {now_et.strftime('%Y-%m-%d %H:%M ET')}")
    print("=" * 56)

    if args.scan:
        print("\n[SCAN] Running day trading scanner…\n")
        scan(tickers=args.tickers)

    if args.settle:
        print("\n[SETTLE] Settling open trades…\n")
        settle(target_date=args.date)

    if args.stats:
        print("\n[STATS] Performance summary…")
        stats()
