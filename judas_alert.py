#!/usr/bin/env python3
"""
Judas Swing alert scanner.
Run via cron every 5 min, 9:30–10:30 AM ET on weekdays.
Fires a macOS notification + sound when the signal scores >= 3 on any portfolio ticker.

Crontab entry (install with: crontab -e):
  */5 9-10 * * 1-5 cd /Users/damepivot/Desktop/Projects/Finance && python3 judas_alert.py >> /tmp/judas_alert.log 2>&1
"""

import sys
import os
import json
import subprocess
from datetime import datetime, time
import zoneinfo

sys.path.insert(0, os.path.dirname(__file__))

ET = zoneinfo.ZoneInfo("America/New_York")

def in_scan_window() -> bool:
    """Only run 9:28–10:35 AM ET on weekdays."""
    now = datetime.now(ET)
    if now.weekday() >= 5:
        return False
    t = now.time()
    return time(9, 28) <= t <= time(10, 35)

def notify(title: str, message: str, sound: bool = True):
    """macOS notification via osascript."""
    sound_part = 'sound name "Glass"' if sound else ""
    script = f'display notification "{message}" with title "{title}" {sound_part}'
    subprocess.run(["osascript", "-e", script], check=False)

def load_tickers() -> list:
    cfg_path = os.path.join(os.path.dirname(__file__), "dashboard", "stocks_config.json")
    with open(cfg_path) as f:
        return json.load(f).get("active_tickers", [])

def scan():
    from OPTIONS_MODEL.signals.daytrading import analyze_judas_swing

    tickers = load_tickers()
    fired = []

    for ticker in tickers:
        try:
            js = analyze_judas_swing(ticker)
            score = js.get("score", 0)
            if score >= 3:
                swept_depth = js.get("sweep_depth_pct", 0)
                pm_low = js.get("pm_low")
                fired.append((ticker, score, swept_depth, pm_low, js.get("note", "")))
                print(f"[{datetime.now(ET).strftime('%H:%M')}] JUDAS SWING {ticker} score={score} sweep={swept_depth:.2f}% pm_low={pm_low}")
        except Exception as e:
            print(f"[{ticker}] error: {e}")

    if fired:
        if len(fired) == 1:
            ticker, score, depth, pm_low, note = fired[0]
            title = f"Judas Swing — {ticker}"
            msg = f"Swept PM low {depth:.2f}% → recovered. Score {score}/5. PM low: ${pm_low}"
        else:
            names = ", ".join(t for t, *_ in fired)
            title = f"Judas Swing — {len(fired)} tickers"
            msg = names
        notify(title, msg)
    else:
        print(f"[{datetime.now(ET).strftime('%H:%M')}] No Judas Swing signals")

if __name__ == "__main__":
    if not in_scan_window():
        print(f"Outside scan window ({datetime.now(ET).strftime('%H:%M')} ET) — exiting")
        sys.exit(0)
    scan()
