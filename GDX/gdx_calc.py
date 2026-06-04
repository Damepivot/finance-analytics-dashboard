#!/usr/bin/env python3
"""
GDX Quick Calculator
Enter gold, silver, and oil prices → get GDX fair value

Usage:
    python3 gdx_calc.py
    python3 gdx_calc.py 4514 76.53 93.85
"""

import sys, os, pickle, warnings
warnings.filterwarnings("ignore")
import pandas as pd
import yfinance as yf

DIR        = os.path.dirname(os.path.abspath(__file__))
MODEL_PATH = os.path.join(DIR, "gdx_model.pkl")

with open(MODEL_PATH, "rb") as f:
    m = pickle.load(f)

model      = m["full_model"]
sigma      = m["sigma_oos"]
last       = m["last_prices"]

# Get prior closes (fetch live so they stay current)
def get_prev(ticker, fallback):
    try:
        info = yf.Ticker(ticker).fast_info
        prev = getattr(info, "previous_close", None)
        if prev:
            return float(prev)
    except Exception:
        pass
    return fallback

gold_prev   = get_prev("GC=F",      last.get("GOLD",   4500))
silver_prev = get_prev("SI=F",      last.get("SILVER",   76))
oil_prev    = get_prev("CL=F",      last.get("OIL",      94))
dxy_prev    = get_prev("DX-Y.NYB",  last.get("DXY",      99))
vix_prev    = get_prev("^VIX",      last.get("VIX",      17))
gdx_prev    = get_prev("GDX",       last.get("GDX",      85))

# Fetch current premarket GDX price (1-min with pre/post hours)
def get_gdx_now(fallback):
    try:
        pm = yf.Ticker("GDX").history(period="1d", prepost=True, interval="1m")
        if not pm.empty:
            return float(pm["Close"].iloc[-1])
    except Exception:
        pass
    return fallback

gdx_now = get_gdx_now(gdx_prev)

# ── Input ─────────────────────────────────────────────────────────────────────
gdx_base = gdx_now   # use live premarket price as base; falls back to prior close

if len(sys.argv) == 4:
    gold_now, silver_now, oil_now = float(sys.argv[1]), float(sys.argv[2]), float(sys.argv[3])
else:
    gdx_label = f"${gdx_now:.2f} (live)" if gdx_now != gdx_prev else f"${gdx_prev:.2f} (prior close)"
    print(f"\n  Prior closes:  Gold ${gold_prev:.2f}  |  Silver ${silver_prev:.2f}  |  Oil ${oil_prev:.2f}")
    print(f"  GDX base:      {gdx_label}\n")
    gold_now   = float(input("  Gold price:   $"))
    silver_now = float(input("  Silver price: $"))
    oil_now    = float(input("  Oil price:    $"))

# ── Calculate ─────────────────────────────────────────────────────────────────
gold_ret   = (gold_now   - gold_prev)   / gold_prev
silver_ret = (silver_now - silver_prev) / silver_prev
oil_ret    = (oil_now    - oil_prev)    / oil_prev
dxy_ret    = 0.0    # neutral — user didn't provide
vix_ret    = 0.0    # neutral — user didn't provide

best_cols = m.get("best_cols", ["GOLD", "SILVER", "OIL", "DXY", "VIX"])
feat_map  = {"GOLD": gold_ret, "SILVER": silver_ret, "OIL": oil_ret,
             "DXY": dxy_ret, "VIX": vix_ret}

row  = [1.0] + [feat_map.get(c, 0.0) for c in best_cols]
X    = pd.DataFrame([row], columns=["const"] + best_cols)
pred = float(model.predict(X)[0])

fair_value = gdx_base * (1 + pred)
low        = fair_value - gdx_base * sigma
high       = fair_value + gdx_base * sigma

# ── Output ────────────────────────────────────────────────────────────────────
gdx_src = "live premarket" if gdx_base != gdx_prev else "prior close"
print(f"\n  Gold  {gold_now:>8.2f}  ({gold_ret*100:>+.2f}%)")
print(f"  Silver{silver_now:>8.2f}  ({silver_ret*100:>+.2f}%)")
print(f"  Oil   {oil_now:>8.2f}  ({oil_ret*100:>+.2f}%)")
print(f"\n  GDX base ({gdx_src}): ${gdx_base:.2f}")
print(f"  GDX fair value:  ${fair_value:.2f}")
print(f"  1σ range:        ${low:.2f} – ${high:.2f}")
print(f"  Predicted move:  {pred*100:>+.2f}% from ${gdx_base:.2f}\n")
