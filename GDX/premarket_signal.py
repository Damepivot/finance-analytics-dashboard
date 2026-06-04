#!/usr/bin/env python3
"""
GDX Premarket Signal Generator — Optimized v2
Fetches live: MGCM26 (Gold), SILN26 (Silver), MCLN26 (Crude), DXY, VIX, GDX
Outputs directional signal + fair-value estimate with calibrated confidence.

Usage:
    python3 premarket_signal.py              # fully automatic
    python3 premarket_signal.py --verbose    # show all raw data

Signal logic (from backtest):
  - Directional accuracy when gold moves >1%:  86–98%
  - Directional accuracy when gold moves >0.6%: 78%
  - Directional accuracy when gold <0.3%:        ~59% (no trade)
  - DXY and VIX add meaningful signal beyond gold alone
"""

import argparse, pickle, sys, os, warnings
from datetime import datetime

warnings.filterwarnings("ignore")
import pandas as pd
import numpy as np
import yfinance as yf

DIR        = os.path.dirname(os.path.abspath(__file__))
MODEL_PATH = os.path.join(DIR, "gdx_model.pkl")

# ── Confidence table from backtest (gold move size → directional accuracy) ────
GOLD_CONFIDENCE = [
    (0.020, 0.983, "VERY HIGH"),
    (0.010, 0.864, "HIGH"),
    (0.006, 0.780, "MODERATE"),
    (0.003, 0.662, "LOW"),
    (0.000, 0.595, "WEAK — consider skipping"),
]

def gold_confidence(gold_abs_pct):
    for threshold, acc, label in GOLD_CONFIDENCE:
        if gold_abs_pct / 100 >= threshold:
            return acc, label
    return 0.595, "WEAK"

# ── Live price fetcher ────────────────────────────────────────────────────────
def get_price_and_change(primary_ticker, fallback_ticker, label):
    """Returns (current_price, prior_close, pct_change_decimal) using live data."""
    for ticker in [primary_ticker, fallback_ticker]:
        if ticker is None:
            continue
        try:
            t    = yf.Ticker(ticker)
            info = t.fast_info
            cur  = getattr(info, "last_price", None)
            prev = getattr(info, "previous_close", None)

            if cur is None or prev is None:
                hist  = yf.download(ticker, period="5d", interval="1d",
                                    auto_adjust=True, progress=False)
                if hist.empty:
                    continue
                closes = hist["Close"].squeeze().dropna()
                if len(closes) < 2:
                    continue
                prev = float(closes.iloc[-2])
                cur  = float(closes.iloc[-1])

            cur, prev = float(cur), float(prev)
            return cur, prev, (cur - prev) / prev
        except Exception:
            continue
    return None, None, None


def get_gdx_full(prior_close_fallback=None):
    """Returns (current, prior_close, pct_change) for GDX including premarket."""
    try:
        t    = yf.Ticker("GDX")
        info = t.fast_info
        cur  = getattr(info, "last_price", None)
        prev = getattr(info, "previous_close", None)

        # Try 1-min with pre/post hours for true premarket price
        pm = t.history(period="1d", prepost=True, interval="1m")
        if not pm.empty:
            cur = float(pm["Close"].iloc[-1])

        if cur and prev:
            cur, prev = float(cur), float(prev)
            return cur, prev, (cur - prev) / prev

        # fallback
        hist   = yf.download("GDX", period="3d", auto_adjust=True, progress=False)
        closes = hist["Close"].squeeze().dropna()
        prev   = float(closes.iloc[-2])
        cur    = float(closes.iloc[-1])
        return cur, prev, (cur - prev) / prev

    except Exception as e:
        return None, prior_close_fallback, None


# ── Load model ────────────────────────────────────────────────────────────────
if not os.path.exists(MODEL_PATH):
    print("ERROR: Model not found. Run build_correlation_model.py first.")
    sys.exit(1)

with open(MODEL_PATH, "rb") as f:
    m = pickle.load(f)

final_model = m["full_model"]
best_cols   = m.get("best_cols", ["GOLD", "SILVER", "OIL", "DXY", "VIX"])
sigma_oos   = m.get("sigma_oos", m.get("sigma_full", 0.016))
corr        = m["correlation"]
betas       = m["betas"]
gdx_prev_model = m["last_prices"].get("GDX", None)

# ── Parse args ────────────────────────────────────────────────────────────────
parser = argparse.ArgumentParser()
parser.add_argument("--verbose", action="store_true")
args = parser.parse_args()

ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
print(f"\n{'='*64}")
print(f"  GDX PREMARKET SIGNAL  |  {ts}")
print(f"  Model: {m.get('built_on','?')} ({m.get('n_days','?')}d)  "
      f"|  OOS R²={m.get('oos_r2', '?')}  "
      f"|  Dir acc={m.get('oos_dir_acc', '?'):.1f}%")
print(f"{'='*64}\n")

# ── Fetch live data ───────────────────────────────────────────────────────────
print("  Fetching live prices...\n")

INPUTS = {
    "GOLD":   ("MGCM26.CMX", "GC=F",      "MGCM26 (Micro Gold Jun 26)"),
    "SILVER": ("SILN26.CMX", "SI=F",      "SILN26 (Micro Silver Jul 26)"),
    "OIL":    ("MCLN26.NYM", "CL=F",      "MCLN26 (Micro Crude Jul 26)"),
    "DXY":    ("DX-Y.NYB",   None,        "DXY (US Dollar Index)"),
    "VIX":    ("^VIX",       None,        "VIX (CBOE Volatility)"),
}

live = {}
for key, (primary, fallback, label) in INPUTS.items():
    if key not in best_cols:
        continue
    cur, prev, pct = get_price_and_change(primary, fallback, label)
    live[key] = {"label": label, "cur": cur, "prev": prev, "pct": pct}

gdx_cur, gdx_prev, gdx_pct = get_gdx_full(gdx_prev_model)
gdx_prev = gdx_prev or gdx_prev_model

# ── Print input table ─────────────────────────────────────────────────────────
print(f"  {'ASSET':<30} {'PREV':>8} {'NOW':>8} {'%CHG':>7}")
print(f"  {'-'*57}")
for key, d in live.items():
    if d["cur"] is None:
        print(f"  {d['label']:<30}   N/A      N/A      N/A")
        continue
    print(f"  {d['label']:<30} ${d['prev']:>7.2f} ${d['cur']:>7.2f} {d['pct']*100:>+6.2f}%")

gdx_pre_str = f"${gdx_cur:>7.2f}" if gdx_cur else "  N/A  "
gdx_pct_str = f"{gdx_pct*100:>+6.2f}%" if gdx_pct else "  N/A "
print(f"  {'GDX (VanEck Gold Miners ETF)':<30} ${gdx_prev:>7.2f} {gdx_pre_str} {gdx_pct_str}")

# ── Build input vector ────────────────────────────────────────────────────────
feature_vals = {}
for key in best_cols:
    if key in live and live[key]["pct"] is not None:
        feature_vals[key] = live[key]["pct"]
    else:
        feature_vals[key] = 0.0   # neutral if data unavailable
        if args.verbose:
            print(f"  [verbose] {key} defaulted to 0 (no live data)")

# ── Predict ───────────────────────────────────────────────────────────────────
row    = [1.0] + [feature_vals[c] for c in best_cols]
cols   = ["const"] + best_cols
X_pred = pd.DataFrame([row], columns=cols)

try:
    pred_ret   = float(final_model.predict(X_pred)[0])
except Exception:
    # Fallback: beta-weighted
    pred_ret = sum(betas.get(k, 0) * feature_vals.get(k, 0) for k in best_cols)

pred_price = gdx_prev * (1 + pred_ret)
sigma_price = gdx_prev * sigma_oos

# Gold move size → confidence
gold_abs_pct = abs(feature_vals.get("GOLD", 0) * 100)
conf_acc, conf_label = gold_confidence(gold_abs_pct)

# ── Signal direction ──────────────────────────────────────────────────────────
# Primary: what does the model predict GDX will do today?
PRED_THRESHOLD = 0.003   # only generate directional signal if predicted move > 0.3%

if pred_ret > PRED_THRESHOLD:
    direction = "LONG"
    dir_emoji = "🟢"
    dir_str   = f"UP {pred_ret*100:+.2f}%"
elif pred_ret < -PRED_THRESHOLD:
    direction = "SHORT"
    dir_emoji = "🔴"
    dir_str   = f"DOWN {pred_ret*100:+.2f}%"
else:
    direction = "NEUTRAL"
    dir_emoji = "⚪"
    dir_str   = f"FLAT ({pred_ret*100:+.2f}%)"

# Secondary: is GDX mispriced vs model fair value? (divergence check)
divergence     = None
divergence_str = ""
if gdx_cur and gdx_pct is not None:
    gdx_implied_change = gdx_pct   # what GDX has already done
    divergence = pred_ret - gdx_implied_change   # what model thinks should still happen
    div_pct    = divergence * 100
    if divergence > sigma_oos:
        divergence_str = f"⬆  GDX lagging model by {div_pct:+.2f}% — may catch up"
    elif divergence < -sigma_oos:
        divergence_str = f"⬇  GDX running {abs(div_pct):.2f}% ahead of model — may fade"
    else:
        divergence_str = f"✓  GDX and model in sync (gap: {div_pct:+.2f}%)"

# ── Output ────────────────────────────────────────────────────────────────────
print(f"\n{'='*64}")
print(f"  PREDICTION")
print(f"{'='*64}")
for key in best_cols:
    b = betas.get(key, final_model.params.get(key, 0))
    contrib = feature_vals.get(key, 0) * b * 100
    val_pct = feature_vals.get(key, 0) * 100
    print(f"  {key:8s} ({val_pct:+.3f}%)  ×  β{b:+.3f}   =  {contrib:+.4f}%")

print(f"  {'─'*50}")
print(f"  Intercept                            +{final_model.params.get('const', 0)*100:.4f}%")
print(f"  {'─'*50}")
print(f"  Predicted GDX Δ:    {pred_ret*100:>+.3f}%")
print(f"  Model fair value:   ${pred_price:.2f}")
print(f"  1σ band:            ${pred_price - sigma_price:.2f} – ${pred_price + sigma_price:.2f}")

print(f"\n{'='*64}")
print(f"  SIGNAL")
print(f"{'='*64}")
print(f"  {dir_emoji}  Direction: {direction}  ({dir_str})")
print(f"  Confidence:  {conf_label}  ({conf_acc:.1%} historical dir. accuracy)")
print(f"               based on gold move of {gold_abs_pct:.2f}%")
if divergence_str:
    print(f"  GDX check:   {divergence_str}")

print(f"\n{'='*64}")
print(f"  CONTEXT")
print(f"{'='*64}")
print(f"  GDX prior close:   ${gdx_prev:.2f}")
if gdx_cur:
    print(f"  GDX current:       ${gdx_cur:.2f}  ({gdx_pct*100:+.2f}% from close)")
print(f"  GDX fair value:    ${pred_price:.2f}")
print(f"  1σ daily range:    ${gdx_prev*(1-sigma_oos):.2f} – ${gdx_prev*(1+sigma_oos):.2f}")
print(f"\n  Correlations (2yr):  GDX-Gold {corr.loc['GDX','GOLD']:+.3f}  "
      f"GDX-Silver {corr.loc['GDX','SILVER']:+.3f}  GDX-Oil {corr.loc['GDX','OIL']:+.3f}")
print(f"\n  ── Historical Accuracy by Gold Move Size (backtest) ──────")
for threshold, acc, label in GOLD_CONFIDENCE:
    bar = "█" * int(acc * 20)
    print(f"  Gold >{threshold*100:.1f}%:  {acc:.1%}  {bar}  [{label}]")

if args.verbose:
    print(f"\n  [verbose] best_cols: {best_cols}")
    print(f"  [verbose] feature_vals: { {k: f'{v*100:+.3f}%' for k, v in feature_vals.items()} }")
    print(f"  [verbose] sigma_oos: {sigma_oos*100:.3f}%/day")

print()
