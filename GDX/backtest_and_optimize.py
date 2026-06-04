#!/usr/bin/env python3
"""
GDX Model Backtest & Optimization
- Walk-forward cross-validation on 5 model variants
- Adds DXY (Dollar Index) and VIX to feature set
- Calibrates signal thresholds from hit-rate data
- Saves best model to gdx_model.pkl
- Updates premarket_signal.py signal thresholds

Run: python3 backtest_and_optimize.py
"""

import pickle, os, warnings
from datetime import datetime, timedelta

warnings.filterwarnings("ignore")
import numpy as np
import pandas as pd
import yfinance as yf
import statsmodels.api as sm
from sklearn.linear_model import Ridge, LinearRegression
from sklearn.preprocessing import StandardScaler
from sklearn.metrics import r2_score, mean_absolute_error

DIR = os.path.dirname(os.path.abspath(__file__))

# ─────────────────────────────────────────────────────────────────────────────
# 1. DATA
# ─────────────────────────────────────────────────────────────────────────────
TICKERS = {
    "GDX":    "GDX",
    "GOLD":   "GC=F",
    "SILVER": "SI=F",
    "OIL":    "CL=F",
    "DXY":    "DX-Y.NYB",   # Dollar Index — inverse gold driver
    "VIX":    "^VIX",        # Fear gauge — affects gold flight-to-safety bid
}

end   = datetime.today()
start = end - timedelta(days=365 * 2 + 30)   # extra buffer

print(f"\n{'='*64}")
print(f"  GDX BACKTEST & OPTIMIZATION")
print(f"  {datetime.today().strftime('%Y-%m-%d %H:%M')}  |  2-year lookback")
print(f"{'='*64}\n")

print("  Downloading data...")
raw = {}
for name, ticker in TICKERS.items():
    try:
        df = yf.download(ticker, start=start, end=end,
                         auto_adjust=True, progress=False)
        if df.empty:
            print(f"    {name} ({ticker}): NO DATA — skipping")
            continue
        raw[name] = df["Close"].squeeze()
        print(f"    {name:6s} ({ticker:10s}): {len(df):4d}d  "
              f"latest=${float(raw[name].iloc[-1]):.2f}")
    except Exception as e:
        print(f"    {name} ({ticker}): ERROR — {e}")

prices = pd.DataFrame(raw).dropna()
n = len(prices)
print(f"\n  Clean dataset: {n} days\n")

# ─────────────────────────────────────────────────────────────────────────────
# 2. FEATURE ENGINEERING
# ─────────────────────────────────────────────────────────────────────────────
ret = prices.pct_change().dropna()

# Core features
feat = pd.DataFrame(index=ret.index)
feat["GOLD"]   = ret["GOLD"]
feat["SILVER"] = ret["SILVER"]
feat["OIL"]    = ret["OIL"]
feat["DXY"]    = ret["DXY"] if "DXY" in ret.columns else 0
feat["VIX"]    = ret["VIX"] if "VIX" in ret.columns else 0

# Derived features
feat["GS_RATIO"] = ret["GOLD"] - ret["SILVER"]   # gold-silver spread
feat["GOLD_LAG1"] = ret["GOLD"].shift(1)          # previous day gold move (mean reversion)
feat["GDX_LAG1"]  = ret["GDX"].shift(1)           # previous day GDX move

feat = feat.dropna()
y = ret["GDX"].reindex(feat.index)

print(f"  Features available: {list(feat.columns)}")
print(f"  Modeling dataset:   {len(feat)} days\n")

# ─────────────────────────────────────────────────────────────────────────────
# 3. MODEL DEFINITIONS
# ─────────────────────────────────────────────────────────────────────────────
MODELS = {
    "A: Gold only":              ["GOLD"],
    "B: Gold + Silver":          ["GOLD", "SILVER"],
    "C: Gold + Silver + Oil":    ["GOLD", "SILVER", "OIL"],
    "D: Gold + Silver + DXY":    ["GOLD", "SILVER", "DXY"],
    "E: Full (G+S+Oil+DXY+VIX)": ["GOLD", "SILVER", "OIL", "DXY", "VIX"],
}

# ─────────────────────────────────────────────────────────────────────────────
# 4. WALK-FORWARD CROSS-VALIDATION
# ─────────────────────────────────────────────────────────────────────────────
def walk_forward_cv(X, y, n_splits=5, min_train=120):
    """
    Expanding-window walk-forward validation.
    Train grows each fold; test is the next out-of-sample block.
    Returns predictions aligned with y index.
    """
    n = len(X)
    block = (n - min_train) // n_splits
    preds = pd.Series(index=y.index, dtype=float)

    for fold in range(n_splits):
        train_end = min_train + fold * block
        test_end  = min(train_end + block, n)
        if train_end >= n:
            break

        X_tr, y_tr = X.iloc[:train_end], y.iloc[:train_end]
        X_te       = X.iloc[train_end:test_end]

        X_tr_c = sm.add_constant(X_tr, has_constant="add")
        X_te_c = sm.add_constant(X_te, has_constant="add")

        mdl = sm.OLS(y_tr, X_tr_c).fit()
        preds.iloc[train_end:test_end] = mdl.predict(X_te_c).values

    return preds.dropna()

print(f"{'='*64}")
print(f"  WALK-FORWARD CROSS-VALIDATION (5-fold, expanding window)")
print(f"{'='*64}")
print(f"  {'Model':<35} {'OOS R²':>7} {'MAE':>7} {'Dir%':>6} {'IS R²':>7}")
print(f"  {'-'*64}")

cv_results = {}
for mname, cols in MODELS.items():
    if not all(c in feat.columns for c in cols):
        print(f"  {mname:<35} SKIP (missing features)")
        continue

    X = feat[cols]

    # Out-of-sample via walk-forward
    oos_preds = walk_forward_cv(X, y)
    oos_y     = y.reindex(oos_preds.index)

    oos_r2  = r2_score(oos_y, oos_preds)
    oos_mae = mean_absolute_error(oos_y, oos_preds) * 100   # in %
    dir_acc = (np.sign(oos_preds) == np.sign(oos_y)).mean() * 100

    # In-sample (full)
    X_c   = sm.add_constant(X, has_constant="add")
    is_r2 = sm.OLS(y, X_c).fit().rsquared

    cv_results[mname] = {
        "cols": cols, "oos_r2": oos_r2, "oos_mae": oos_mae,
        "dir_acc": dir_acc, "is_r2": is_r2,
        "oos_preds": oos_preds, "oos_y": oos_y,
    }
    print(f"  {mname:<35} {oos_r2:>7.3f} {oos_mae:>6.3f}% {dir_acc:>5.1f}% {is_r2:>7.3f}")

# ─────────────────────────────────────────────────────────────────────────────
# 5. SELECT BEST MODEL
# ─────────────────────────────────────────────────────────────────────────────
best_name = max(cv_results, key=lambda k: cv_results[k]["oos_r2"])
best      = cv_results[best_name]
print(f"\n  ✅ Best model: {best_name}  (OOS R²={best['oos_r2']:.3f})")

best_cols = best["cols"]
X_best    = feat[best_cols]
X_best_c  = sm.add_constant(X_best, has_constant="add")
final_model = sm.OLS(y, X_best_c).fit()

print(f"\n  Final model coefficients:")
for name, coef, pval in zip(final_model.params.index,
                             final_model.params, final_model.pvalues):
    sig = "***" if pval < 0.001 else "**" if pval < 0.01 else "*" if pval < 0.05 else ""
    print(f"    {name:8s}: {coef:+.4f}  p={pval:.4f} {sig}")

# ─────────────────────────────────────────────────────────────────────────────
# 6. SIGNAL CALIBRATION
# ─────────────────────────────────────────────────────────────────────────────
print(f"\n{'='*64}")
print(f"  SIGNAL THRESHOLD CALIBRATION")
print(f"{'='*64}")
print(f"  (Based on {len(best['oos_preds'])} out-of-sample days)\n")

oos_preds = best["oos_preds"]
oos_y     = best["oos_y"]
sigma_oos = (oos_y - oos_preds).std()

print(f"  OOS residual σ = {sigma_oos*100:.3f}%/day")
print(f"\n  {'Threshold':>10} {'N signals':>10} {'Hit rate':>9} {'Avg return':>10} {'Avg edge':>10}")
print(f"  {'-'*55}")

thresholds = np.arange(0.25, 2.1, 0.25)
calib = {}

for thresh_sigma in thresholds:
    thresh = thresh_sigma * sigma_oos

    # BUY signals: actual > pred + thresh (GDX fell more than model predicted)
    # i.e. we expect reversion UP → long GDX
    buy_mask  = oos_preds - oos_y > thresh   # GDX underperformed model → long
    sell_mask = oos_y - oos_preds > thresh   # GDX overperformed model → short

    n_sig = buy_mask.sum() + sell_mask.sum()
    if n_sig == 0:
        continue

    # Hit rate: long when GDX underperformed, expect next-day mean reversion
    # Actually: we're trading same-day; predict % change direction
    # Buy signal: our model predicts higher than current → GDX should rally
    buy_hit  = (oos_y[buy_mask] > 0).mean() if buy_mask.sum() > 0 else np.nan
    sell_hit = (oos_y[sell_mask] < 0).mean() if sell_mask.sum() > 0 else np.nan

    hit_rate = np.nanmean([buy_hit, sell_hit])

    # Average return when signal fires
    buy_ret  = oos_y[buy_mask].mean() if buy_mask.sum() > 0 else 0
    sell_ret = -oos_y[sell_mask].mean() if sell_mask.sum() > 0 else 0
    avg_ret  = (buy_ret * buy_mask.sum() + sell_ret * sell_mask.sum()) / max(n_sig, 1)

    # Edge vs random (random baseline = avg |y| directional)
    baseline = abs(oos_y).mean()
    edge = avg_ret - baseline

    calib[thresh_sigma] = {"thresh": thresh, "n": n_sig, "hit": hit_rate,
                           "avg_ret": avg_ret, "edge": edge}

    flag = " ←" if 0.45 <= thresh_sigma <= 0.75 else ""
    print(f"  {thresh_sigma:>8.2f}σ {n_sig:>10d} {hit_rate:>9.1%} {avg_ret*100:>10.3f}% {edge*100:>10.3f}%{flag}")

# Optimal threshold: highest hit rate with n >= 20
valid = {k: v for k, v in calib.items() if v["n"] >= 20}
optimal_sigma = max(valid, key=lambda k: valid[k]["hit"]) if valid else 0.5

print(f"\n  ✅ Optimal threshold: {optimal_sigma:.2f}σ  "
      f"(hit={valid[optimal_sigma]['hit']:.1%}, n={valid[optimal_sigma]['n']})")

# ─────────────────────────────────────────────────────────────────────────────
# 7. DIRECTIONAL ACCURACY DEEP-DIVE
# ─────────────────────────────────────────────────────────────────────────────
print(f"\n{'='*64}")
print(f"  DIRECTIONAL ACCURACY BY GOLD MOVE SIZE")
print(f"{'='*64}")
print(f"  {'Gold move':>12} {'N':>5} {'Dir acc':>8} {'Avg GDX ret':>12}")
print(f"  {'-'*42}")

gold_oos  = feat["GOLD"].reindex(oos_preds.index)
bins      = [0.000, 0.003, 0.006, 0.010, 0.020, 1.0]
bin_labels= ["<0.3%", "0.3–0.6%", "0.6–1%", "1–2%", ">2%"]

for i, label in enumerate(bin_labels):
    mask = (abs(gold_oos) >= bins[i]) & (abs(gold_oos) < bins[i+1])
    if mask.sum() == 0:
        continue
    dacc = (np.sign(oos_preds[mask]) == np.sign(oos_y[mask])).mean()
    avg  = oos_y[mask].mean()
    print(f"  {label:>12} {mask.sum():>5d} {dacc:>8.1%} {avg*100:>12.3f}%")

# ─────────────────────────────────────────────────────────────────────────────
# 8. SAVE OPTIMIZED MODEL
# ─────────────────────────────────────────────────────────────────────────────
betas = {}
for col in best_cols:
    if col in feat.columns and col in final_model.params:
        cov = y.cov(feat[col])
        var = feat[col].var()
        betas[col] = cov / var

corr = ret[["GDX", "GOLD", "SILVER", "OIL"]].corr()

payload = {
    "type":            "statsmodels",
    "full_model":      final_model,
    "gold_model":      sm.OLS(y, sm.add_constant(feat[["GOLD"]], has_constant="add")).fit(),
    "best_model_name": best_name,
    "best_cols":       best_cols,
    "sigma_full":      final_model.mse_resid ** 0.5,
    "sigma_gold":      sm.OLS(y, sm.add_constant(feat[["GOLD"]], has_constant="add")).fit().mse_resid ** 0.5,
    "sigma_oos":       sigma_oos,
    "optimal_threshold_sigma": optimal_sigma,
    "calibration":     calib,
    "correlation":     corr,
    "betas":           betas,
    "oos_r2":          best["oos_r2"],
    "oos_mae_pct":     best["oos_mae"],
    "oos_dir_acc":     best["dir_acc"],
    "is_r2":           best["is_r2"],
    "last_prices":     prices.iloc[-1].to_dict(),
    "n_days":          len(prices),
    "built_on":        datetime.today().strftime("%Y-%m-%d"),
    "contracts": {
        "GOLD":   "MGCM26 (Micro Gold June 2026)",
        "SILVER": "SILN26 (Micro Silver July 2026)",
        "OIL":    "MCLN26 (Micro WTI Crude July 2026)",
        "DXY":    "DX-Y.NYB (US Dollar Index)",
        "VIX":    "^VIX (CBOE Volatility Index)",
    },
}

model_path = os.path.join(DIR, "gdx_model.pkl")
with open(model_path, "wb") as f:
    pickle.dump(payload, f)

# ─────────────────────────────────────────────────────────────────────────────
# 9. SUMMARY
# ─────────────────────────────────────────────────────────────────────────────
print(f"\n{'='*64}")
print(f"  FINAL MODEL SUMMARY")
print(f"{'='*64}")
print(f"  Model:            {best_name}")
print(f"  Features:         {best_cols}")
print(f"  In-sample R²:     {best['is_r2']:.3f}")
print(f"  Out-of-sample R²: {best['oos_r2']:.3f}  ← realistic performance")
print(f"  OOS MAE:          {best['oos_mae']:.3f}%/day")
print(f"  Dir. accuracy:    {best['dir_acc']:.1f}%  (random baseline = 50%)")
print(f"  Signal threshold: {optimal_sigma:.2f}σ = "
      f"{calib[optimal_sigma]['thresh']*100:.3f}%  "
      f"(hit rate {calib[optimal_sigma]['hit']:.1%})")
print(f"  OOS residual σ:   {sigma_oos*100:.3f}%/day")
print(f"\n  ✅ Optimized model saved → {model_path}")
print()
