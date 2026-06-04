#!/usr/bin/env python3
"""
GDX Correlation & Regression Model Builder
Analyzes GDX vs Micro Gold (MGCM26), Micro Silver (SILN26), Micro Crude Oil (MCLN26)
Uses continuous futures (GC=F, SI=F, CL=F) as historical proxies.

Run once to build and save the model:
    python3 build_correlation_model.py
"""

import pandas as pd
import numpy as np
import yfinance as yf
import pickle
import os
from datetime import datetime, timedelta

try:
    import statsmodels.api as sm
    HAS_STATSMODELS = True
except ImportError:
    HAS_STATSMODELS = False
    print("WARNING: statsmodels not installed. Using sklearn instead. pip3 install statsmodels")
    from sklearn.linear_model import LinearRegression

# ── Config ────────────────────────────────────────────────────────────────────
TICKERS = {
    "GDX":    "GDX",    # VanEck Gold Miners ETF — target variable
    "GOLD":   "GC=F",   # Gold Futures (continuous) — proxy for MGCM26
    "SILVER": "SI=F",   # Silver Futures (continuous) — proxy for SILN26
    "OIL":    "CL=F",   # WTI Crude Oil (continuous) — proxy for MCLN26
}

LOOKBACK_YEARS = 2
DIR = os.path.dirname(os.path.abspath(__file__))
MODEL_PATH = os.path.join(DIR, "gdx_model.pkl")
RESULTS_PATH = os.path.join(DIR, "model_results.txt")


# ── Download Data ─────────────────────────────────────────────────────────────
end = datetime.today()
start = end - timedelta(days=365 * LOOKBACK_YEARS)

print(f"\n{'='*60}")
print(f"  GDX Correlation Model Builder")
print(f"  Data range: {start.date()} → {end.date()}")
print(f"{'='*60}\n")

raw = {}
for name, ticker in TICKERS.items():
    df = yf.download(ticker, start=start, end=end, auto_adjust=True, progress=False)
    if df.empty:
        print(f"  WARNING: No data for {ticker}")
        continue
    raw[name] = df["Close"].squeeze()
    print(f"  {name:6s} ({ticker:6s}): {len(df):4d} trading days | "
          f"latest ${float(raw[name].iloc[-1]):.2f}")

prices = pd.DataFrame(raw).dropna()
print(f"\n  Clean dataset: {len(prices)} overlapping days\n")

if len(prices) < 100:
    raise RuntimeError("Insufficient data — check your internet connection or tickers.")

# ── Daily Returns ─────────────────────────────────────────────────────────────
returns = prices.pct_change().dropna()

# ── Correlation Matrix ────────────────────────────────────────────────────────
corr = returns.corr()

print("=" * 60)
print("  CORRELATION MATRIX (Daily Returns)")
print("=" * 60)
print(corr.round(3).to_string())

print(f"\n{'='*60}")
print("  GDX CORRELATIONS")
print(f"{'='*60}")
labels = {"GOLD": "MGCM26 proxy", "SILVER": "SILN26 proxy", "OIL": "MCLN26 proxy"}
for col in ["GOLD", "SILVER", "OIL"]:
    r = corr.loc["GDX", col]
    strength = "Strong" if abs(r) > 0.6 else "Moderate" if abs(r) > 0.3 else "Weak"
    print(f"  GDX vs {col:6s} ({labels[col]}):  r = {r:+.3f}  [{strength}]")

# ── Beta (Leverage Factor) ────────────────────────────────────────────────────
print(f"\n{'='*60}")
print("  LEVERAGE / BETA (GDX vs each futures)")
print(f"{'='*60}")
betas = {}
for col in ["GOLD", "SILVER", "OIL"]:
    cov = returns["GDX"].cov(returns[col])
    var = returns[col].var()
    beta = cov / var
    betas[col] = beta
    print(f"  GDX vs {col:6s}: β = {beta:+.3f}x  "
          f"(futures +1%  →  GDX est. {beta:+.2f}%)")

# ── Regression: GDX = f(Gold, Silver, Oil) ───────────────────────────────────
X_cols = ["GOLD", "SILVER", "OIL"]
X = returns[X_cols]
y = returns["GDX"]

results_text = []
results_text.append(f"GDX Correlation Model\nBuilt: {datetime.today()}\nDays: {len(prices)}\n")
results_text.append("CORRELATION:\n" + corr.round(4).to_string())

if HAS_STATSMODELS:
    # Full model
    X_sm = sm.add_constant(X)
    full_model = sm.OLS(y, X_sm).fit()

    # Gold-only model
    gold_model = sm.OLS(y, sm.add_constant(returns[["GOLD"]])).fit()

    # Gold + Silver model
    gs_model = sm.OLS(y, sm.add_constant(returns[["GOLD", "SILVER"]])).fit()

    print(f"\n{'='*60}")
    print("  REGRESSION RESULTS")
    print(f"{'='*60}")

    print(f"\n  Model 1: GDX ~ Gold only")
    print(f"    R²={gold_model.rsquared:.3f}  |  Gold β={gold_model.params['GOLD']:.3f}  "
          f"|  σ={gold_model.mse_resid**0.5*100:.2f}%/day")

    print(f"\n  Model 2: GDX ~ Gold + Silver")
    print(f"    R²={gs_model.rsquared:.3f}  |  Gold β={gs_model.params['GOLD']:.3f}  "
          f"|  Silver β={gs_model.params['SILVER']:.3f}  |  σ={gs_model.mse_resid**0.5*100:.2f}%/day")

    print(f"\n  Model 3: GDX ~ Gold + Silver + Oil  [full model]")
    print(f"    R²={full_model.rsquared:.3f}  |  σ={full_model.mse_resid**0.5*100:.2f}%/day")
    print(f"    Coefficients:")
    for name, coef, pval in zip(full_model.params.index, full_model.params, full_model.pvalues):
        sig = "***" if pval < 0.001 else "**" if pval < 0.01 else "*" if pval < 0.05 else "  "
        print(f"      {name:8s}: {coef:+.4f}  p={pval:.4f} {sig}")

    results_text.append("\n\nFULL MODEL:\n" + full_model.summary().as_text())
    results_text.append("\n\nGOLD MODEL:\n" + gold_model.summary().as_text())
    results_text.append("\n\nGOLD+SILVER MODEL:\n" + gs_model.summary().as_text())

    model_payload = {
        "type": "statsmodels",
        "full_model": full_model,
        "gold_model": gold_model,
        "gs_model": gs_model,
        "sigma_full": full_model.mse_resid ** 0.5,
        "sigma_gold": gold_model.mse_resid ** 0.5,
    }

else:
    from sklearn.linear_model import LinearRegression
    from sklearn.metrics import r2_score

    full_reg = LinearRegression().fit(X, y)
    gold_reg = LinearRegression().fit(returns[["GOLD"]], y)

    r2_full = r2_score(y, full_reg.predict(X))
    r2_gold = r2_score(y, gold_reg.predict(returns[["GOLD"]]))

    residuals = y - full_reg.predict(X)
    sigma_full = residuals.std()
    sigma_gold = (y - gold_reg.predict(returns[["GOLD"]])).std()

    print(f"\n  Model 1 (Gold only):         R²={r2_gold:.3f}  |  Gold β={gold_reg.coef_[0]:.3f}")
    print(f"  Model 2 (Gold+Silver+Oil):   R²={r2_full:.3f}")
    print(f"  Full coefs: const={full_reg.intercept_:.5f} | "
          + " | ".join(f"{c}={v:.4f}" for c, v in zip(X_cols, full_reg.coef_)))

    model_payload = {
        "type": "sklearn",
        "full_model": full_reg,
        "gold_model": gold_reg,
        "X_cols": X_cols,
        "sigma_full": sigma_full,
        "sigma_gold": sigma_gold,
        "r2_full": r2_full,
        "r2_gold": r2_gold,
    }

# ── Shared Model Payload ──────────────────────────────────────────────────────
model_payload.update({
    "correlation": corr,
    "betas": betas,
    "last_prices": prices.iloc[-1].to_dict(),
    "returns_mean": returns.mean().to_dict(),
    "returns_std": returns.std().to_dict(),
    "built_on": datetime.today().strftime("%Y-%m-%d"),
    "n_days": len(prices),
    "contracts": {
        "GOLD":   "MGCM26 (Micro Gold June 2026)",
        "SILVER": "SILN26 (Micro Silver July 2026)",
        "OIL":    "MCLN26 (Micro WTI Crude Oil July 2026)",
    },
})

# ── Save Model ────────────────────────────────────────────────────────────────
with open(MODEL_PATH, "wb") as f:
    pickle.dump(model_payload, f)
print(f"\n  ✅ Model saved → {MODEL_PATH}")

with open(RESULTS_PATH, "w") as f:
    f.write("\n\n".join(results_text))
print(f"  ✅ Results saved → {RESULTS_PATH}")

# ── Quick Rolling Correlation Summary ─────────────────────────────────────────
print(f"\n{'='*60}")
print("  ROLLING 60-DAY CORRELATION (GDX vs Gold) — last 6 months")
print(f"{'='*60}")
roll = returns["GDX"].rolling(60).corr(returns["GOLD"]).dropna()
monthly = roll.resample("ME").mean()
for date, val in monthly.tail(6).items():
    bar = "█" * int(abs(val) * 20)
    print(f"  {date.strftime('%b %Y')}: {val:+.3f}  {bar}")

print(f"\n  Current GDX prior close: ${float(prices['GDX'].iloc[-1]):.2f}")
print(f"  Run premarket_signal.py to generate trade signals.\n")
