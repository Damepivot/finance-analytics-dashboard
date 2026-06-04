"""
Options flow signals — wraps MARKET_INTEL/gamma.py for model scoring.

Provides score_dealer_gamma() which returns a 0-4 integer used directly
in SWING_WEIGHTS, DAYTRADING_WEIGHTS, and PUT_SWING_WEIGHTS.

Also exposes gamma_wall and put_wall as price-level annotations in verdicts.
"""

import sys
import os

_FINANCE_ROOT = os.path.join(os.path.dirname(__file__), "..", "..", "..")
if _FINANCE_ROOT not in sys.path:
    sys.path.insert(0, _FINANCE_ROOT)

from MARKET_INTEL.gamma import compute_gex


def score_dealer_gamma(ticker: str, price: float) -> dict:
    """
    Full GEX analysis with both bullish and bearish scores for model integration.

    Returns
    -------
    dict with keys:
        score      : 0-4 for bullish models (SWING / DAYTRADE call)
        put_score  : 0-4 for bearish models (SWING PUT / DAYTRADE PUT)
        gamma_wall : key resistance/TP level
        put_wall   : key support level
        flip_level : zero GEX crossing = heightened volatility zone
        regime     : 'positive' | 'negative' | 'neutral'
        gex_total  : raw net GEX in dollars
        note       : human-readable summary string
    """
    gex = compute_gex(ticker, price=price)

    return {
        "score":      gex["score"],
        "put_score":  gex["put_score"],
        "gamma_wall": gex.get("gamma_wall"),
        "put_wall":   gex.get("put_wall"),
        "flip_level": gex.get("flip_level"),
        "regime":     gex.get("regime", "neutral"),
        "gex_total":  gex.get("gex_total", 0),
        "note":       gex.get("note", ""),
        "raw":        gex,
    }
