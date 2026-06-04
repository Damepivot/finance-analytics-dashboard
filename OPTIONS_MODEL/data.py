"""yfinance data layer: OHLCV, options chain, earnings calendar, ticker resolution."""

import pandas as pd
import numpy as np
import yfinance as yf
from datetime import datetime


def resolve_ticker(query: str) -> dict:
    """
    Resolve a company name or ticker string to a canonical ticker symbol.
    Returns {"ticker": "NFLX", "name": "Netflix, Inc.", "resolved_from": "Netflix"}
    Tries direct ticker lookup first, then falls back to yf.Search.
    """
    query = query.strip()
    candidate = query.upper()

    # 1. Direct ticker check — fast_info will throw/return 0 if invalid
    try:
        fi = yf.Ticker(candidate).fast_info
        price = fi.last_price
        if price and float(price) > 0:
            return {"ticker": candidate, "name": candidate, "resolved_from": query}
    except Exception:
        pass

    # 2. Name search via yf.Search
    try:
        results = yf.Search(query, max_results=8).quotes
        for r in results:
            # Prefer US equity on major exchanges
            if (r.get("quoteType") == "EQUITY" and
                    r.get("exchange") in ("NMS", "NYQ", "NGM", "PCX", "ASE")):
                return {
                    "ticker": r["symbol"],
                    "name": r.get("longname") or r.get("shortname") or r["symbol"],
                    "resolved_from": query,
                }
        # Fallback: take first equity result regardless of exchange
        for r in results:
            if r.get("quoteType") == "EQUITY":
                return {
                    "ticker": r["symbol"],
                    "name": r.get("longname") or r.get("shortname") or r["symbol"],
                    "resolved_from": query,
                }
    except Exception:
        pass

    # 3. Give up — return the input uppercased and let downstream fail descriptively
    return {"ticker": candidate, "name": candidate, "resolved_from": query}


def fetch_ohlcv(ticker: str, period: str = "2y") -> pd.DataFrame:
    stock = yf.Ticker(ticker)
    df = stock.history(period=period)
    if df.empty:
        raise ValueError(f"No data returned for {ticker}")
    df.index = pd.to_datetime(df.index)
    if df.index.tz is not None:
        df.index = df.index.tz_localize(None)
    return df[["Open", "High", "Low", "Close", "Volume"]]


def fetch_options_data(ticker: str) -> dict:
    """Fetch options chain; compute approximate IV rank from available expiries."""
    stock = yf.Ticker(ticker)
    try:
        exps = stock.options
    except Exception:
        exps = []

    if not exps:
        return {"iv_current": None, "iv_rank": None, "expirations": [], "calls": None}

    # ATM IV from nearest expiry
    try:
        price = stock.fast_info.last_price
        chain = stock.option_chain(exps[0])
        calls = chain.calls
        atm = calls[abs(calls["strike"] - price) / price < 0.05]
        iv_current = float(atm["impliedVolatility"].mean()) if not atm.empty else None
    except Exception:
        iv_current = None
        calls = None

    # IV rank: sample IV across up to 8 expiries to build a distribution
    iv_samples = []
    for exp in exps[:8]:
        try:
            c = stock.option_chain(exp).calls
            atm_c = c[abs(c["strike"] - price) / price < 0.05]
            if not atm_c.empty:
                iv_samples.append(float(atm_c["impliedVolatility"].mean()))
        except Exception:
            pass

    iv_rank = None
    if iv_samples and iv_current:
        iv_min, iv_max = min(iv_samples), max(iv_samples)
        if iv_max > iv_min:
            iv_rank = round((iv_current - iv_min) / (iv_max - iv_min) * 100, 1)

    return {
        "iv_current": round(iv_current * 100, 1) if iv_current else None,
        "iv_rank": iv_rank,
        "expirations": list(exps[:10]),
        "calls": calls,
    }


def fetch_iv_term_structure(ticker: str) -> dict:
    """
    IV term structure: compare near-term (30d) vs longer-term (180-365d) ATM IV.
    Contango (near < far) = calm market, cheap LEAP entry window.
    Backwardation (near > far) = fear elevated, near-term expensive.
    Dew-Becker et al. (2017): term structure predicts future variance risk premium.
    """
    try:
        stock = yf.Ticker(ticker)
        price = stock.fast_info.last_price
        exps  = stock.options
        if not exps or len(exps) < 3:
            return {"score": 0, "ratio": None, "note": "Insufficient expirations for term structure"}

        def _atm_iv(exp):
            try:
                c = stock.option_chain(exp).calls
                atm = c[abs(c["strike"] - price) / price < 0.05]
                if atm.empty:
                    return None
                return float(atm["impliedVolatility"].mean()) * 100
            except Exception:
                return None

        # Near-term: first expiry >= 20 days out
        from datetime import datetime, date
        today = date.today()
        near_iv, far_iv = None, None
        for exp in exps:
            days = (datetime.strptime(exp, "%Y-%m-%d").date() - today).days
            if days >= 20 and near_iv is None:
                near_iv = _atm_iv(exp)
            if days >= 150 and far_iv is None:
                far_iv = _atm_iv(exp)
            if near_iv is not None and far_iv is not None:
                break

        if near_iv is None or far_iv is None:
            return {"score": 0, "ratio": None, "note": "Could not compute term structure"}

        ratio = round(near_iv / far_iv, 3)

        if ratio < 0.80:
            return {"score": 3, "ratio": ratio, "near_iv": round(near_iv,1), "far_iv": round(far_iv,1),
                    "note": f"Steep contango ({ratio:.2f}) — near IV {near_iv:.1f}% << far {far_iv:.1f}% — cheap LEAP entry"}
        if ratio < 0.95:
            return {"score": 2, "ratio": ratio, "near_iv": round(near_iv,1), "far_iv": round(far_iv,1),
                    "note": f"Mild contango ({ratio:.2f}) — favorable long-dated options window"}
        if ratio > 1.20:
            return {"score": -1, "ratio": ratio, "near_iv": round(near_iv,1), "far_iv": round(far_iv,1),
                    "note": f"Backwardation ({ratio:.2f}) — near IV {near_iv:.1f}% >> far {far_iv:.1f}% — near-term fear elevated"}
        return {"score": 0, "ratio": ratio, "near_iv": round(near_iv,1), "far_iv": round(far_iv,1),
                "note": f"Flat term structure ({ratio:.2f}) — near {near_iv:.1f}% vs far {far_iv:.1f}%"}
    except Exception as e:
        return {"score": 0, "ratio": None, "note": f"Term structure error: {e}"}


def fetch_pc_ratio(ticker: str) -> dict:
    """
    Put/Call open interest ratio. High ratio = crowd net short = contrarian bullish.
    Bollen & Whaley (2004): demand for puts relative to calls predicts positive returns.
    P/C > 1.5 = institutional hedging creating temporary put supply = contrarian buy.
    """
    try:
        stock = yf.Ticker(ticker)
        exps  = stock.options
        if not exps:
            return {"score": 0, "ratio": None, "note": "No options chain"}
        chain = stock.option_chain(exps[0])
        call_oi = chain.calls["openInterest"].sum()
        put_oi  = chain.puts["openInterest"].sum()
        if call_oi == 0:
            return {"score": 0, "ratio": None, "note": "No call OI"}
        ratio = round(put_oi / call_oi, 2)
        if ratio >= 1.5:
            return {"score": 2, "ratio": ratio,
                    "note": f"P/C ratio {ratio} — crowd net short, contrarian bullish signal"}
        if ratio >= 1.1:
            return {"score": 1, "ratio": ratio,
                    "note": f"P/C ratio {ratio} — elevated put demand, mild contrarian support"}
        if ratio <= 0.6:
            return {"score": -1, "ratio": ratio,
                    "note": f"P/C ratio {ratio} — crowd very bullish, complacency risk"}
        return {"score": 0, "ratio": ratio,
                "note": f"P/C ratio {ratio} — neutral positioning"}
    except Exception as e:
        return {"score": 0, "ratio": None, "note": f"P/C ratio error: {e}"}


def fetch_earnings_date(ticker: str) -> dict:
    stock = yf.Ticker(ticker)
    try:
        cal = stock.calendar
        if cal is not None and not cal.empty:
            row = cal.iloc[0]
            # Calendar columns vary by yfinance version
            for col in row.index:
                if "earnings" in col.lower() and "date" in col.lower():
                    raw = row[col]
                    dt = pd.Timestamp(raw)
                    days = max(0, (dt - pd.Timestamp.now()).days)
                    return {"date": str(dt)[:10], "days_until": days}
    except Exception:
        pass
    return {"date": None, "days_until": 999}


def get_current_price(ticker: str) -> float:
    return round(yf.Ticker(ticker).fast_info.last_price, 2)
