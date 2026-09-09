"""
ETF / non-DCF entry engine.

WHY THIS IS SEPARATE FROM _dcf_engine.py
────────────────────────────────────────
A DCF values a claim on cash flows. An index ETF has no cash flows of its own and
a pre-profit speculative name has none worth discounting, so the DCF tier/blend
machinery does not apply. What CAN be measured for both is the same thing the
vol-band work measured: conditional forward returns.

THE MODEL — forward 63-day return conditioned on drawdown from the ROLLING
1-YEAR high, gated on the 200-day MA.

Drawdown is measured against a ROLLING 1-year high, never the all-time high.
This is not cosmetic. URA spent 3,787 of 3,909 sessions more than 35% below its
2011 pre-Fukushima peak, so "drawdown from ATH" put essentially its whole history
in one bucket and made the variable carry no information at all. The few shallow
observations that existed were the 2007 and 2011 bubble tops, which produced a
-25% mean forward return and would have been read as "never buy a fund near its
high" — a conclusion drawn entirely from two crashes.

WHAT THE EVIDENCE ACTUALLY SAID (measured 2026-08-25, see each ticker's file)
─────────────────────────────────────────────────────────────────────────────
The relationship is NOT the same across funds, which is the whole reason this is
measured per-ticker instead of assumed:

  CIBR  monotonic mean-reversion. Deeper drawdown pays more, and the 200d gate
        IMPROVES it: -8 to -15% while above the 200d returned +8.6% with an 86%
        win rate. Standard "buy the dip" ladder is correct here.

  URA   INVERTED. Forward return FALLS as drawdown deepens (+5.0% at 0 to -3%,
        -2.3% at -40%+), and -15 to -25% while above the 200d was outright bad
        (-0.9%, 34% win). URA is a momentum asset. A dip-buying ladder on it has
        negative expectancy, so it does not get one.

Never copy one fund's ladder shape onto another. Run measure() first.
"""
from dataclasses import dataclass, field
from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl

from _dcf_engine import (sheet, title, sec, hdr, cw, note, _levels_sheet, _vol_sheet,
                         GREEN, YELLOW, RED, BLUE, GREY)

BUCKETS = [(0, -3), (-3, -8), (-8, -15), (-15, -25), (-25, -40), (-40, -100)]


@dataclass
class ETFInputs:
    ticker: str
    name: str
    folder: str
    asof: str
    price: float = 0.0
    kind: str = "ETF"                # ETF | SPECULATIVE
    aum: float = 0.0
    expense: float = 0.0
    yield_pct: float = 0.0
    issuer: str = ""
    category: str = ""
    sectors: list = field(default_factory=list)     # (name, weight)
    holdings: list = field(default_factory=list)    # (symbol, name, weight, what)
    zones: dict = field(default_factory=dict)       # label -> price
    zone_logic: str = ""
    behaviour: str = ""              # "mean-reverting" | "momentum" | "lottery"
    st_risk: int = 3
    lt_risk: int = 3
    st_note: str = ""
    lt_note: str = ""
    max_position_pct: float = 3.0
    headline: str = ""
    read: str = ""
    what_it_is: str = ""
    events: list = field(default_factory=list)
    hist: object = None
    analyst_mean: float = 0.0
    analyst_n: int = 0


def measure(hist: pd.DataFrame) -> dict:
    """Forward-63d return by drawdown bucket, raw and gated on the 200d MA."""
    s = hist["Close"].dropna()
    roll = s.rolling(252, min_periods=100).max()
    df = pd.DataFrame({
        "dd": (s / roll - 1) * 100,
        "f63": (s.shift(-63) / s - 1) * 100,
        "above": s > s.rolling(200).mean(),
    }).dropna()

    def rows(gated):
        out = []
        for hi, lo in BUCKETS:
            m = df[(df.dd <= hi) & (df.dd > lo)]
            if gated:
                m = m[m.above]
            if len(m) < 25:
                out.append({"bucket": f"{hi} to {lo}%", "n": len(m), "thin": True})
                continue
            out.append({"bucket": f"{hi} to {lo}%", "n": int(len(m)), "thin": False,
                        "mean": round(float(m.f63.mean()), 1),
                        "median": round(float(m.f63.median()), 1),
                        "win": round(float((m.f63 > 0).mean() * 100)),
                        "lose10": round(float((m.f63 < -10).mean() * 100))})
        return out

    a, b = df[df.above], df[~df.above]
    px, rh = float(s.iloc[-1]), float(roll.iloc[-1])
    ma200 = float(s.rolling(200).mean().iloc[-1])
    return {
        "raw": rows(False), "gated": rows(True),
        "above200": {"n": int(len(a)), "mean": round(float(a.f63.mean()), 1),
                     "win": round(float((a.f63 > 0).mean() * 100))},
        "below200": {"n": int(len(b)), "mean": round(float(b.f63.mean()), 1),
                     "win": round(float((b.f63 > 0).mean() * 100))},
        "price": px, "high1y": rh, "ma200": ma200,
        "dd_now": round((px / rh - 1) * 100, 1),
        "is_above": px > ma200, "years": round(len(s) / 252, 1),
    }


def _profile_sheet(wb, inp, M):
    ws = sheet(wb, "Profile & Holdings", {"A": 34, "B": 14, "C": 12, "D": 12, "E": 14, "F": 58})
    title(ws, "A1:F1", f"{inp.name} ({inp.ticker}) — PROFILE")
    cw(ws, "A2", f"{inp.asof}  |  ${inp.price:,.2f}  |  {inp.category}"
       + (f"  |  {inp.issuer}" if inp.issuer else ""), it=True, al="center")
    ws.merge_cells("A2:F2")
    cw(ws, "A3", inp.headline, it=True, al="center", wrap=True); ws.merge_cells("A3:F3")
    ws.row_dimensions[3].height = 30

    sec(ws, "A5:F5", "WHAT THIS FUND ACTUALLY IS")
    note(ws, "A6:F10", inp.what_it_is)

    r = 12
    if inp.aum:
        sec(ws, f"A{r}:F{r}", "FUND FACTS")
        facts = [("AUM", f"${inp.aum/1e9:,.2f}B"), ("Expense ratio", f"{inp.expense:.2%}"),
                 ("Yield", f"{inp.yield_pct:.2%}"), ("Issuer", inp.issuer),
                 ("Category", inp.category), ("History", f"{M['years']} years")]
        for i, (k, v) in enumerate(facts):
            cw(ws, f"A{r+1+i}", k, b=True); cw(ws, f"B{r+1+i}", v, al="right")
            cw(ws, f"C{r+1+i}", ""); ws.merge_cells(f"C{r+1+i}:F{r+1+i}")
        r += len(facts) + 2

    if inp.sectors:
        sec(ws, f"A{r}:F{r}", "SECTOR BREAKDOWN")
        for i, h in enumerate(["Sector", "Weight", "", "", "", ""]):
            hdr(ws.cell(row=r + 1, column=1 + i), h)
        for i, (n, w) in enumerate(inp.sectors):
            rr = r + 2 + i
            cw(ws, f"A{rr}", n, b=True); cw(ws, f"B{rr}", w, fmt="0.0%", al="right",
                                            bg=GREEN if w > 0.30 else None)
            for c in "CDEF": cw(ws, f"{c}{rr}", "")
        r += len(inp.sectors) + 3

    if inp.holdings:
        tot = sum(h[2] for h in inp.holdings)
        sec(ws, f"A{r}:F{r}", f"TOP HOLDINGS — {tot:.1%} of the fund")
        for i, h in enumerate(["#", "Symbol", "Weight", "", "Name", "What it is"]):
            hdr(ws.cell(row=r + 1, column=1 + i), h)
        for i, (sym, nm, w, what) in enumerate(inp.holdings):
            rr = r + 2 + i
            cw(ws, f"A{rr}", i + 1, al="center"); cw(ws, f"B{rr}", sym, b=True)
            cw(ws, f"C{rr}", w, fmt="0.00%", al="right",
               bg=RED if w > 0.15 else (YELLOW if w > 0.08 else None))
            cw(ws, f"D{rr}", ""); cw(ws, f"E{rr}", nm); cw(ws, f"F{rr}", what, wrap=True)
        r += len(inp.holdings) + 3
    return ws


def _entry_sheet(wb, inp, M):
    ws = sheet(wb, "Entry Model", {"A": 30, "B": 13, "C": 11, "D": 11, "E": 11, "F": 58})
    title(ws, "A1:F1", f"{inp.ticker} — ENTRY MODEL  (measured, not assumed)")
    cw(ws, "A2", f"{inp.asof}  |  ${inp.price:,.2f}  |  {M['dd_now']:+.1f}% from 1y high "
       f"${M['high1y']:,.2f}  |  {'ABOVE' if M['is_above'] else 'BELOW'} 200d ${M['ma200']:,.2f}",
       it=True, al="center")
    ws.merge_cells("A2:F2")

    sec(ws, "A4:F4", "FORWARD 63-DAY RETURN BY DRAWDOWN FROM ROLLING 1-YEAR HIGH")
    note(ws, "A5:F6",
         "Drawdown is measured against a ROLLING 1-year high, never the all-time high. "
         "Against the ATH, URA's entire 15-year history collapses into a single bucket and the "
         "variable carries no information.")
    r = 7
    for lab, key in (("ALL REGIMES", "raw"), ("GATED — ABOVE THE 200-DAY MA ONLY", "gated")):
        sec(ws, f"A{r}:F{r}", lab)
        for i, h in enumerate(["Drawdown", "n", "Mean", "Median", "Win %", "P(lose >10%)"]):
            hdr(ws.cell(row=r + 1, column=1 + i), h)
        rr = r + 2
        for b in M[key]:
            cw(ws, f"A{rr}", b["bucket"], b=True)
            cw(ws, f"B{rr}", b["n"], al="right")
            if b.get("thin"):
                cw(ws, f"C{rr}", "sample too small to read", it=True)
                ws.merge_cells(f"C{rr}:F{rr}")
            else:
                here = b["bucket"].startswith(_bucket_of(M["dd_now"]))
                cw(ws, f"C{rr}", b["mean"] / 100, fmt="+0.0%;(0.0%)", al="right", b=here,
                   bg=GREEN if b["mean"] > 5 else (RED if b["mean"] < 0 else None))
                cw(ws, f"D{rr}", b["median"] / 100, fmt="+0.0%;(0.0%)", al="right")
                cw(ws, f"E{rr}", b["win"] / 100, fmt="0%", al="right",
                   bg=GREEN if b["win"] >= 70 else (RED if b["win"] < 50 else None))
                cw(ws, f"F{rr}", b["lose10"] / 100, fmt="0%", al="right",
                   bg=RED if b["lose10"] > 30 else None)
            rr += 1
        r = rr + 1
    cw(ws, f"A{r}", "Above 200d (all)", b=True)
    cw(ws, f"B{r}", M["above200"]["n"], al="right")
    cw(ws, f"C{r}", M["above200"]["mean"] / 100, fmt="+0.0%", al="right")
    cw(ws, f"E{r}", M["above200"]["win"] / 100, fmt="0%", al="right")
    cw(ws, f"A{r+1}", "Below 200d (all)", b=True)
    cw(ws, f"B{r+1}", M["below200"]["n"], al="right")
    cw(ws, f"C{r+1}", M["below200"]["mean"] / 100, fmt="+0.0%", al="right")
    cw(ws, f"E{r+1}", M["below200"]["win"] / 100, fmt="0%", al="right")
    r += 3

    sec(ws, f"A{r}:F{r}", f"ENTRY LADDER — behaviour: {inp.behaviour.upper()}")
    note(ws, f"A{r+1}:F{r+3}", inp.zone_logic)
    r += 4
    for i, h in enumerate(["Zone", "Price", "vs Spot", "vs 1y high", "Action", "Read"]):
        hdr(ws.cell(row=r, column=1 + i), h)
    r += 1
    for lab, (px, act, colour, rd) in inp.zones.items():
        cw(ws, f"A{r}", lab, b=True)
        cw(ws, f"B{r}", round(px, 2), fmt="$#,##0.00", al="right", b=True, bg=colour)
        cw(ws, f"C{r}", px / inp.price - 1, fmt="+0.0%;(0.0%)", al="right")
        cw(ws, f"D{r}", px / M["high1y"] - 1, fmt="+0.0%;(0.0%)", al="right")
        cw(ws, f"E{r}", act, al="center"); cw(ws, f"F{r}", rd, wrap=True)
        ws.row_dimensions[r].height = 30
        r += 1
    r += 1
    sec(ws, f"A{r}:F{r}", "RISK & SIZING")
    for i, (k, v, n) in enumerate([
            ("Short-term risk", inp.st_risk, inp.st_note),
            ("Long-term risk", inp.lt_risk, inp.lt_note),
            ("MAX POSITION", f"{inp.max_position_pct:.2f}%", "Hard cap, including at the best entry.")]):
        rr = r + 1 + i
        cw(ws, f"A{rr}", k, b=True)
        cw(ws, f"B{rr}", v, al="center", b=True,
           bg=(GREEN if isinstance(v, int) and v <= 2 else YELLOW if v == 3 else RED)
           if isinstance(v, int) else BLUE)
        for c in "CDE": cw(ws, f"{c}{rr}", "")
        cw(ws, f"F{rr}", n, wrap=True); ws.row_dimensions[rr].height = 62
    r += 5
    sec(ws, f"A{r}:F{r}", "CURRENT READ")
    note(ws, f"A{r+1}:F{r+8}", inp.read)
    return ws


def _bucket_of(dd):
    for hi, lo in BUCKETS:
        if hi >= dd > lo:
            return f"{hi} to {lo}%"
    return ""


def build_etf(inp: ETFInputs):
    M = measure(inp.hist)
    d = Path(inp.folder); d.mkdir(exist_ok=True)
    out = d / f"{inp.ticker}_Model_{inp.asof}.xlsx"
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    _profile_sheet(wb, inp, M)
    _entry_sheet(wb, inp, M)
    # Key Levels and Volatility are asset-agnostic — reuse the DCF engine's sheets.
    shim = type("S", (), {"ticker": inp.ticker, "hist": inp.hist, "asof": inp.asof,
                          "events": inp.events})()
    _levels_sheet(wb, shim, {"zones": {k: v[0] for k, v in inp.zones.items()}})
    _vol_sheet(wb, shim, {})
    wb.save(out)
    return out, M
