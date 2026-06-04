#!/usr/bin/env python3
"""
QQQ add_buying_entries_tab.py  (Tier 5 No-DCF — 100% Macro/Strategist / 0% DCF)
Chain: strategist inputs -> W_A=1.00 blend -> risk discount -> operative zones
Tier 5 ETF: Nasdaq-100 tech-heavy anchor; max 10-15% combined SPY+QQQ
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "QQQ_DCF_Model.xlsx"
SHEET_NAME = "Buying Entries"

TICKER = "QQQ"
DATE   = "May 29, 2026"

try:
    import yfinance as yf
    qqq_price = yf.Ticker("QQQ").fast_info.last_price
    if not qqq_price or qqq_price <= 0:
        qqq_price = 488.0
except Exception:
    qqq_price = 488.0

CURRENT_PRICE = round(qqq_price, 2)

# Strategist targets (NDX → QQQ ÷ 41.5)
STREET_HIGH      = 518   # NDX 21500 → QQQ $518
STREET_BASE      = 470   # NDX 19500 → QQQ $470
STREET_BEAR      = 386   # NDX 16000 → QQQ $386
STREET_HIGH_FIRM = "Wall Street Bull (JPMorgan / BofA, NDX 21,500-22,000)"
STREET_LOW_FIRM  = "Wall Street Bear (Barclays bear case, NDX 16,000)"

W_A = 1.00; W_D = 0.00

AS1  = round(STREET_BEAR * 0.75)   # 386 × 0.75 = 290
AS2  = round(STREET_BEAR * 0.55)   # 386 × 0.55 = 212

TRIM_S = round(W_A * STREET_HIGH)   # 518
HOLD_S = round(W_A * STREET_BASE)   # 470
GE_S   = round(W_A * STREET_BEAR)   # 386
EB_S   = round(W_A * AS1)           # 290
GEN_S  = round(W_A * AS2)           # 212

ST_FACTORS = [
    ("Index Volatility (higher than SPY)",     2, "QQQ vol ~20-25% annualized; tech-heavy amplifies swings vs S&P 500"),
    ("Macro / AI CapEx Guidance",              2, "AI CapEx narratives key; hyperscaler guidance drives sentiment"),
    ("Sector Concentration (Mag-7 ~55%)",      3, "Top-10 = ~55% of QQQ; single-stock event risk higher than SPY"),
    ("Balance Sheet / Leverage",               1, "N/A for index ETF; Nasdaq-100 components are mostly net-cash tech"),
    ("Near-Term Catalyst Risk",               3, "Mag-7 Jul 29-30, NVDA Aug, FOMC Jun+Jul, WWDC Jun 9-11"),
]
LT_FACTORS = [
    ("Moat / Structural Durability",           1, "Nasdaq-100 secular tech growth; 30-year compounding track record"),
    ("Competitive Position",                   1, "Tech = productivity engine; self-reinforcing; no credible replacement"),
    ("Industry Structure",                     1, "Secular tech dominance; AI, cloud, software; long-run tailwind intact"),
    ("Management / ETF Governance",            1, "N/A — Invesco passive mandate; transparent index structure"),
    ("Structural Tail Risk",                   2, "AI bubble, antitrust structural breakup, dot-com parallel concern"),
]

ST_SCORE = sum(f[1] for f in ST_FACTORS) / len(ST_FACTORS)   # 2.2
LT_SCORE = sum(f[1] for f in LT_FACTORS) / len(LT_FACTORS)   # 1.2

ZONE_DISC = (LT_SCORE - 1) / 4 * 0.35      # 0.0175
MOS_MULT  = 1 - ZONE_DISC                    # 0.9825
SIZE_MULT = 1 - (ST_SCORE - 1) / 4 * 0.65   # 1 - (1.2/4 × 0.65) = 0.805

def risk_label(score):
    if score <= 1.5: return "Minimal"
    if score <= 2.0: return "Low"
    if score <= 2.5: return "Moderate-Low"
    if score <= 3.0: return "Moderate"
    if score <= 3.5: return "Moderate-High"
    if score <= 4.0: return "High"
    return "Very High"

TRIM = round(TRIM_S * MOS_MULT)   # 509
HOLD = round(HOLD_S * MOS_MULT)   # 462
GE   = round(GE_S   * MOS_MULT)   # 379
EB   = round(EB_S   * MOS_MULT)   # 285
GEN  = round(GEN_S  * MOS_MULT)   # 208
HARD_STOP = 170

if CURRENT_PRICE >= TRIM:
    CURRENT_ZONE = "TRIM"
elif CURRENT_PRICE >= HOLD:
    CURRENT_ZONE = "HOLD"
elif CURRENT_PRICE >= GE:
    CURRENT_ZONE = "GOOD ENTRY"
elif CURRENT_PRICE >= EB:
    CURRENT_ZONE = "ELITE BUY"
elif CURRENT_PRICE >= GEN:
    CURRENT_ZONE = "GENERATIONAL"
else:
    CURRENT_ZONE = "PUT YOUR LIFE SAVINGS"

MAX_POSITION_PCT = 12.5
ADJ_GE_SZ  = round(30 * SIZE_MULT)
ADJ_EB_SZ  = round(50 * SIZE_MULT)
ADJ_GEN_SZ = round(70 * SIZE_MULT)
ADJ_PLS_SZ = round(100 * SIZE_MULT)

def _bd(color="D1D5DB"):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def _fill(h): return PatternFill("solid", fgColor=h)

def sec(ws, r, text, cols=6):
    c = ws.cell(row=r, column=1, value=text)
    c.font = Font(name="Times New Roman", bold=True, size=11, color="FFFFFF")
    c.fill = _fill("1F2937")
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cols)
    ws.row_dimensions[r].height = 20

def hdr(ws, r, values, bg="374151", fg="FFFFFF"):
    for col, v in enumerate(values, 1):
        c = ws.cell(row=r, column=col, value=v)
        c.font = Font(name="Times New Roman", bold=True, size=10, color=fg)
        c.fill = _fill(bg)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _bd()
    ws.row_dimensions[r].height = 18

def _align(a):
    return a if a in ("left","center","right","general","justify") else "center"

def cells(ws, r, values, bg="FFFFFF", bold=False, aligns=None):
    for col, val in enumerate(values, 1):
        a = _align(aligns[col-1] if aligns and col-1 < len(aligns) else "center")
        c = ws.cell(row=r, column=col, value=val)
        c.font = Font(name="Times New Roman", bold=bold, size=10)
        c.fill = _fill(bg)
        c.alignment = Alignment(horizontal=a, vertical="center", wrap_text=True)
        c.border = _bd()
    ws.row_dimensions[r].height = 16

def blank(ws, r, cols=6):
    ws.row_dimensions[r].height = 8
    for col in range(1, cols+1):
        ws.cell(row=r, column=col).fill = _fill("F9FAFB")

ZONE_COLORS = {
    "TRIM":                  ("FEF9C3", "854D0E"),
    "HOLD":                  ("DBEAFE", "1E3A5F"),
    "GOOD ENTRY":            ("DCFCE7", "166534"),
    "ELITE BUY":             ("BBF7D0", "14532D"),
    "GENERATIONAL":          ("FED7AA", "7C2D12"),
    "PUT YOUR LIFE SAVINGS": ("FECACA", "7F1D1D"),
}
CURRENT_COLOR = "4ADE80"

def build_sheet(ws):
    widths = [36, 16, 16, 22, 14, 36]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    r = 1

    t = ws.cell(row=r, column=1,
                value=f"{TICKER} — RISK-ADJUSTED BUYING ENTRIES  (Tier 5 — No-DCF  |  Nasdaq-100 Tech ETF)")
    t.font = Font(name="Times New Roman", bold=True, size=14, color="FFFFFF")
    t.fill = _fill("111827")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 28; r += 1

    s = ws.cell(row=r, column=1,
        value=(f"{DATE}  |  Tier 5 — 100% Macro/Strategist / 0% DCF  |  Invesco QQQ Trust  |  ~101 Holdings  |  "
               f"LT Risk: {LT_SCORE:.1f}/5 ({risk_label(LT_SCORE)})  |  "
               f"ST Risk: {ST_SCORE:.1f}/5 ({risk_label(ST_SCORE)})  |  "
               f"Current: ${CURRENT_PRICE}"))
    s.font = Font(name="Times New Roman", size=10, color="FFFFFF")
    s.fill = _fill("1F2937")
    s.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 16; r += 1

    etf_note = ws.cell(row=r, column=1,
        value=("ETF POSITION SIZING: QQQ is a tech-focused portfolio anchor (Nasdaq-100). "
               "More volatile than SPY (~2x rate sensitivity, ~33% higher vol). "
               "Max 10-15% COMBINED SPY+QQQ allocation. "
               "QQQ outperforms in AI bull cycles; underperforms in rate-rising regimes."))
    etf_note.font = Font(name="Times New Roman", bold=True, size=10, color="1F4E79")
    etf_note.fill = _fill("EFF6FF")
    etf_note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    etf_note.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 28; r += 1
    blank(ws, r); r += 1

    sec(ws, r, "RISK PROFILE  —  Short-Term: affects position size  |  Long-Term: affects zone boundaries"); r += 1
    for col, txt in enumerate(["SHORT-TERM FACTOR","Score","Notes","LONG-TERM FACTOR","Score","Notes"], 1):
        c = ws.cell(row=r, column=col, value=txt)
        c.font = Font(name="Times New Roman", bold=True, size=10, color="FFFFFF")
        c.fill = _fill("374151" if col in (1,2,3) else "1F4E79")
        c.alignment = Alignment(horizontal="center" if col in (2,5) else "left",
                                vertical="center", wrap_text=True)
        c.border = _bd()
    ws.row_dimensions[r].height = 16; r += 1

    for i, (st, lt) in enumerate(zip(ST_FACTORS, LT_FACTORS)):
        bg_st = "F0FDF4" if i % 2 == 0 else "FFFFFF"
        bg_lt = "EFF6FF" if i % 2 == 0 else "F0F9FF"
        sc_st = "166534" if st[1] <= 2 else ("854D0E" if st[1] <= 3 else "7F1D1D")
        sc_lt = "166534" if lt[1] <= 2 else ("854D0E" if lt[1] <= 3 else "7F1D1D")
        for col, (val, bg, sc) in enumerate([
            (st[0], bg_st, None), (st[1], bg_st, sc_st), (st[2], bg_st, None),
            (lt[0], bg_lt, None), (lt[1], bg_lt, sc_lt), (lt[2], bg_lt, None),
        ], 1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name="Times New Roman", bold=(col in (2,5)), size=10,
                          color=sc if sc else "000000")
            c.fill = _fill(bg)
            c.alignment = Alignment(horizontal="center" if col in (2,5) else "left",
                                    vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 16; r += 1

    hdr(ws, r, ["SHORT-TERM SCORE", f"{ST_SCORE:.2f} / 5  ->  {risk_label(ST_SCORE)}",
                "", "LONG-TERM SCORE", f"{LT_SCORE:.2f} / 5  ->  {risk_label(LT_SCORE)}", ""],
        bg="0F172A", fg="FFFFFF"); r += 1

    hdr(ws, r, ["Zone Discount",
                f"{ZONE_DISC*100:.2f}%  (= (LT-1)/4 × 35%)",
                "", "MoS Multiplier",
                f"{MOS_MULT:.4f}",
                f"Size Mult: {SIZE_MULT:.4f}  ->  ~{round(SIZE_MULT*100)}% of std sizing  (ETF: max 10-15%)"],
        bg="1E3A5F", fg="FFFFFF"); r += 1
    blank(ws, r); r += 1

    sec(ws, r, "SECTION 0 — BLENDING FRAMEWORK  (Tier 5 No-DCF — 100% Macro/Strategist / 0% DCF)"); r += 1
    hdr(ws, r, ["Input","Value","Source","","",""]); r += 1
    blend_rows = [
        ("Tier",               "Tier 5 — No-DCF / Nasdaq-100 ETF",   "QQQ: index ETF; no standalone DCF; macro + AI theme driven"),
        ("Analyst Weight",     "100% (W_A = 1.00)",                   "100% strategist — NDX year-end targets from Wall Street macro research"),
        ("DCF Weight",         "0% (W_D = 0.00)",                     "Zero DCF — Nasdaq-100 ETF has no standalone FCFs to discount"),
        ("Street High",        f"${STREET_HIGH}",                      STREET_HIGH_FIRM),
        ("Street Base",        f"${STREET_BASE}",                      "NDX 19,500 consensus base case → QQQ $470"),
        ("Street Bear",        f"${STREET_BEAR}",                      STREET_LOW_FIRM),
        ("Conversion Ratio",   "NDX ÷ 41.5 = QQQ",                   "Approximate ratio as of May 2026"),
        ("Max Position",       "10–15% Combined (SPY+QQQ)",           "Combined broad market ETF allocation cap"),
    ]
    for lbl, val, src in blend_rows:
        cells(ws, r, [lbl, val, src, "", "", ""], aligns=["left","center","left","","",""]); r += 1
    blank(ws, r); r += 1

    sec(ws, r, f"SECTION 1 — ZONE BOUNDARY CALCULATIONS  "
               f"(100% Strategist × {MOS_MULT:.4f} risk multiplier = {ZONE_DISC*100:.2f}% zone discount)"); r += 1
    hdr(ws, r, ["Boundary","Formula","Standard (100% Strategist)","× Risk Mult","Risk-Adjusted","Derivation"]); r += 1

    bnd_rows = [
        ("TRIM line",         f"1.00 × ${STREET_HIGH}", TRIM_S, TRIM, "TRIM",
         f"NDX 21,500 → QQQ ${STREET_HIGH} × {MOS_MULT:.4f} = ${TRIM}"),
        ("HOLD line",         f"1.00 × ${STREET_BASE}", HOLD_S, HOLD, "HOLD",
         f"NDX 19,500 → QQQ ${STREET_BASE} × {MOS_MULT:.4f} = ${HOLD}"),
        ("GOOD ENTRY line",   f"1.00 × ${STREET_BEAR}", GE_S, GE, "GOOD ENTRY",
         f"NDX 16,000 → QQQ ${STREET_BEAR} × {MOS_MULT:.4f} = ${GE}"),
        ("ELITE BUY line",    f"1.00 × (${STREET_BEAR} × 0.75)", EB_S, EB, "ELITE BUY",
         f"${STREET_BEAR} × 0.75 = ${AS1} → × {MOS_MULT:.4f} = ${EB}"),
        ("GENERATIONAL line", f"1.00 × (${STREET_BEAR} × 0.55)", GEN_S, GEN, "GENERATIONAL",
         f"${STREET_BEAR} × 0.55 = ${AS2} → × {MOS_MULT:.4f} = ${GEN}"),
    ]
    for lbl, formula, std, adj, zone, deriv in bnd_rows:
        bg, _ = ZONE_COLORS.get(zone, ("FFFFFF","000000"))
        cells(ws, r, [lbl, formula, f"${std}", f"×{MOS_MULT:.4f}", f"${adj}", deriv],
              bg=bg, aligns=["left","left","center","center","center","left"]); r += 1
    blank(ws, r); r += 1

    hdr(ws, r, ["Hard Stop", "Dot-com style tech collapse", f"${HARD_STOP}", "—",
                f"${HARD_STOP}", "Exit full position. NDX below 7,000 equivalent. Systemic tech collapse."],
        bg="7F1D1D", fg="FFFFFF"); r += 1
    blank(ws, r); r += 1

    sec(ws, r, "SECTION 2 — PRICE ANCHOR MAP  (descending)"); r += 1
    map_lines = [
        (STREET_HIGH,  f"Wall Street Bull Target (NDX 21,500)",                                           "FFFDE7", False),
        (TRIM,         f"TRIM line  (1.00 × ${STREET_HIGH}) × {MOS_MULT:.4f}",                           "FEF9C3", False),
        (None,         "--- --- --- --- --- --- --- --- ---",                                               "F5F5F5", False),
        (HOLD,         f"HOLD line  (1.00 × ${STREET_BASE}) × {MOS_MULT:.4f}",                           "DBEAFE", False),
        (STREET_BASE,  f"Wall Street Base Target (NDX 19,500)",                                            "E8EEF9", False),
        (None,         "--- --- --- --- --- --- --- --- ---",                                               "F5F5F5", False),
        (CURRENT_PRICE,f"★ CURRENT PRICE  →  {CURRENT_ZONE}  (${round(CURRENT_PRICE-HOLD,2):.2f} above HOLD; ${round(TRIM-CURRENT_PRICE,2):.2f} below TRIM)", "4ADE80", True),
        (None,         "--- --- --- --- --- --- --- --- ---",                                               "F5F5F5", False),
        (GE,           f"GOOD ENTRY line  (1.00 × ${STREET_BEAR}) × {MOS_MULT:.4f}",                     "DCFCE7", False),
        (STREET_BEAR,  f"Wall Street Bear Target (NDX 16,000)",                                            "E8F5E9", False),
        (None,         "--- --- --- --- --- --- --- --- ---",                                               "F5F5F5", False),
        (EB,           f"ELITE BUY line  (1.00 × (${STREET_BEAR} × 0.75)) × {MOS_MULT:.4f}",             "BBF7D0", False),
        (GEN,          f"GENERATIONAL line  (1.00 × (${STREET_BEAR} × 0.55)) × {MOS_MULT:.4f}",          "FED7AA", False),
        (HARD_STOP,    f"HARD STOP  (dot-com style crash floor — NDX ~7,000 equivalent)",                 "FCA5A5", False),
    ]
    for price_val, desc, bg, is_current in map_lines:
        if price_val is None:
            cells(ws, r, [desc, "", "", "", "", ""], bg=bg, aligns=["left","","","","",""])
            ws.row_dimensions[r].height = 10
        else:
            cells(ws, r, [desc, f"${price_val}", "", "", "", ""],
                  bg=bg, bold=is_current, aligns=["left","center","","","",""])
        r += 1
    blank(ws, r); r += 1

    sec(ws, r, "SECTION 3 — CONVICTION ZONE MAP  (risk-adjusted operative ranges)"); r += 1
    hdr(ws, r, ["Rating","Risk-Adj. Range","Std. Range","Position Size","Trigger","Today"]); r += 1
    zone_rows = [
        ("TRIM",         f">= ${TRIM}",         f">= ${TRIM_S}",       "Trim 25-50%",
         "NDX 21,500+ — AI bull fully priced; reduce tech exposure",    ""),
        ("HOLD",         f"${HOLD}–${TRIM}",    f"${HOLD_S}–${TRIM_S}", "0% new buys",
         "Fairly valued vs base NDX target; hold, no new capital",      f"<- ${CURRENT_PRICE}" if CURRENT_ZONE == "HOLD" else ""),
        ("GOOD ENTRY",   f"${GE}–${HOLD}",      f"${GE_S}–${HOLD_S}",  f"{ADJ_GE_SZ}% of max (10-15%)",
         "NDX bear scenario zone; AI CapEx fears; strong tech add",     f"<- ${CURRENT_PRICE}" if CURRENT_ZONE == "GOOD ENTRY" else ""),
        ("ELITE BUY",    f"${EB}–${GE}",        f"${EB_S}–${GE_S}",    f"{ADJ_EB_SZ}% of max (10-15%)",
         "Significant tech selloff; AI bubble fears; max accumulation", ""),
        ("GENERATIONAL", f"${GEN}–${EB}",       f"${GEN_S}–${EB_S}",   f"{ADJ_GEN_SZ}% of max (10-15%)",
         "Deep tech crash; dot-com parallel; confirm thesis intact",    ""),
        ("PUT YOUR LIFE SAVINGS",f"<= ${GEN}",  f"<= ${GEN_S}",        f"{ADJ_PLS_SZ}% of max (10-15%)",
         "Capitulation; still cap at 15% combined SPY+QQQ",            ""),
    ]
    for z in zone_rows:
        bg, _ = ZONE_COLORS.get(z[0], ("FFFFFF","000000"))
        is_cur = CURRENT_ZONE in z[0]
        cells(ws, r, list(z), bg=CURRENT_COLOR if is_cur else bg, bold=is_cur,
              aligns=["left","center","center","center","left","center"])
        ws.row_dimensions[r].height = 18 if is_cur else 16; r += 1
    blank(ws, r); r += 1

    sec(ws, r, "SECTION 4 — CURRENT RATING"); r += 1
    hdr(ws, r, ["Field","Value","","","",""],
        bg="4ADE80" if CURRENT_ZONE == "GOOD ENTRY" else "DBEAFE", fg="000000"); r += 1
    for lbl_txt, val in [
        ("Current Price",  f"${CURRENT_PRICE}  |  52W Range: ~$390–$522"),
        ("Current Rating", f"{CURRENT_ZONE}  (between HOLD ${HOLD} and TRIM ${TRIM})"),
        ("Risk-Adj. Zone", f"${HOLD} – ${TRIM}  (standard: ${HOLD_S} – ${TRIM_S})"),
        ("Rationale",
         (f"At ${CURRENT_PRICE}, QQQ sits in the {CURRENT_ZONE} zone. "
          f"Fully valued relative to NDX base case targets ($470 base, $509 risk-adj HOLD). "
          f"No new buys at current levels — let existing positions ride. "
          f"Add on pullbacks toward GOOD ENTRY ${GE}–${HOLD}. "
          f"QQQ is more volatile than SPY — FOMC and Mag-7 earnings create sharp moves. "
          f"Key thesis: AI monetization in Mag-7 earnings + rate normalization. "
          f"Thesis break: AI CapEx write-off + earnings miss → test GOOD ENTRY ${GE}.")),
        ("ETF Rule",       "QQQ is a tech-heavy anchor. Never trim below 3-5% core unless dot-com thesis breaks."),
    ]:
        zone_bg = CURRENT_COLOR if CURRENT_ZONE == "GOOD ENTRY" else "DBEAFE"
        c1 = ws.cell(row=r, column=1, value=lbl_txt)
        c1.font = Font(name="Times New Roman", bold=True, size=10)
        c1.fill = _fill(zone_bg); c1.alignment = Alignment(horizontal="left", vertical="center")
        c1.border = _bd()
        c2 = ws.cell(row=r, column=2, value=val)
        c2.font = Font(name="Times New Roman", bold=(lbl_txt in ("Current Rating", "ETF Rule")), size=10)
        c2.fill = _fill(zone_bg)
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c2.border = _bd()
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        for col in range(3, 7): ws.cell(row=r, column=col).fill = _fill(zone_bg)
        ws.row_dimensions[r].height = 44 if lbl_txt == "Rationale" else 18; r += 1
    blank(ws, r); r += 1

    sec(ws, r, f"SECTION 5 — POSITION SIZING  "
               f"(10-15% Combined SPY+QQQ  |  ST Risk {ST_SCORE:.1f}/5 → {round(SIZE_MULT*100)}% of std sizing)"); r += 1
    hdr(ws, r, ["Input","Value","Notes","","",""], bg="6B7280"); r += 1
    for lbl_txt, val, note in [
        ("Portfolio Total Value ($)",            "", "<- Enter your total portfolio value"),
        ("Combined SPY+QQQ Target (%)",          "10–15%", "Cap combined broad market ETF allocation at 15%"),
        ("QQQ Allocation (within combined cap)", "5–8%",   "If SPY = 7%, QQQ max ~8% to stay within 15% combined"),
    ]:
        c1 = ws.cell(row=r, column=1, value=lbl_txt)
        c1.font = Font(name="Times New Roman", bold=True, size=10)
        c1.fill = _fill("FEF9C3"); c1.alignment = Alignment(horizontal="left", vertical="center")
        c1.border = _bd()
        c2 = ws.cell(row=r, column=2, value=val)
        c2.font = Font(name="Times New Roman", size=10)
        c2.fill = _fill("FFFBEB"); c2.alignment = Alignment(horizontal="center", vertical="center")
        c2.border = _bd()
        c3 = ws.cell(row=r, column=3, value=note)
        c3.font = Font(name="Times New Roman", italic=True, size=9, color="6B7280")
        c3.fill = _fill("FFFBEB"); c3.alignment = Alignment(horizontal="left", vertical="center")
        c3.border = _bd()
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        for col in range(4, 7): ws.cell(row=r, column=col).fill = _fill("FFFBEB")
        ws.row_dimensions[r].height = 16; r += 1
    blank(ws, r); r += 1

    hdr(ws, r, ["Rating","Std Size","Risk-Adj Size","Within 10-15% Cap","Example $100K / 7%",""]); r += 1
    for z_label, std_sz, adj_sz, cap_sz, example in [
        ("TRIM",                  "—",    "—",              "Trim to core 3-5%",       "—"),
        (f"HOLD <- NOW" if CURRENT_ZONE == "HOLD" else "HOLD",
                                  "0%",   "0%",             "Hold; no new capital",     "—"),
        ("GOOD ENTRY",            "30%",  f"{ADJ_GE_SZ}%",  f"~{ADJ_GE_SZ/100*7:.1f}% portfolio", f"${round(7000*ADJ_GE_SZ/100):,}"),
        ("ELITE BUY",             "50%",  f"{ADJ_EB_SZ}%",  f"~{ADJ_EB_SZ/100*7:.1f}% portfolio", f"${round(7000*ADJ_EB_SZ/100):,}"),
        ("GENERATIONAL",          "70%",  f"{ADJ_GEN_SZ}%", f"~{ADJ_GEN_SZ/100*7:.1f}% portfolio", f"${round(7000*ADJ_GEN_SZ/100):,}"),
        ("PUT YOUR LIFE SAVINGS", "100%", f"{ADJ_PLS_SZ}%", f"~{ADJ_PLS_SZ/100*7:.1f}% portfolio", f"${round(7000*ADJ_PLS_SZ/100):,}"),
    ]:
        base = z_label.replace(" <- NOW","")
        bg, _ = ZONE_COLORS.get(base, ("FFFFFF","000000"))
        is_cur = "NOW" in z_label or (CURRENT_ZONE == z_label)
        cells(ws, r, [z_label, std_sz, adj_sz, cap_sz, example, ""],
              bg=CURRENT_COLOR if is_cur else bg, bold=is_cur,
              aligns=["left","center","center","center","center",""]); r += 1
    blank(ws, r); r += 1

    sec(ws, r, f"SECTION 5b — STAGED ENTRY PLAN  "
               f"(HOLD zone: ${HOLD}–${TRIM}  |  Target re-entry: GE zone ${GE}–${HOLD})"); r += 1
    hdr(ws, r, ["Tranche","Entry Price","Size","Cumulative","Condition","Notes"]); r += 1
    for tranche, price, size, cum, cond, note, bg in [
        ("Re-add at GE zone",  f"~${GE}–${HOLD} (GOOD ENTRY)",    "2-3% portfolio", "5-7%",
         f"QQQ pulls back to GE ${GE}–${HOLD}; Mag-7 miss or rate scare",
         "Strong add zone — AI bear fully priced. Best QQQ entry level.", "DCFCE7"),
        ("Add at ELITE BUY",   f"~${EB}–${GE} (tech selloff)",    "1-2% portfolio", "7-8%",
         f"AI CapEx fears; rate spike; NDX toward 16,000",
         "Load on tech panic — maximum conviction add. Stay within 15% combined cap.", "BBF7D0"),
    ]:
        cells(ws, r, [tranche, price, size, cum, cond, note], bg=bg,
              aligns=["left","center","center","center","left","left"])
        ws.row_dimensions[r].height = 24; r += 1

    note_etf = ws.cell(row=r, column=1,
        value=(f"CURRENT: At ${CURRENT_PRICE} (HOLD zone), do NOT buy more QQQ. "
               f"Add at ${GE}–${HOLD} GOOD ENTRY zone. "
               f"HARD STOP ${HARD_STOP}: Dot-com style collapse. Exit optional — tech always recovers long-term. "
               f"COMBINED CAP: SPY + QQQ combined max 15% of portfolio. Never exceed."))
    note_etf.font = Font(name="Times New Roman", bold=True, italic=True, size=9, color="1F4E79")
    note_etf.fill = _fill("EFF6FF")
    note_etf.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    note_etf.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 28; r += 1
    blank(ws, r); r += 1

    sec(ws, r, "SECTION 6 — EXIT TARGETS  (ETF: exits are trims, not full sells)"); r += 1
    hdr(ws, r, ["Exit","Price","Action","Condition","",""]); r += 1
    for exit_name, price, action, hold, bg in [
        ("Trim at Bull",  f"${TRIM}+",        "Trim 15-25% of QQQ",      "NDX 21,500 bull case realized; reduce tech concentration",    "FEF9C3"),
        ("Full Reassess", f"${TRIM+20}+",     "Re-underwrite QQQ",        "NDX 22,000+; extreme tech overvaluation; reduce to core 3%",  "FEF3C7"),
        ("Core Hold",     "Always",            "Never below 3-5%",         "QQQ is tech anchor — maintain minimum tech exposure baseline", "DBEAFE"),
    ]:
        cells(ws, r, [exit_name, price, action, hold, "", ""], bg=bg,
              aligns=["left","center","left","left","",""])
        ws.row_dimensions[r].height = 20; r += 1
    blank(ws, r); r += 1

    sec(ws, r, "SECTION 7 — THESIS MONITORING CHECKLIST  (Review quarterly)"); r += 1
    hdr(ws, r, ["Metric","Threshold","Status","Last Checked","",""]); r += 1
    CHECK_BG = {"Green": "DCFCE7", "Watch": "FEF9C3", "Red": "FECACA"}
    for metric, threshold, status, status_key, checked in [
        ("Mag-7 EPS Growth (consensus)",     "> 0% YoY",           "+12-15% consensus — intact",           "Green", DATE),
        ("AI CapEx Direction",               "Growing or stable",  "All hyperscalers guiding higher CapEx", "Green", DATE),
        ("NDX Forward P/E",                  "< 30x",              "~26-28x — elevated but manageable",     "Watch", DATE),
        ("Antitrust / Regulatory",           "No structural breakup", "Ongoing cases; no breakup YET",     "Watch", DATE),
        ("Fed Funds Rate (2026 path)",       "< 5% by year-end",   "Expected 4.5% by Dec 2026 (2 cuts)",   "Green", DATE),
        ("AI Monetization Evidence",         "> 0% AI revenue",    "MSFT/GOOG/AMZN showing AI revenue",    "Green", DATE),
    ]:
        bg = CHECK_BG.get(status_key, "FFFFFF")
        icon = "GRN" if status_key == "Green" else ("WRN" if status_key == "Watch" else "RED")
        cells(ws, r, [metric, threshold, f"[{icon}] {status}", checked, "", ""], bg=bg,
              aligns=["left","center","center","center","",""]); r += 1

    summ = ws.cell(row=r, column=1,
        value="Current: 4/6 green, 2/6 watch. Thesis intact. "
              "Monitor Mag-7 earnings revisions and AI CapEx guidance. "
              "Thesis break = AI CapEx write-off + Mag-7 EPS -10%+ → QQQ tests GOOD ENTRY $379.")
    summ.font = Font(name="Times New Roman", bold=True, size=10)
    summ.fill = _fill("DCFCE7"); summ.alignment = Alignment(horizontal="left", vertical="center")
    summ.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 18; r += 1
    blank(ws, r); r += 1

    foot = ws.cell(row=r, column=1,
        value=(f"Update quarterly or after major Mag-7 earnings, FOMC decisions, or antitrust developments. "
               f"Re-score when: AI CapEx guidance turns negative, antitrust structural remedy announced, "
               f"or NDX P/E exceeds 32x. "
               f"TRIM ${TRIM}  HOLD ${HOLD}  GE ${GE}  EB ${EB}  GEN ${GEN}  STOP ${HARD_STOP}. "
               f"Combined SPY+QQQ max 15%. Cross-ref: QQQ_Buying_Entries_2026-05-29.md"))
    foot.font = Font(name="Times New Roman", italic=True, size=9, color="6B7280")
    foot.fill = _fill("F9FAFB"); foot.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 16


def main():
    if not os.path.exists(WORKBOOK):
        print(f"ERROR: {WORKBOOK} not found — run build_dcf.py first."); return
    wb = openpyxl.load_workbook(WORKBOOK)
    if SHEET_NAME in wb.sheetnames:
        del wb[SHEET_NAME]
    ws = wb.create_sheet(SHEET_NAME)
    build_sheet(ws)
    wb.save(WORKBOOK)
    print(f"Buying Entries sheet -> {WORKBOOK}")
    print(f"\nRisk Profile (QQQ Tier 5 ETF):")
    print(f"  ST Score: {ST_SCORE:.2f}/5  ({risk_label(ST_SCORE)})  -> {round(SIZE_MULT*100)}% of std sizing")
    print(f"  LT Score: {LT_SCORE:.2f}/5  ({risk_label(LT_SCORE)})  -> {ZONE_DISC*100:.2f}% zone discount")
    print(f"  MoS Multiplier: {MOS_MULT:.4f}")
    print(f"\nZone formulas (Tier 5 — 100% Strategist):")
    print(f"  TRIM:         1.00 × ${STREET_HIGH} = ${TRIM_S} -> ×{MOS_MULT:.4f} = ${TRIM}")
    print(f"  HOLD:         1.00 × ${STREET_BASE}  = ${HOLD_S} -> ×{MOS_MULT:.4f} = ${HOLD}")
    print(f"  GOOD ENTRY:   1.00 × ${STREET_BEAR}  = ${GE_S}   -> ×{MOS_MULT:.4f} = ${GE}")
    print(f"  ELITE BUY:    1.00 × ${AS1}           = ${EB_S}   -> ×{MOS_MULT:.4f} = ${EB}")
    print(f"  GENERATIONAL: 1.00 × ${AS2}           = ${GEN_S}  -> ×{MOS_MULT:.4f} = ${GEN}")
    print(f"  HARD STOP:    ${HARD_STOP} (dot-com style crash)")
    print(f"\nCurrent price: ${CURRENT_PRICE}  ->  Zone: {CURRENT_ZONE}")
    print(f"\nMAX POSITION: 10-15% combined SPY+QQQ (broad market ETF anchors)")


if __name__ == "__main__":
    main()
