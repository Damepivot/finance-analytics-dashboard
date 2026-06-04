#!/usr/bin/env python3
"""
SPY add_buying_entries_tab.py  (Tier 5 No-DCF — 100% Macro/Strategist / 0% DCF)
Chain: strategist inputs -> W_A=1.00 blend -> risk discount -> operative zones
Tier 5 ETF: broad market anchor; max 10-15% portfolio position
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "SPY_DCF_Model.xlsx"
SHEET_NAME = "Buying Entries"

# -- Inputs ------------------------------------------------------------------
TICKER        = "SPY"
DATE          = "May 29, 2026"

try:
    import yfinance as yf
    spy_price = yf.Ticker("SPY").fast_info.last_price
    if not spy_price or spy_price <= 0:
        spy_price = 588.0
except Exception:
    spy_price = 588.0

CURRENT_PRICE = round(spy_price, 2)

# Strategist targets (wall street S&P 500 → SPY ÷ 10.5)
STREET_HIGH      = 648   # S&P 6800 → SPY $648
STREET_BASE      = 581   # S&P 6100 → SPY $581
STREET_BEAR      = 476   # S&P 5000 → SPY $476
STREET_HIGH_FIRM = "Wall Street Bull (Goldman BofA, JPM consensus)"
STREET_LOW_FIRM  = "Wall Street Bear (Morgan Stanley bear case)"

# Tier 5 ETF: W_A = 1.00, W_D = 0.00
W_A = 1.00; W_D = 0.00

# -- Step 1: Standard zones (Tier 5: 100% strategist) -----------------------
AS1  = round(STREET_BEAR * 0.75)   # 476 × 0.75 = 357
AS2  = round(STREET_BEAR * 0.55)   # 476 × 0.55 = 262

TRIM_S = round(W_A * STREET_HIGH)   # 648
HOLD_S = round(W_A * STREET_BASE)   # 581
GE_S   = round(W_A * STREET_BEAR)   # 476
EB_S   = round(W_A * AS1)           # 357
GEN_S  = round(W_A * AS2)           # 262

# -- Step 2: Risk profile ----------------------------------------------------
ST_FACTORS = [
    ("Index Volatility (VIX)",        2, "VIX ~15-18; moderate regime; diversified 503 stocks dampens single-stock volatility"),
    ("Macro Guidance Clarity",        2, "Fed guidance improving; 2 cuts base case; tariff partial resolution"),
    ("Sector Concentration Risk",     2, "Mag-7 ~35% of S&P — elevated but still 503-stock diversification buffer"),
    ("Balance Sheet / Leverage",      1, "N/A for index ETF; aggregate S&P 500 balance sheet is robust"),
    ("Near-Term Event Risk",          3, "FOMC Jun 18, PCE Jun 27, Jobs Jul 2, Q2 earnings season Jul 2026"),
]
LT_FACTORS = [
    ("Moat Width / Track Record",     1, "US equity market 150-year compounding track record — strongest structural moat"),
    ("Competitive Position",          1, "S&P 500 = US economy; self-renewing index; secular growth engine"),
    ("Industry Structure",            1, "Secular growth: capitalism, innovation, productivity — long-run positive bias"),
    ("Management / ETF Governance",   1, "State Street passive mandate; negligible governance risk; lowest cost structure"),
    ("Structural Tail Risk",          2, "Geopolitical shock, dollar debasement, 2008-style systemic event — low but non-zero"),
]

ST_SCORE = sum(f[1] for f in ST_FACTORS) / len(ST_FACTORS)   # 2.0
LT_SCORE = sum(f[1] for f in LT_FACTORS) / len(LT_FACTORS)   # 1.2

ZONE_DISC = (LT_SCORE - 1) / 4 * 0.35      # (0.2/4) × 0.35 = 0.0175
MOS_MULT  = 1 - ZONE_DISC                    # 0.9825
SIZE_MULT = 1 - (ST_SCORE - 1) / 4 * 0.65   # 1 - (1.0/4 × 0.65) = 0.8375

def risk_label(score):
    if score <= 1.5: return "Minimal"
    if score <= 2.0: return "Low"
    if score <= 2.5: return "Moderate-Low"
    if score <= 3.0: return "Moderate"
    if score <= 3.5: return "Moderate-High"
    if score <= 4.0: return "High"
    if score <= 4.5: return "Very High"
    return "Speculative"

# -- Step 3: Risk-adjusted operative zones -----------------------------------
TRIM = round(TRIM_S * MOS_MULT)   # 637
HOLD = round(HOLD_S * MOS_MULT)   # 571
GE   = round(GE_S   * MOS_MULT)   # 468
EB   = round(EB_S   * MOS_MULT)   # 351
GEN  = round(GEN_S  * MOS_MULT)   # 257
HARD_STOP = 210

# Current zone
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

# Position sizing: SPY/QQQ = 10-15% max (broad market ETF)
MAX_POSITION_PCT = 12.5   # midpoint of 10-15%
ADJ_GE_SZ  = round(30 * SIZE_MULT)    # ~25%
ADJ_EB_SZ  = round(50 * SIZE_MULT)    # ~42%
ADJ_GEN_SZ = round(70 * SIZE_MULT)    # ~59%
ADJ_PLS_SZ = round(100 * SIZE_MULT)   # ~84%

# -- Style helpers -----------------------------------------------------------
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

# -- Sheet builder -----------------------------------------------------------
def build_sheet(ws):
    widths = [36, 16, 16, 22, 14, 36]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    r = 1

    # Title
    t = ws.cell(row=r, column=1,
                value=f"{TICKER} — RISK-ADJUSTED BUYING ENTRIES  (Tier 5 — No-DCF  |  Broad Market ETF Anchor)")
    t.font = Font(name="Times New Roman", bold=True, size=14, color="FFFFFF")
    t.fill = _fill("111827")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 28; r += 1

    s = ws.cell(row=r, column=1,
        value=(f"{DATE}  |  Tier 5 — 100% Macro/Strategist / 0% DCF  |  SPDR S&P 500 ETF  |  ~503 Holdings  |  "
               f"LT Risk: {LT_SCORE:.1f}/5 ({risk_label(LT_SCORE)})  |  "
               f"ST Risk: {ST_SCORE:.1f}/5 ({risk_label(ST_SCORE)})  |  "
               f"Current: ${CURRENT_PRICE}"))
    s.font = Font(name="Times New Roman", size=10, color="FFFFFF")
    s.fill = _fill("1F2937")
    s.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 16; r += 1

    # ETF position note
    etf_note = ws.cell(row=r, column=1,
        value=("ETF POSITION SIZING: SPY and QQQ are portfolio anchors — max 10-15% combined allocation. "
               "Unlike individual stocks, broad market ETFs provide built-in diversification. "
               "SPY = S&P 500 tracking ETF. Buy on macro dips; never trade actively."))
    etf_note.font = Font(name="Times New Roman", bold=True, size=10, color="1F4E79")
    etf_note.fill = _fill("EFF6FF")
    etf_note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    etf_note.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 28; r += 1

    blank(ws, r); r += 1

    # -- RISK PROFILE --------------------------------------------------------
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
        score_color_st = "166534" if st[1] <= 2 else ("854D0E" if st[1] <= 3 else "7F1D1D")
        score_color_lt = "166534" if lt[1] <= 2 else ("854D0E" if lt[1] <= 3 else "7F1D1D")
        for col, (val, bg, sc) in enumerate([
            (st[0], bg_st, None), (st[1], bg_st, score_color_st), (st[2], bg_st, None),
            (lt[0], bg_lt, None), (lt[1], bg_lt, score_color_lt), (lt[2], bg_lt, None),
        ], 1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name="Times New Roman", bold=(col in (2,5)), size=10,
                          color=sc if sc else "000000")
            c.fill = _fill(bg)
            c.alignment = Alignment(
                horizontal="center" if col in (2,5) else "left",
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

    # -- SECTION 0: BLENDING FRAMEWORK ----------------------------------------
    sec(ws, r, "SECTION 0 — BLENDING FRAMEWORK  (Tier 5 No-DCF — 100% Macro/Strategist / 0% DCF)"); r += 1
    hdr(ws, r, ["Input","Value","Source","","",""]); r += 1
    blend_rows = [
        ("Tier",               "Tier 5 — No-DCF / Index ETF",     "SPY: index ETF; no individual company DCF; purely macro-driven"),
        ("Analyst Weight",     "100% (W_A = 1.00)",               "100% strategist — S&P 500 year-end targets from Wall Street macro research"),
        ("DCF Weight",         "0% (W_D = 0.00)",                  "Zero DCF — index ETF has no standalone free cash flows to discount"),
        ("Street High",        f"${STREET_HIGH}",                   STREET_HIGH_FIRM),
        ("Street Base",        f"${STREET_BASE}",                   "S&P 6,100 consensus base case → SPY $581"),
        ("Street Bear",        f"${STREET_BEAR}",                   STREET_LOW_FIRM),
        ("Conversion Ratio",   "S&P 500 ÷ 10.5 = SPY",            "Approximate ratio as of May 2026"),
        ("Max Position",       "10–15% of Portfolio",               "Broad market ETF — portfolio anchor; higher than individual stocks"),
    ]
    for lbl, val, src in blend_rows:
        cells(ws, r, [lbl, val, src, "", "", ""],
              aligns=["left","center","left","","",""])
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 1: ZONE BOUNDARY CALCULATIONS --------------------------------
    sec(ws, r, f"SECTION 1 — ZONE BOUNDARY CALCULATIONS  "
               f"(100% Strategist × {MOS_MULT:.4f} risk multiplier = {ZONE_DISC*100:.2f}% zone discount)"); r += 1
    hdr(ws, r, ["Boundary","Formula","Standard (100% Strategist)","× Risk Mult","Risk-Adjusted","Derivation"]); r += 1

    bnd_rows = [
        ("TRIM line",
         f"1.00 × ${STREET_HIGH}",
         TRIM_S, TRIM, "TRIM",
         f"S&P 6,800 → SPY ${STREET_HIGH} × {MOS_MULT:.4f} = ${TRIM}"),
        ("HOLD line",
         f"1.00 × ${STREET_BASE}",
         HOLD_S, HOLD, "HOLD",
         f"S&P 6,100 → SPY ${STREET_BASE} × {MOS_MULT:.4f} = ${HOLD}"),
        ("GOOD ENTRY line",
         f"1.00 × ${STREET_BEAR}",
         GE_S, GE, "GOOD ENTRY",
         f"S&P 5,000 → SPY ${STREET_BEAR} × {MOS_MULT:.4f} = ${GE}"),
        ("ELITE BUY line",
         f"1.00 × (${STREET_BEAR} × 0.75)",
         EB_S, EB, "ELITE BUY",
         f"${STREET_BEAR} × 0.75 = ${AS1} → × {MOS_MULT:.4f} = ${EB}"),
        ("GENERATIONAL line",
         f"1.00 × (${STREET_BEAR} × 0.55)",
         GEN_S, GEN, "GENERATIONAL",
         f"${STREET_BEAR} × 0.55 = ${AS2} → × {MOS_MULT:.4f} = ${GEN}"),
    ]
    for lbl, formula, std, adj, zone, deriv in bnd_rows:
        bg, _ = ZONE_COLORS.get(zone, ("FFFFFF","000000"))
        cells(ws, r, [lbl, formula, f"${std}", f"×{MOS_MULT:.4f}", f"${adj}", deriv],
              bg=bg, aligns=["left","left","center","center","center","left"])
        r += 1

    blank(ws, r); r += 1

    hdr(ws, r, ["Hard Stop",
                "2008-style crash scenario floor",
                f"${HARD_STOP}",
                "—",
                f"${HARD_STOP}",
                "S&P ~2,200. Exit full position. Systemic financial crisis — not normal bear market."],
        bg="7F1D1D", fg="FFFFFF"); r += 1

    blank(ws, r); r += 1

    # -- SECTION 2: PRICE ANCHOR MAP ------------------------------------------
    sec(ws, r, "SECTION 2 — PRICE ANCHOR MAP  (descending)"); r += 1

    map_lines = [
        (STREET_HIGH,  f"Wall Street Bull Target (S&P 6,800)",                                               "FFFDE7", False),
        (TRIM,         f"TRIM line  (1.00 × ${STREET_HIGH}) × {MOS_MULT:.4f}",                              "FEF9C3", False),
        (None,         "--- --- --- --- --- --- --- --- ---",                                                 "F5F5F5", False),
        (HOLD,         f"HOLD line  (1.00 × ${STREET_BASE}) × {MOS_MULT:.4f}",                              "DBEAFE", False),
        (STREET_BASE,  f"Wall Street Base Target (S&P 6,100)",                                               "E8EEF9", False),
        (None,         "--- --- --- --- --- --- --- --- ---",                                                 "F5F5F5", False),
        (CURRENT_PRICE,f"★ CURRENT PRICE  →  {CURRENT_ZONE}  (${round(CURRENT_PRICE-HOLD,2):.2f} above HOLD; ${round(TRIM-CURRENT_PRICE,2):.2f} below TRIM)", "4ADE80", True),
        (None,         "--- --- --- --- --- --- --- --- ---",                                                 "F5F5F5", False),
        (GE,           f"GOOD ENTRY line  (1.00 × ${STREET_BEAR}) × {MOS_MULT:.4f}",                        "DCFCE7", False),
        (STREET_BEAR,  f"Wall Street Bear Target (S&P 5,000)",                                               "E8F5E9", False),
        (None,         "--- --- --- --- --- --- --- --- ---",                                                 "F5F5F5", False),
        (EB,           f"ELITE BUY line  (1.00 × (${STREET_BEAR} × 0.75)) × {MOS_MULT:.4f}",               "BBF7D0", False),
        (GEN,          f"GENERATIONAL line  (1.00 × (${STREET_BEAR} × 0.55)) × {MOS_MULT:.4f}",            "FED7AA", False),
        (HARD_STOP,    f"HARD STOP  (2008-style crash floor — S&P ~2,200 equivalent)",                      "FCA5A5", False),
    ]

    for price_val, desc, bg, is_current in map_lines:
        if price_val is None:
            cells(ws, r, [desc, "", "", "", "", ""],
                  bg=bg, aligns=["left","","","","",""])
            ws.row_dimensions[r].height = 10
        else:
            price_str = f"${price_val}"
            cells(ws, r, [desc, price_str, "", "", "", ""],
                  bg=bg, bold=is_current, aligns=["left","center","","","",""])
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 3: CONVICTION ZONE MAP ---------------------------------------
    sec(ws, r, "SECTION 3 — CONVICTION ZONE MAP  (risk-adjusted operative ranges)"); r += 1
    hdr(ws, r, ["Rating","Risk-Adj. Range","Std. Range","Position Size","Trigger","Today"]); r += 1

    zone_rows = [
        ("TRIM",         f">= ${TRIM}",         f">= ${TRIM_S}",       "Trim 25-50%",
         "S&P 6,800 — stretched; strategist bull case hit",             ""),
        ("HOLD",         f"${HOLD}–${TRIM}",    f"${HOLD_S}–${TRIM_S}", "0% new buys",
         "Fully valued — hold existing; no new capital",                f"<- ${CURRENT_PRICE}" if CURRENT_ZONE == "HOLD" else ""),
        ("GOOD ENTRY",   f"${GE}–${HOLD}",      f"${GE_S}–${HOLD_S}",  f"{ADJ_GE_SZ}% of max (10-15%)",
         "S&P 5,000–6,100 range; macro pullback entry",                 f"<- ${CURRENT_PRICE}" if CURRENT_ZONE == "GOOD ENTRY" else ""),
        ("ELITE BUY",    f"${EB}–${GE}",        f"${EB_S}–${GE_S}",    f"{ADJ_EB_SZ}% of max (10-15%)",
         "Bear scenario; recession fears; strong add zone",             ""),
        ("GENERATIONAL", f"${GEN}–${EB}",       f"${GEN_S}–${EB_S}",   f"{ADJ_GEN_SZ}% of max (10-15%)",
         "Deep crash; S&P below 2,800; maximum accumulation",          ""),
        ("PUT YOUR LIFE SAVINGS", f"<= ${GEN}", f"<= ${GEN_S}",        f"{ADJ_PLS_SZ}% of max (10-15%)",
         "Crisis level; still cap at 15% max — index ETF",             ""),
    ]
    for z in zone_rows:
        bg, _ = ZONE_COLORS.get(z[0], ("FFFFFF","000000"))
        is_cur = CURRENT_ZONE in z[0]
        cells(ws, r, list(z), bg=CURRENT_COLOR if is_cur else bg, bold=is_cur,
              aligns=["left","center","center","center","left","center"])
        ws.row_dimensions[r].height = 18 if is_cur else 16
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 4: CURRENT RATING --------------------------------------------
    sec(ws, r, "SECTION 4 — CURRENT RATING"); r += 1
    hdr(ws, r, ["Field","Value","","","",""], bg="4ADE80" if CURRENT_ZONE == "GOOD ENTRY" else "DBEAFE", fg="000000"); r += 1

    for lbl_txt, val in [
        ("Current Price",  f"${CURRENT_PRICE}  |  52W Range: ~$480–$613"),
        ("Current Rating", f"{CURRENT_ZONE}  (between HOLD ${HOLD} and TRIM ${TRIM})"),
        ("Risk-Adj. Zone", f"${HOLD} – ${TRIM}  (standard: ${HOLD_S} – ${TRIM_S})"),
        ("Rationale",
         (f"At ${CURRENT_PRICE}, SPY sits in the {CURRENT_ZONE} zone. "
          f"Fully valued relative to base case targets — no new buys here. "
          f"Soft landing base case supports ${HOLD}–${TRIM} range. "
          f"Add aggressively on pullbacks toward ${GE}–${HOLD} (GOOD ENTRY zone). "
          f"SPY is the portfolio anchor — size up to 10-15% on macro dislocations. "
          f"Key thesis drivers: Fed cutting cycle, earnings growth +8% YoY, AI productivity. "
          f"Thesis break: recession confirmed + earnings -15% → retest GOOD ENTRY ${GE}.")),
        ("ETF Rule",       "SPY is the PORTFOLIO ANCHOR. Never trim below 5-7% core holding regardless of zone."),
    ]:
        zone_bg = CURRENT_COLOR if CURRENT_ZONE == "GOOD ENTRY" else "DBEAFE"
        c1 = ws.cell(row=r, column=1, value=lbl_txt)
        c1.font = Font(name="Times New Roman", bold=True, size=10)
        c1.fill = _fill(zone_bg)
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c1.border = _bd()
        c2 = ws.cell(row=r, column=2, value=val)
        c2.font = Font(name="Times New Roman",
                       bold=(lbl_txt in ("Current Rating", "ETF Rule")), size=10)
        c2.fill = _fill(zone_bg)
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c2.border = _bd()
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        for col in range(3, 7):
            ws.cell(row=r, column=col).fill = _fill(zone_bg)
        ws.row_dimensions[r].height = 44 if lbl_txt == "Rationale" else 18
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 5: POSITION SIZING -------------------------------------------
    sec(ws, r, f"SECTION 5 — POSITION SIZING  "
               f"(Broad Market ETF — MAX 10-15% of Portfolio  |  ST Risk {ST_SCORE:.1f}/5 → {round(SIZE_MULT*100)}% of std sizing)"); r += 1

    hdr(ws, r, ["Input","Value","Notes","","",""], bg="6B7280"); r += 1
    for lbl_txt, val, note in [
        ("Portfolio Total Value ($)", "", "<- Enter your total portfolio value"),
        ("Target SPY Allocation (%)", "10–15%", "Core anchor: 10-15% of portfolio; not a trading position"),
        ("Full Position = Portfolio × 12.5%", "", "<- At midpoint 12.5%; range 10-15%"),
        ("Core (never trim below)", "5–7%", "Maintain minimum SPY exposure as market exposure baseline"),
    ]:
        c1 = ws.cell(row=r, column=1, value=lbl_txt)
        c1.font = Font(name="Times New Roman", bold=True, size=10)
        c1.fill = _fill("FEF9C3")
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c1.border = _bd()
        c2 = ws.cell(row=r, column=2, value=val)
        c2.font = Font(name="Times New Roman", size=10)
        c2.fill = _fill("FFFBEB")
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c2.border = _bd()
        c3 = ws.cell(row=r, column=3, value=note)
        c3.font = Font(name="Times New Roman", italic=True, size=9, color="6B7280")
        c3.fill = _fill("FFFBEB")
        c3.alignment = Alignment(horizontal="left", vertical="center")
        c3.border = _bd()
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        for col in range(4, 7): ws.cell(row=r, column=col).fill = _fill("FFFBEB")
        ws.row_dimensions[r].height = 16; r += 1

    blank(ws, r); r += 1

    hdr(ws, r, ["Rating","Std Size","Risk-Adj Size",
                "Within 10-15% Cap","Example $100K / 12.5%",""]); r += 1
    for z_label, std_sz, adj_sz, cap_sz, example in [
        ("TRIM",                  "—",    "—",              "Trim to core 5-7%",       "—"),
        (f"HOLD <- NOW" if CURRENT_ZONE == "HOLD" else "HOLD",
                                  "0%",   "0%",             "Hold; no new capital",     "—"),
        ("GOOD ENTRY",            "30%",  f"{ADJ_GE_SZ}%",  f"~{ADJ_GE_SZ/100*12.5:.1f}% portfolio", f"${round(12500*ADJ_GE_SZ/100):,}"),
        ("ELITE BUY",             "50%",  f"{ADJ_EB_SZ}%",  f"~{ADJ_EB_SZ/100*12.5:.1f}% portfolio", f"${round(12500*ADJ_EB_SZ/100):,}"),
        ("GENERATIONAL",          "70%",  f"{ADJ_GEN_SZ}%", f"~{ADJ_GEN_SZ/100*12.5:.1f}% portfolio", f"${round(12500*ADJ_GEN_SZ/100):,}"),
        ("PUT YOUR LIFE SAVINGS", "100%", f"{ADJ_PLS_SZ}%", f"~{ADJ_PLS_SZ/100*12.5:.1f}% portfolio", f"${round(12500*ADJ_PLS_SZ/100):,}"),
    ]:
        base = z_label.replace(" <- NOW","")
        bg, _ = ZONE_COLORS.get(base, ("FFFFFF","000000"))
        is_cur = "NOW" in z_label or (CURRENT_ZONE == z_label)
        cells(ws, r, [z_label, std_sz, adj_sz, cap_sz, example, ""],
              bg=CURRENT_COLOR if is_cur else bg, bold=is_cur,
              aligns=["left","center","center","center","center",""])
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 5b: STAGED ENTRY PLAN ----------------------------------------
    sec(ws, r, f"SECTION 5b — STAGED ENTRY PLAN  "
               f"(HOLD zone: ${HOLD}–${TRIM}  |  Target re-entry: GOOD ENTRY zone ${GE}–${HOLD})"); r += 1
    hdr(ws, r, ["Tranche","Entry Price","Size","Cumulative","Condition","Notes"]); r += 1

    for tranche, price, size, cum, cond, note, bg in [
        ("Re-add at GE zone",  f"~${GE}–${HOLD} (GOOD ENTRY)",    "3-5% portfolio", "10-12%",
         f"SPY pulls back to GOOD ENTRY zone ${GE}–${HOLD}; macro catalyst (rate cut, tariff deal)",
         "Ideal add zone — bears fully priced into S&P 5,000 scenario. High confidence.", "DCFCE7"),
        ("Add at ELITE BUY",   f"~${EB}–${GE} (recession fear)",   "2-3% portfolio", "12-15%",
         f"Recession fears drive S&P toward 4,000-5,000; SPY ${EB}–${GE}",
         "Add into recession panic — this is why you hold cash. S&P always recovers.", "BBF7D0"),
        ("Max add at GEN",     f"~${GEN}–${EB} (market crash)",    "1-2% portfolio", "15% max",
         f"Market crash — S&P below 3,000; SPY ${GEN}–${EB}",
         "Buy the crash. 2008-style opportunity. Keep powder dry below $257 for GEN zone.", "86EFAC"),
    ]:
        cells(ws, r, [tranche, price, size, cum, cond, note], bg=bg,
              aligns=["left","center","center","center","left","left"])
        ws.row_dimensions[r].height = 24; r += 1

    note_etf = ws.cell(row=r, column=1,
        value=(f"CURRENT POSITION: At ${CURRENT_PRICE} (HOLD zone), do NOT buy more. "
               f"Hold existing SPY. Target add zone: ${GE}–${HOLD}. "
               f"HARD STOP ${HARD_STOP}: 2008-level crisis. Exit is optional — SPY always recovers. "
               f"Preferred approach: hold through crashes, add on dips. Never market-time SPY exits."))
    note_etf.font = Font(name="Times New Roman", bold=True, italic=True, size=9, color="1F4E79")
    note_etf.fill = _fill("EFF6FF")
    note_etf.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    note_etf.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 28; r += 1

    blank(ws, r); r += 1

    # -- SECTION 6: EXIT TARGETS ----------------------------------------------
    sec(ws, r, "SECTION 6 — EXIT TARGETS  (ETF: exits are trims, not full sells)"); r += 1
    hdr(ws, r, ["Exit","Price","Action","Condition","",""]); r += 1
    for exit_name, price, action, hold, bg in [
        ("Trim at Bull",  f"${TRIM}+",        "Trim 15-25% of position",   "TRIM zone — strategist bull scenario realized; reduce above $637", "FEF9C3"),
        ("Full Reassess", f"${TRIM+25}+",     "Re-underwrite full position","S&P 7,000+; extreme overvaluation; consider reducing to core 5%", "FEF3C7"),
        ("Core Hold",     "Always",            "Never below 5-7%",          "SPY is portfolio anchor — always maintain minimum exposure",       "DBEAFE"),
    ]:
        cells(ws, r, [exit_name, price, action, hold, "", ""], bg=bg,
              aligns=["left","center","left","left","",""])
        ws.row_dimensions[r].height = 20; r += 1

    blank(ws, r); r += 1

    # -- SECTION 7: THESIS MONITORING CHECKLIST ---------------------------------
    sec(ws, r, "SECTION 7 — THESIS MONITORING CHECKLIST  (Review quarterly)"); r += 1
    hdr(ws, r, ["Metric","Threshold","Status","Last Checked","",""]); r += 1
    CHECK_BG = {"Green": "DCFCE7", "Watch": "FEF9C3", "Red": "FECACA"}
    for metric, threshold, status, status_key, checked in [
        ("S&P 500 Forward P/E",         "< 25x",                "~21-22x — acceptable",         "Green", DATE),
        ("S&P 500 EPS Growth (2026E)",   "> 0% YoY",             "+8% consensus — intact",       "Green", DATE),
        ("Fed Policy Trajectory",        "Cutting or neutral",   "2 cuts expected 2026 — base",  "Green", DATE),
        ("Recession Probability",        "< 30%",                "~20% per Bloomberg — watch",   "Watch", DATE),
        ("Tariff/Trade Escalation",      "No escalation",        "Partial resolution — ongoing", "Watch", DATE),
        ("Credit Spreads (HY)",          "< 500 bps spread",     "~350 bps — healthy",           "Green", DATE),
    ]:
        bg = CHECK_BG.get(status_key, "FFFFFF")
        icon = "GRN" if status_key == "Green" else ("WRN" if status_key == "Watch" else "RED")
        cells(ws, r, [metric, threshold, f"[{icon}] {status}", checked, "", ""], bg=bg,
              aligns=["left","center","center","center","",""])
        r += 1

    summ = ws.cell(row=r, column=1,
        value="Current: 4/6 green, 2/6 watch. Thesis intact. Monitor earnings revisions and Fed policy. "
              "Thesis break = recession confirmed + EPS -10%+ → SPY tests GOOD ENTRY zone $468.")
    summ.font = Font(name="Times New Roman", bold=True, size=10)
    summ.fill = _fill("DCFCE7")
    summ.alignment = Alignment(horizontal="left", vertical="center")
    summ.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 18; r += 1

    blank(ws, r); r += 1

    # Footer
    foot = ws.cell(row=r, column=1,
        value=(f"Update quarterly or after significant macro events (FOMC, jobs report, earnings season). "
               f"Re-score risk factors when: recession probability exceeds 30%, Fed pivots hawkish, or "
               f"S&P 500 EPS consensus revisions turn negative. "
               f"Cross-ref: SPY_Buying_Entries_2026-05-29.md  |  "
               f"TRIM ${TRIM}  HOLD ${HOLD}  GE ${GE}  EB ${EB}  GEN ${GEN}  STOP ${HARD_STOP}."))
    foot.font = Font(name="Times New Roman", italic=True, size=9, color="6B7280")
    foot.fill = _fill("F9FAFB")
    foot.alignment = Alignment(horizontal="left", vertical="center")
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
    print(f"\nRisk Profile (SPY Tier 5 ETF):")
    print(f"  ST Score: {ST_SCORE:.2f}/5  ({risk_label(ST_SCORE)})  -> {round(SIZE_MULT*100)}% of std sizing")
    print(f"  LT Score: {LT_SCORE:.2f}/5  ({risk_label(LT_SCORE)})  -> {ZONE_DISC*100:.2f}% zone discount")
    print(f"  MoS Multiplier: {MOS_MULT:.4f}")
    print(f"\nZone formulas (Tier 5 — 100% Strategist):")
    print(f"  TRIM:         1.00 × ${STREET_HIGH} = ${TRIM_S} -> ×{MOS_MULT:.4f} = ${TRIM}")
    print(f"  HOLD:         1.00 × ${STREET_BASE}  = ${HOLD_S} -> ×{MOS_MULT:.4f} = ${HOLD}")
    print(f"  GOOD ENTRY:   1.00 × ${STREET_BEAR}  = ${GE_S}   -> ×{MOS_MULT:.4f} = ${GE}")
    print(f"  ELITE BUY:    1.00 × ${AS1}          = ${EB_S}   -> ×{MOS_MULT:.4f} = ${EB}")
    print(f"  GENERATIONAL: 1.00 × ${AS2}          = ${GEN_S}  -> ×{MOS_MULT:.4f} = ${GEN}")
    print(f"  HARD STOP:    ${HARD_STOP} (2008-style crash floor)")
    print(f"\nCurrent price: ${CURRENT_PRICE}  ->  Zone: {CURRENT_ZONE}")
    print(f"  ${round(CURRENT_PRICE - HOLD, 2)} above HOLD line (${HOLD})")
    print(f"  ${round(TRIM - CURRENT_PRICE, 2)} below TRIM line (${TRIM})")
    print(f"\nMAX POSITION: 10-15% of portfolio (broad market ETF anchor)")


if __name__ == "__main__":
    main()
