#!/usr/bin/env python3
"""
SMH add_buying_entries_tab.py  (Tier 5 ETF — 100% Analyst/Technical / 0% DCF)
VanEck Semiconductor ETF — AI CapEx cycle positioning
Chain: analyst inputs -> W_A=1.00 blend -> risk discount -> operative zones
Tier 5: ETF / No single revenue model; max 3-5% portfolio position
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "SMH_DCF_Model.xlsx"
SHEET_NAME = "Buying Entries"

# -- Inputs ------------------------------------------------------------------
TICKER        = "SMH"
DATE          = "May 29, 2026"

try:
    import yfinance as yf
    _price = yf.Ticker("SMH").fast_info.last_price
    CURRENT_PRICE = round(float(_price), 2) if _price and float(_price) > 10 else 245.00
except Exception:
    CURRENT_PRICE = 245.00

STREET_HIGH = 300; STREET_HIGH_FIRM = "Goldman Sachs / Needham (May 2026)"
STREET_AVG  = 255
STREET_LOW  = 185; STREET_LOW_FIRM  = "Bear case — export control escalation scenario"

# Tier 5: W_A = 1.00, W_D = 0.00 — no DCF (ETF)
W_A = 1.00; W_D = 0.00
DCF_BULL = None
DCF_BASE = None
DCF_BEAR = None

# -- Step 1: Blended standard zones (Tier 5: 100% analyst) ------------------
AS1  = round(STREET_LOW * 0.75)   # 185 x 0.75 = 139
AS2  = round(STREET_LOW * 0.55)   # 185 x 0.55 = 102

TRIM_S = round(W_A * STREET_HIGH)    # 300
HOLD_S = round(W_A * STREET_AVG)     # 255
GE_S   = round(W_A * STREET_LOW)     # 185
EB_S   = round(W_A * AS1)            # 139
GEN_S  = round(W_A * AS2)            # 102

# -- Step 2: Risk profile ----------------------------------------------------
# ST Risk factors (1-5 scale; lower = better)
ST_FACTORS = [
    ("Earnings consistency (top holdings)", 2, "NVDA/AVGO/TSM earnings generally stable; MU cyclical — avg = good consistency"),
    ("Guidance / forward visibility",       2, "AI CapEx visibility 12+ months; NVDA guidance quality high; inventory clearing"),
    ("Concentration risk (NVDA ~25%)",      3, "Single holding ~25% weight = concentrated; diversified vs individual stock"),
    ("Balance sheet (N/A for ETF)",         2, "ETF structure — no corporate debt; holdings have strong balance sheets overall"),
    ("Near-term risk (export controls)",    3, "US-China export control escalation is ongoing binary risk; China tariff overhang"),
]

# LT Risk factors (1-5 scale; lower = better)
LT_FACTORS = [
    ("Moat / structural demand",            2, "Semiconductor structural demand for AI/chips is secular; strong moat for leading fabless/foundry"),
    ("Competitive position",                2, "NVDA GPU dominance; TSMC foundry monopoly; ASML EUV monopoly — leaders are well-positioned"),
    ("Industry structure (AI/chips)",       1, "Secular AI/chips demand — best long-term industry structure; AI data centers are decade-long buildout"),
    ("Management quality (N/A for ETF)",   2, "ETF — no single management team; VanEck index methodology is passive and systematic"),
    ("Structural tail risk",               3, "China/Taiwan geopolitical risk; export control binary; Moore's Law physical limits long-term"),
]

ST_SCORE = sum(f[1] for f in ST_FACTORS) / len(ST_FACTORS)   # (2+2+3+2+3)/5 = 2.4
LT_SCORE = sum(f[1] for f in LT_FACTORS) / len(LT_FACTORS)   # (2+2+1+2+3)/5 = 2.0

# Zone Discount = (LT - 1) / 4 x 35%
ZONE_DISC = (LT_SCORE - 1) / 4 * 0.35      # (1.0/4) x 0.35 = 0.0875 = 8.75%
MOS_MULT  = 1 - ZONE_DISC                    # 0.9125

# Size Multiplier = 1 - (ST - 1) / 4 x 0.65
SIZE_MULT = 1 - (ST_SCORE - 1) / 4 * 0.65   # 1 - (1.4/4 x 0.65) = 1 - 0.2275 = 0.7725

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
TRIM = round(TRIM_S * MOS_MULT)   # 300 x 0.9125 = 274
HOLD = round(HOLD_S * MOS_MULT)   # 255 x 0.9125 = 233
GE   = round(GE_S   * MOS_MULT)   # 185 x 0.9125 = 169
EB   = round(EB_S   * MOS_MULT)   # 139 x 0.9125 = 127
GEN  = round(GEN_S  * MOS_MULT)   # 102 x 0.9125 = 93

HARD_STOP = 75  # catastrophic AI CapEx collapse; mass ETF redemptions

# Current zone determination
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

# Position sizing — Tier 5 ETF: max 3-5% (higher than single-stock Tier 5 due to diversification)
MAX_POSITION_PCT = 5.0
BASE_SIZE = 5.0  # % of portfolio as full position
ADJ_GE_SZ  = round(30 * SIZE_MULT, 1)
ADJ_EB_SZ  = round(50 * SIZE_MULT, 1)
ADJ_GEN_SZ = round(70 * SIZE_MULT, 1)
ADJ_PLS_SZ = round(100 * SIZE_MULT, 1)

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
    t = ws.cell(row=r, column=1, value=f"{TICKER} — RISK-ADJUSTED BUYING ENTRIES  (Tier 5 ETF — AI CapEx Cycle)")
    t.font = Font(name="Times New Roman", bold=True, size=14, color="FFFFFF")
    t.fill = _fill("111827")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 28; r += 1

    s = ws.cell(row=r, column=1,
        value=f"{DATE}  |  Tier 5 ETF — 100% Analyst/Technical / 0% DCF  |  VanEck Semiconductor ETF  |  "
              f"LT Risk: {LT_SCORE:.1f}/5 ({risk_label(LT_SCORE)})  |  "
              f"ST Risk: {ST_SCORE:.1f}/5 ({risk_label(ST_SCORE)})  |  "
              f"Current: ${CURRENT_PRICE}")
    s.font = Font(name="Times New Roman", size=10, color="FFFFFF")
    s.fill = _fill("1F2937")
    s.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 16; r += 1

    # ETF note banner
    warn = ws.cell(row=r, column=1,
        value="ETF POSITION NOTE — SMH is a diversified semiconductor ETF (25 holdings). Max 3-5% of portfolio. "
              "No individual company thesis; monitor macro factors: AI CapEx trajectory, NVDA revenue growth, "
              "US-China export control status, semiconductor inventory cycle, HBM supply/demand. "
              "Primary risk: NVDA ~25% weight concentration + export control binary.")
    warn.font = Font(name="Times New Roman", bold=True, size=10, color="1E3A5F")
    warn.fill = _fill("EFF6FF")
    warn.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    warn.border = _bd()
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
                f"{ZONE_DISC*100:.2f}%  (= (LT-1)/4 x 35%)",
                "", "MoS Multiplier",
                f"{MOS_MULT:.4f}",
                f"Size Mult: {SIZE_MULT:.4f}  ->  ~{round(SIZE_MULT*100)}% of std sizing  (ETF max: 3-5% position)"],
        bg="1E3A5F", fg="FFFFFF"); r += 1

    blank(ws, r); r += 1

    # -- SECTION 0: BLENDING FRAMEWORK ----------------------------------------
    sec(ws, r, "SECTION 0 — BLENDING FRAMEWORK  (Tier 5 ETF — 100% Analyst/Technical / 0% DCF)"); r += 1
    hdr(ws, r, ["Input","Value","Source","","",""]); r += 1
    blend_rows = [
        ("Tier",               "Tier 5 — ETF / No Traditional DCF",   "ETF: no single revenue model; 25 holdings; analyst/technical only"),
        ("Analyst Weight",     "100% (W_A = 1.00)",                    "100% analyst/technical — no DCF anchor for an index ETF"),
        ("DCF Weight",         "0% (W_D = 0.00)",                      "Zero DCF weight — no single company cash flow to discount"),
        ("Street High",        f"${STREET_HIGH}",                       STREET_HIGH_FIRM),
        ("Street Average",     f"${STREET_AVG}",                        "Blended consensus from ~16 firm sector outlooks (May 2026)"),
        ("Street Low",         f"${STREET_LOW}",                        STREET_LOW_FIRM),
        ("DCF Bull",           "N/A — ETF Structure",                   "No single company DCF; valuation via AI CapEx cycle analysis"),
        ("DCF Base",           "N/A — ETF Structure",                   "See 'DCF' sheet for Scenario Analysis"),
        ("DCF Bear",           "N/A — ETF Structure",                   "Hard floor: NAV of semiconductor holdings in bear scenario ~$75"),
        ("Max Position",       "3-5% of Portfolio",                     "TIER 5 ETF — higher than single Tier 5 stock due to diversification"),
    ]
    for lbl, val, src in blend_rows:
        cells(ws, r, [lbl, val, src, "", "", ""],
              aligns=["left","center","left","","",""])
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 1: ZONE BOUNDARY CALCULATIONS --------------------------------
    sec(ws, r, f"SECTION 1 — ZONE BOUNDARY CALCULATIONS  "
               f"(100% Analyst x {MOS_MULT:.4f} risk multiplier = {ZONE_DISC*100:.2f}% zone discount)"); r += 1
    hdr(ws, r, ["Boundary","Formula","Standard (100% Analyst)","x Risk Mult","Risk-Adjusted","Derivation"]); r += 1

    bnd_rows = [
        ("TRIM line",
         f"1.00 x ${STREET_HIGH}",
         TRIM_S, TRIM, "TRIM",
         f"=${STREET_HIGH} x {W_A:.2f} = ${TRIM_S} -> x{MOS_MULT:.4f} = ${TRIM}"),
        ("HOLD line",
         f"1.00 x ${STREET_AVG}",
         HOLD_S, HOLD, "HOLD",
         f"=${STREET_AVG} x {W_A:.2f} = ${HOLD_S} -> x{MOS_MULT:.4f} = ${HOLD}"),
        ("GOOD ENTRY line",
         f"1.00 x ${STREET_LOW}",
         GE_S, GE, "GOOD ENTRY",
         f"=${STREET_LOW} x {W_A:.2f} = ${GE_S} -> x{MOS_MULT:.4f} = ${GE}"),
        ("ELITE BUY line",
         f"1.00 x (${STREET_LOW} x 0.75)",
         EB_S, EB, "ELITE BUY",
         f"=${STREET_LOW} x 0.75 = ${AS1} -> x{MOS_MULT:.4f} = ${EB}"),
        ("GENERATIONAL line",
         f"1.00 x (${STREET_LOW} x 0.55)",
         GEN_S, GEN, "GENERATIONAL",
         f"=${STREET_LOW} x 0.55 = ${AS2} -> x{MOS_MULT:.4f} = ${GEN}"),
    ]
    for lbl, formula, std, adj, zone, deriv in bnd_rows:
        bg, _ = ZONE_COLORS.get(zone, ("FFFFFF","000000"))
        cells(ws, r, [lbl, formula, f"${std}", f"x{MOS_MULT:.4f}", f"${adj}", deriv],
              bg=bg, aligns=["left","left","center","center","center","left"])
        r += 1

    blank(ws, r); r += 1

    hdr(ws, r, ["Hard Stop",
                "AI CapEx catastrophic collapse / mass ETF redemptions",
                f"${HARD_STOP}",
                "—",
                f"${HARD_STOP}",
                "Exit full ETF position. Multiple top holdings at 52W lows. Thesis broken."],
        bg="7F1D1D", fg="FFFFFF"); r += 1

    blank(ws, r); r += 1

    # -- SECTION 2: PRICE ANCHOR MAP ------------------------------------------
    sec(ws, r, "SECTION 2 — PRICE ANCHOR MAP  (descending)"); r += 1

    map_lines = [
        (300,           f"Street High  ({STREET_HIGH_FIRM})",                                                      "FFFDE7", False),
        (TRIM,          f"TRIM line  (1.00 x ${STREET_HIGH}) x {MOS_MULT:.4f}",                                   "FEF9C3", False),
        (None,          "--- --- --- --- --- --- --- --- --- ---",                                                 "F5F5F5", False),
        (HOLD,          f"HOLD line  (1.00 x ${STREET_AVG}) x {MOS_MULT:.4f}",                                    "DBEAFE", False),
        (STREET_AVG,    f"Street Average  (~16-firm consensus, May 2026)",                                         "E8EEF9", False),
        (None,          "--- --- --- --- --- --- --- --- --- ---",                                                 "F5F5F5", False),
        (CURRENT_PRICE, f"★ CURRENT PRICE  ->  {CURRENT_ZONE}  (${round(CURRENT_PRICE - GE, 2):.2f} above GE; ${round(HOLD - CURRENT_PRICE, 2):.2f} below HOLD)", "4ADE80", True),
        (None,          "--- --- --- --- --- --- --- --- --- ---",                                                 "F5F5F5", False),
        (GE,            f"GOOD ENTRY line  (1.00 x ${STREET_LOW}) x {MOS_MULT:.4f}",                              "DCFCE7", False),
        (STREET_LOW,    f"Street Low — Bear scenario  ({STREET_LOW_FIRM})",                                       "E8F5E9", False),
        (None,          "--- --- --- --- --- --- --- --- --- ---",                                                 "F5F5F5", False),
        (EB,            f"ELITE BUY line  (1.00 x (${STREET_LOW} x 0.75)) x {MOS_MULT:.4f}",                      "BBF7D0", False),
        (GEN,           f"GENERATIONAL line  (1.00 x (${STREET_LOW} x 0.55)) x {MOS_MULT:.4f}",                   "FED7AA", False),
        (HARD_STOP,     f"HARD STOP  (~AI CapEx catastrophic collapse; mass redemptions)",                        "FCA5A5", False),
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
        ("TRIM",         f">= ${TRIM}",       f">= ${TRIM_S}",     "Trim 20-40% of ETF",
         "At/above bull consensus target; reduce exposure",                              ""),
        ("HOLD",         f"${HOLD}–${TRIM}",  f"${HOLD_S}–${TRIM_S}", "0% new",
         "Fairly valued vs consensus; no new buys",                                      ""),
        ("GOOD ENTRY",   f"${GE}–${HOLD}",    f"${GE_S}–${HOLD_S}", f"{ADJ_GE_SZ:.0f}% of max (3-5%)",
         "Below bear scenario target; strong macro entry",                               f"<- ${CURRENT_PRICE}" if CURRENT_ZONE == "GOOD ENTRY" else ""),
        ("ELITE BUY",    f"${EB}–${GE}",      f"${EB_S}–${GE_S}",  f"{ADJ_EB_SZ:.0f}% of max (3-5%)",
         "Deep discount; AI CapEx concerns priced in; re-verify thesis",                 ""),
        ("GENERATIONAL", f"${GEN}–${EB}",     f"${GEN_S}–${EB_S}", f"{ADJ_GEN_SZ:.0f}% of max (3-5%)",
         "Extreme dislocation; confirm AI CapEx not structurally broken",                ""),
        ("PUT YOUR LIFE SAVINGS", f"<= ${GEN}", f"<= ${GEN_S}",    f"{ADJ_PLS_SZ:.0f}% of max (3-5%)",
         "Panic selloff; max 5% TOTAL — ETF structure cap",                              ""),
    ]
    for z in zone_rows:
        bg, _ = ZONE_COLORS.get(z[0], ("FFFFFF","000000"))
        is_cur = z[0] == CURRENT_ZONE
        cells(ws, r, list(z), bg=CURRENT_COLOR if is_cur else bg, bold=is_cur,
              aligns=["left","center","center","center","left","center"])
        ws.row_dimensions[r].height = 18 if is_cur else 16
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 4: CURRENT RATING --------------------------------------------
    sec(ws, r, "SECTION 4 — CURRENT RATING"); r += 1
    hdr(ws, r, ["Field","Value","","","",""], bg="4ADE80", fg="000000"); r += 1

    gep_diff  = round(CURRENT_PRICE - GE, 2)
    hold_diff = round(HOLD - CURRENT_PRICE, 2)
    for lbl_txt, val in [
        ("Current ETF Price",  f"${CURRENT_PRICE}  |  52W Range: ~$175–$280  |  AI CapEx cycle sensitivity: Very High"),
        ("Current Rating",     f"{CURRENT_ZONE}  (${gep_diff} above GOOD ENTRY line ${GE}; ${hold_diff} below HOLD line ${HOLD})" if CURRENT_ZONE == "GOOD ENTRY" else f"{CURRENT_ZONE}"),
        ("Risk-Adj. Zone",     f"${GE} – ${HOLD}  (standard: ${GE_S} – ${HOLD_S})"),
        ("ETF Thesis",
         "ETF — no individual company thesis. Monitor macro factors: "
         "(1) AI CapEx trajectory — hyperscaler spend guidance from MSFT/GOOG/AMZN/META; "
         "(2) NVDA revenue growth — GB200/Blackwell ramp; GB300 roadmap; "
         "(3) US-China export control status — BIS policy updates; H20/HBM ban scope; "
         "(4) Semiconductor inventory cycle — MU/QCOM/AMD days of inventory; "
         "(5) HBM supply/demand — SK Hynix/Micron HBM3E allocation; CoWoS capacity. "
         f"At ${CURRENT_PRICE}, SMH is in {CURRENT_ZONE} zone. Enter 1-2% initial position. "
         f"Add toward ${GE} on AI CapEx concerns. Do NOT exceed 5% total."),
        ("Tier 5 ETF Rule",    "Max 3-5% total SMH exposure. Higher than single Tier 5 stock due to diversification across 25 holdings."),
    ]:
        c1 = ws.cell(row=r, column=1, value=lbl_txt)
        c1.font = Font(name="Times New Roman", bold=True, size=10)
        c1.fill = _fill("DCFCE7")
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c1.border = _bd()
        c2 = ws.cell(row=r, column=2, value=val)
        c2.font = Font(name="Times New Roman",
                       bold=(lbl_txt in ("Current Rating", "Tier 5 ETF Rule")), size=10,
                       color="1E3A5F" if lbl_txt == "Tier 5 ETF Rule" else "000000")
        c2.fill = _fill("EFF6FF" if lbl_txt == "Tier 5 ETF Rule" else "DCFCE7")
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c2.border = _bd()
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        for col in range(3, 7):
            ws.cell(row=r, column=col).fill = _fill(
                "EFF6FF" if lbl_txt == "Tier 5 ETF Rule" else "DCFCE7")
        ws.row_dimensions[r].height = 60 if lbl_txt == "ETF Thesis" else 18
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 5: POSITION SIZING -------------------------------------------
    sec(ws, r, f"SECTION 5 — POSITION SIZING  "
               f"(Tier 5 ETF — MAX 3-5% of Portfolio  |  ST Risk {ST_SCORE:.1f}/5 -> {round(SIZE_MULT*100)}% of std sizing)"); r += 1

    hdr(ws, r, ["Input","Value","Notes","","",""], bg="6B7280"); r += 1
    for lbl_txt, val, note in [
        ("Portfolio Total Value ($)", "", "<- Enter your total portfolio value"),
        ("Max Allocation — Tier 5 ETF (%)", "3–5%", "Higher than single Tier 5 stock; ETF provides diversification across 25 holdings"),
        ("Full Position = Portfolio x 3-5%", "", "<- Max exposure = portfolio x 0.03 to 0.05"),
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
                "Within 3-5% Cap","Example $100K / 4%",""]); r += 1
    full_pos = 4000  # $100K x 4% = $4,000
    for z_label, std_sz, adj_sz, cap_sz, example in [
        ("TRIM",                  "—",      "—",                "Trim 20-40%",         "—"),
        ("HOLD",                  "0%",     "0%",               "No new capital",       "—"),
        (f"GOOD ENTRY{' <- NOW' if CURRENT_ZONE == 'GOOD ENTRY' else ''}", "30%", f"{ADJ_GE_SZ:.0f}%", f"~{ADJ_GE_SZ/100*4:.2f}% portfolio", f"${round(full_pos*ADJ_GE_SZ/100):,}"),
        ("ELITE BUY",             "50%",    f"{ADJ_EB_SZ:.0f}%",  f"~{ADJ_EB_SZ/100*4:.2f}% portfolio",  f"${round(full_pos*ADJ_EB_SZ/100):,}"),
        ("GENERATIONAL",          "70%",    f"{ADJ_GEN_SZ:.0f}%", f"~{ADJ_GEN_SZ/100*4:.2f}% portfolio", f"${round(full_pos*ADJ_GEN_SZ/100):,}"),
        ("PUT YOUR LIFE SAVINGS", "100%",   f"{ADJ_PLS_SZ:.0f}%", f"~{ADJ_PLS_SZ/100*4:.2f}% portfolio", f"${round(full_pos*ADJ_PLS_SZ/100):,}"),
    ]:
        base = z_label.replace(" <- NOW","")
        bg, _ = ZONE_COLORS.get(base, ("FFFFFF","000000"))
        is_cur = "NOW" in z_label
        cells(ws, r, [z_label, std_sz, adj_sz, cap_sz, example, ""],
              bg=CURRENT_COLOR if is_cur else bg, bold=is_cur,
              aligns=["left","center","center","center","center",""])
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 5b: STAGED ENTRY PLAN ----------------------------------------
    sec(ws, r, f"SECTION 5b — STAGED ENTRY PLAN  "
               f"(GOOD ENTRY Zone: ${GE}–${HOLD}  |  ETF MAX: 3-5% portfolio)"); r += 1
    hdr(ws, r, ["Tranche","Entry Price","Size","Cumulative","Condition","Notes"]); r += 1

    mid = round((GE + HOLD) / 2)
    for tranche, price, size, cum, cond, note, bg in [
        ("1st (initiate)",    f"~${CURRENT_PRICE}  (zone entry)",   "1.5% portfolio", "1.5%",
         f"GOOD ENTRY zone confirmed; current ${CURRENT_PRICE}; between ${GE} GE and ${HOLD} HOLD",
         "Start with 1.5%. Monitor AI CapEx trajectory and NVDA earnings.", "DCFCE7"),
        ("2nd (add on dip)",  f"~${mid}  (mid-zone)",               "1.5% portfolio", "3.0%",
         f"ETF pulls back toward mid GE/HOLD zone (~${mid})",
         "Add on weakness. Total: 3% portfolio. Check export control news.", "BBF7D0"),
        ("3rd (load at GE)",  f"~${GE} (GOOD ENTRY line)",           "1.5-2% portfolio", f"4.5-5%",
         f"ETF at GE line ${GE} — strong confluence; confirms AI CapEx concern priced in",
         "Final tranche. Re-verify AI CapEx not structurally broken. Max: 5% total.", "86EFAC"),
    ]:
        cells(ws, r, [tranche, price, size, cum, cond, note], bg=bg,
              aligns=["left","center","center","center","left","left"])
        ws.row_dimensions[r].height = 24; r += 1

    note_warn = ws.cell(row=r, column=1,
        value=f"ETF RULES — Never exceed 5% total SMH exposure. "
              f"ELITE BUY (<=${EB}): add if AI CapEx thesis intact; export controls only temporary; NVDA still guiding up. "
              f"GENERATIONAL (<=${GEN}): only if no structural AI CapEx break; still max 5%. "
              f"HARD STOP: ${HARD_STOP}. Multiple top holdings breaking down + AI CapEx cycle reversal confirmed = EXIT.")
    note_warn.font = Font(name="Times New Roman", bold=True, italic=True, size=9, color="1E3A5F")
    note_warn.fill = _fill("EFF6FF")
    note_warn.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    note_warn.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 28; r += 1

    blank(ws, r); r += 1

    # -- SECTION 6: EXIT TARGETS ----------------------------------------------
    sec(ws, r, "SECTION 6 — EXIT TARGETS"); r += 1
    hdr(ws, r, ["Exit","Price","Action","Hold-Through Condition","",""]); r += 1
    for exit_name, price, action, hold, bg in [
        ("First Trim",    f"${STREET_AVG}",    "Sell 20-25%",        "AI CapEx still accelerating; NVDA guiding up; inventory tight", "DCFCE7"),
        ("Second Trim",   f"${round((STREET_HIGH+TRIM)//2)}", "Sell 30-40%", "Blackwell ramp confirmed; HBM shortage ongoing; no export escalation", "BBF7D0"),
        ("Full Reassess", f"${TRIM}",           "Re-underwrite ETF",  "Hold only if new AI CapEx upcycle story; sovereign AI thesis intact", "FEF9C3"),
    ]:
        cells(ws, r, [exit_name, price, action, hold, "", ""], bg=bg,
              aligns=["left","center","left","left","",""])
        ws.row_dimensions[r].height = 20; r += 1

    blank(ws, r); r += 1

    # -- SECTION 7: STOP LOSS ------------------------------------------------
    sec(ws, r, "SECTION 7 — STOP LOSS  (ETF-specific triggers)"); r += 1
    hdr(ws, r, ["Level","Price / Trigger","Action","","",""]); r += 1
    for level, price, action, bg in [
        ("Soft Stop",       f"~${round(GE*0.85)}  (~15% below GOOD ENTRY)", "Re-evaluate; check NVDA guidance and export control news",  "FEF9C3"),
        ("Hard Stop",       f"${HARD_STOP}  (catastrophic AI CapEx collapse)",   "Exit full ETF position — no discretion",                "FED7AA"),
        ("Thesis Stop",     "AI CapEx guidance cut >30% by hyperscalers",    "Exit — AI CapEx supercycle thesis broken",                  "FECACA"),
        ("Thesis Stop",     "US expands ban to all AI chips to all countries", "EXIT — NVDA loses >50% addressable market",               "FECACA"),
        ("Thesis Stop",     "Taiwan military escalation confirmed",           "Reduce exposure significantly — TSMC geopolitical risk",   "FECACA"),
        ("Thesis Stop",     "3+ checklist items flip red",                    "Exit regardless of price",                                 "FECACA"),
        ("Time Stop",       "Q4 2027",                                        "Reassess if AI CapEx growth not materializing by Q4 2027", "F3F4F6"),
    ]:
        cells(ws, r, [level, price, action, "", "", ""], bg=bg,
              aligns=["left","center","left","","",""])
        r += 1

    blank(ws, r); r += 1

    # -- SECTION 8: THESIS MONITORING CHECKLIST (MACRO-BASED) ---------------
    sec(ws, r, "SECTION 8 — THESIS MONITORING CHECKLIST  (Macro — exit if 3+ flip red)"); r += 1
    hdr(ws, r, ["Factor","Threshold","Current Status","Last Checked","",""]); r += 1
    CHECK_BG = {"Green": "DCFCE7", "Watch": "FEF9C3", "Red": "FECACA"}
    for metric, threshold, status, status_key, checked in [
        ("AI CapEx trajectory",            "Hyperscaler CapEx >+20% YoY",    "Strong — MSFT/GOOG/AMZN/META guiding up; NVDA backlog elevated",    "Green", DATE),
        ("NVDA revenue growth",            "NVDA rev growth >40% YoY",        "Q1 FY2026 data center +73% YoY; Blackwell ramp on track",           "Green", DATE),
        ("US-China export control status", "No expansion of current H20 ban",  "H20 ban in place; ongoing BIS policy watch; tariff escalation risk", "Watch", DATE),
        ("Semiconductor inventory cycle",  "Days inventory <120 (normalized)", "Consumer recovery; AI HBM tight; PC/mobile normalizing by Q4 2026", "Watch", DATE),
        ("HBM supply/demand",              "HBM allocation model; not surplus", "SK Hynix HBM3E allocated through 2026; Micron ramping HBM3E share", "Green", DATE),
    ]:
        bg = CHECK_BG.get(status_key, "FFFFFF")
        icon = "GRN" if status_key == "Green" else ("WRN" if status_key == "Watch" else "RED")
        cells(ws, r, [metric, threshold, f"[{icon}] {status}", checked, "", ""], bg=bg,
              aligns=["left","center","center","center","",""])
        r += 1

    summ = ws.cell(row=r, column=1,
        value="Current: 3/5 green, 2/5 watch. AI CapEx thesis intact. Monitor export control updates weekly. "
              "NVDA earnings (Aug 2026) is the single most important near-term data point. "
              "Export control expansion = immediate reassessment trigger.")
    summ.font = Font(name="Times New Roman", bold=True, size=10)
    summ.fill = _fill("DCFCE7")
    summ.alignment = Alignment(horizontal="left", vertical="center")
    summ.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 18; r += 1

    blank(ws, r); r += 1

    # Footer
    foot = ws.cell(row=r, column=1,
        value=f"Update after every NVDA/ASML/TSM earnings, export control announcement, or major AI CapEx event.  "
              f"Re-score risk factors when: NVDA guides down, BIS expands export ban, hyperscaler CapEx cut >15%.  "
              f"Cross-ref: SMH_Buying_Entries_2026-05-29.md  |  ETF MAX: 3-5% of portfolio. Monitor macro, not company-specific thesis.")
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
    print(f"\nRisk Profile (SMH Tier 5 ETF):")
    print(f"  ST Score: {ST_SCORE:.2f}/5  ({risk_label(ST_SCORE)})  -> {round(SIZE_MULT*100)}% of std sizing")
    print(f"  LT Score: {LT_SCORE:.2f}/5  ({risk_label(LT_SCORE)})  -> {ZONE_DISC*100:.2f}% zone discount")
    print(f"  MoS Multiplier: {MOS_MULT:.4f}")
    print(f"\nZone formulas (Tier 5 ETF — 100% Analyst/Technical):")
    print(f"  TRIM:         1.00 x ${STREET_HIGH} = ${TRIM_S} -> x{MOS_MULT:.4f} = ${TRIM}")
    print(f"  HOLD:         1.00 x ${STREET_AVG}  = ${HOLD_S} -> x{MOS_MULT:.4f} = ${HOLD}")
    print(f"  GOOD ENTRY:   1.00 x ${STREET_LOW}  = ${GE_S}   -> x{MOS_MULT:.4f} = ${GE}")
    print(f"  ELITE BUY:    1.00 x ${AS1}          = ${EB_S}   -> x{MOS_MULT:.4f} = ${EB}")
    print(f"  GENERATIONAL: 1.00 x ${AS2}          = ${GEN_S}  -> x{MOS_MULT:.4f} = ${GEN}")
    print(f"  HARD STOP:    ${HARD_STOP} (catastrophic AI CapEx collapse)")
    print(f"\nCurrent price: ${CURRENT_PRICE}  ->  Zone: {CURRENT_ZONE}")
    print(f"\nMAX POSITION: 3-5% of portfolio (Tier 5 ETF)")


if __name__ == "__main__":
    main()
