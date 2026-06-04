#!/usr/bin/env python3
"""
LITE add_buying_entries_tab.py  (Pick & Shovel Tier — 85/15 blend, risk-adjusted)
Chain: analyst/DCF inputs → 85/15 blend → risk discount → operative zones
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "LITE_DCF_Model.xlsx"
SHEET_NAME = "Buying Entries"

# ── Inputs ────────────────────────────────────────────────────────────────────
TICKER        = "LITE"
CURRENT_PRICE = 876.00
DATE          = "May 21, 2026"

STREET_HIGH = 1300; STREET_HIGH_FIRM = "Rosenblatt"
STREET_AVG  = 1041   # rounded from $1040.62 consensus
STREET_LOW  = 850;  STREET_LOW_FIRM  = "DA Davidson"
DCF_BULL    = 607
DCF_BASE    = 261
DCF_BEAR    = 106

W_A = 0.85; W_D = 0.15   # pick & shovel / infrastructure tier

# ── Step 1: Blended standard zones ───────────────────────────────────────────
AS1  = round(STREET_LOW * 0.75)   # stress-discounted analyst floor for EB
AS2  = round(STREET_LOW * 0.55)   # deeper discount for GENERATIONAL
DB75 = round(DCF_BASE   * 0.75)   # discounted DCF Base for EB boundary

TRIM_S = round(W_A*STREET_HIGH + W_D*DCF_BULL)
HOLD_S = round(W_A*STREET_AVG  + W_D*DCF_BASE)
GE_S   = round(W_A*STREET_LOW  + W_D*DCF_BASE)
EB_S   = round(W_A*AS1         + W_D*DB75)
GEN_S  = round(W_A*AS2         + W_D*DCF_BEAR)

# ── Step 2: Risk profile ──────────────────────────────────────────────────────
ST_FACTORS = [
    ("Earnings beat/miss consistency",   2, "3 consecutive beats, but EPS growth from low base"),
    ("Guidance trend",                   2, "Q4 guide +3.7% vs consensus; consecutive raises"),
    ("Revenue / segment concentration",  4, "~75% AI data center; top 3 hyperscalers likely >60% rev"),
    ("Balance sheet health",             3, "$850M net debt; strong cash generation but leveraged"),
    ("Near-term catalyst / reg. risk",   3, "Silicon photonics timeline; COHR share gains monitoring"),
]
LT_FACTORS = [
    ("Moat width",                        2, "EML/coherent IP and manufacturing scale; some switching cost"),
    ("Competitive position",              3, "COHR gaining; silicon photonics risk in 3-5yr horizon"),
    ("Industry structure",                2, "AI optical interconnect is secular multi-year build-out"),
    ("Management quality",                2, "Alan Lowe — strong execution; revenue tripled FY2025→FY2026"),
    ("Structural / regulatory tail risk", 3, "Silicon photonics co-packaged optics is existential risk scenario"),
]

ST_SCORE  = sum(f[1] for f in ST_FACTORS) / len(ST_FACTORS)  # 2.80
LT_SCORE  = sum(f[1] for f in LT_FACTORS) / len(LT_FACTORS)  # 2.40

ZONE_DISC = (LT_SCORE - 1) / 4 * 0.35   # 12.25%
MOS_MULT  = 1 - ZONE_DISC                # 0.8775
SIZE_MULT = 1 - (ST_SCORE - 1) / 4 * 0.65  # 0.7075

def risk_label(score):
    if score <= 1.5: return "Minimal"
    if score <= 2.0: return "Low"
    if score <= 2.5: return "Moderate-Low"
    if score <= 3.0: return "Moderate"
    if score <= 3.5: return "Moderate-High"
    if score <= 4.0: return "High"
    if score <= 4.5: return "Very High"
    return "Speculative"

# ── Step 3: Risk-adjusted operative zones ────────────────────────────────────
TRIM = round(TRIM_S * MOS_MULT)
HOLD = round(HOLD_S * MOS_MULT)
GE   = round(GE_S   * MOS_MULT)
EB   = round(EB_S   * MOS_MULT)
GEN  = round(GEN_S  * MOS_MULT)

CURRENT_ZONE = "HOLD"   # $876 is above HOLD line ($741) but below TRIM ($989)

ADJ_GE_SZ  = round(30  * SIZE_MULT)
ADJ_EB_SZ  = round(50  * SIZE_MULT)
ADJ_GEN_SZ = round(70  * SIZE_MULT)
ADJ_PLS_SZ = round(100 * SIZE_MULT)

# ── Style helpers ─────────────────────────────────────────────────────────────
def _bd(color="D1D5DB"):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def _fill(h): return PatternFill("solid", fgColor=h)

def sec(ws, r, text, cols=6):
    c = ws.cell(row=r, column=1, value=text)
    c.font = Font(bold=True, size=11, color="FFFFFF")
    c.fill = _fill("1F2937")
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cols)
    ws.row_dimensions[r].height = 20

def hdr(ws, r, values, bg="374151", fg="FFFFFF"):
    for col, v in enumerate(values, 1):
        c = ws.cell(row=r, column=col, value=v)
        c.font = Font(bold=True, size=10, color=fg)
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
        c.font = Font(bold=bold, size=10)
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
CURRENT_COLOR = "93C5FD"   # soft blue for HOLD (not green — we're not buying here)

# ── Sheet builder ─────────────────────────────────────────────────────────────
def build_sheet(ws):
    widths = [32, 16, 16, 22, 14, 30]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    r = 1

    # Title
    t = ws.cell(row=r, column=1, value=f"{TICKER} — RISK-ADJUSTED BUYING ENTRIES")
    t.font = Font(bold=True, size=14, color="FFFFFF")
    t.fill = _fill("111827")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 28; r += 1

    s = ws.cell(row=r, column=1,
        value=f"{DATE}  |  Pick & Shovel Tier: 85/15 blend  |  "
              f"LT Risk: {LT_SCORE:.1f}/5 ({risk_label(LT_SCORE)})  |  "
              f"ST Risk: {ST_SCORE:.1f}/5 ({risk_label(ST_SCORE)})  |  "
              f"Current: ${CURRENT_PRICE}")
    s.font = Font(size=10, color="FFFFFF")
    s.fill = _fill("1F2937")
    s.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 16; r += 1

    blank(ws, r); r += 1

    # ── RISK PROFILE ─────────────────────────────────────────────────────────
    sec(ws, r, "RISK PROFILE  —  Short-Term: affects position size  |  Long-Term: affects zone boundaries"); r += 1

    for col, txt in enumerate(["SHORT-TERM FACTOR","Score","Notes","LONG-TERM FACTOR","Score","Notes"], 1):
        c = ws.cell(row=r, column=col, value=txt)
        c.font = Font(bold=True, size=10, color="FFFFFF")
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
            c.font = Font(bold=(col in (2,5)), size=10,
                          color=sc if sc else "000000")
            c.fill = _fill(bg)
            c.alignment = Alignment(
                horizontal="center" if col in (2,5) else "left",
                vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 16; r += 1

    hdr(ws, r, ["SHORT-TERM SCORE", f"{ST_SCORE:.2f} / 5  →  {risk_label(ST_SCORE)}",
                "", "LONG-TERM SCORE", f"{LT_SCORE:.2f} / 5  →  {risk_label(LT_SCORE)}", ""],
        bg="0F172A", fg="FFFFFF"); r += 1

    hdr(ws, r, ["Zone Discount",
                f"{ZONE_DISC*100:.2f}%  (= (LT–1)/4 × 35%)",
                "", "MoS Multiplier",
                f"{MOS_MULT:.4f}",
                f"Size Mult: {SIZE_MULT:.4f}  →  ~{round(SIZE_MULT*100)}% of std sizing"],
        bg="1E3A5F", fg="FFFFFF"); r += 1

    blank(ws, r); r += 1

    # ── SECTION 1 ─────────────────────────────────────────────────────────────
    sec(ws, r, f"SECTION 1 — ZONE BOUNDARY CALCULATIONS  "
               f"(85/15 blend × {MOS_MULT:.4f} risk multiplier)"); r += 1
    hdr(ws, r, ["Boundary","Standard (85/15)","× Risk Mult","Risk-Adjusted","Zone",""]); r += 1

    bnd_rows = [
        ("TRIM line",                   TRIM_S, TRIM, "TRIM"),
        ("HOLD / GOOD ENTRY",           HOLD_S, HOLD, "HOLD"),
        ("GOOD ENTRY / ELITE BUY",      GE_S,   GE,   "GOOD ENTRY"),
        ("ELITE BUY / GENERATIONAL",    EB_S,   EB,   "ELITE BUY"),
        ("GENERATIONAL / PUT LIFE SAV", GEN_S,  GEN,  "GENERATIONAL"),
    ]
    for lbl, std, adj, zone in bnd_rows:
        bg, _ = ZONE_COLORS.get(zone, ("FFFFFF","000000"))
        cells(ws, r, [lbl, f"${std}", f"×{MOS_MULT:.4f}", f"${adj}",
                      f"${std}→${adj}", f"Δ –${std-adj} (–{round((std-adj)/std*100, 1)}%)"],
              bg=bg, aligns=["left","center","center","center","center","left"])
        r += 1

    blank(ws, r); r += 1

    # ── SECTION 2 ─────────────────────────────────────────────────────────────
    sec(ws, r, "SECTION 2 — CONVICTION ZONE MAP  (risk-adjusted operative ranges)"); r += 1
    hdr(ws, r, ["Rating","Risk-Adj. Range","Std. Range","Position Size","Trigger","Today"]); r += 1

    zone_rows = [
        ("TRIM",               f"≥ ${TRIM}",        f"≥ ${TRIM_S}",        "Sell 25–50%",
         "At/above blended bull ceiling",                                    ""),
        ("HOLD",               f"${HOLD}–${TRIM}",  f"${HOLD_S}–${TRIM_S}","0% new capital",
         "Fairly to fully valued; 22x forward rev",                          f"← ${CURRENT_PRICE}"),
        ("GOOD ENTRY",         f"${GE}–${HOLD}",    f"${GE_S}–${HOLD_S}",  f"{ADJ_GE_SZ}% of max",
         "Below analyst floor; meaningful pullback",                         ""),
        ("ELITE BUY",          f"${EB}–${GE}",      f"${EB_S}–${GE_S}",    f"{ADJ_EB_SZ}% of max",
         "Deep discount; well below every analyst target",                   ""),
        ("GENERATIONAL",       f"${GEN}–${EB}",     f"${GEN_S}–${EB_S}",   f"{ADJ_GEN_SZ}% of max",
         "Major dislocation; re-verify thesis before entry",                 ""),
        ("PUT YOUR LIFE SAVINGS",f"≤ ${GEN}",       f"≤ ${GEN_S}",          f"{ADJ_PLS_SZ}% of max",
         "Panic selloff; confirm AI thesis still intact",                    ""),
    ]
    for z in zone_rows:
        bg, _ = ZONE_COLORS.get(z[0], ("FFFFFF","000000"))
        is_cur = z[0] == CURRENT_ZONE
        cells(ws, r, list(z), bg=CURRENT_COLOR if is_cur else bg, bold=is_cur,
              aligns=["left","center","center","center","left","center"])
        ws.row_dimensions[r].height = 18 if is_cur else 16
        r += 1

    blank(ws, r); r += 1

    # ── SECTION 3 ─────────────────────────────────────────────────────────────
    sec(ws, r, "SECTION 3 — CURRENT RATING"); r += 1
    hdr(ws, r, ["Field","Value","","","",""], bg="93C5FD", fg="000000"); r += 1
    for lbl, val in [
        ("Current Price",  f"${CURRENT_PRICE}"),
        ("Current Rating", CURRENT_ZONE),
        ("Risk-Adj. Zone", f"${HOLD} – ${TRIM}  (std: ${HOLD_S} – ${TRIM_S})"),
        ("Rationale",      f"${CURRENT_PRICE} sits in HOLD zone (${HOLD}–${TRIM} risk-adjusted). "
                           f"LITE trades at ~22x forward revenue and 165x P/E — priced for perfection. "
                           f"Thesis is intact (+90% YoY, margin expansion) but valuation leaves no "
                           f"margin of safety. Wait for pullback to GOOD ENTRY (${GE}) before adding."),
    ]:
        c1 = ws.cell(row=r, column=1, value=lbl)
        c1.font = Font(bold=True, size=10); c1.fill = _fill("DBEAFE")
        c1.alignment = Alignment(horizontal="left", vertical="center"); c1.border = _bd()
        c2 = ws.cell(row=r, column=2, value=val)
        c2.font = Font(bold=(lbl == "Current Rating"), size=10); c2.fill = _fill("DBEAFE")
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c2.border = _bd()
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        for col in range(3, 7):
            ws.cell(row=r, column=col).fill = _fill("DBEAFE")
        ws.row_dimensions[r].height = 30 if lbl == "Rationale" else 16
        r += 1

    blank(ws, r); r += 1

    # ── SECTION 4 ─────────────────────────────────────────────────────────────
    sec(ws, r, f"SECTION 4 — POSITION SIZING  "
               f"(ST Risk {ST_SCORE:.1f}/5 → {round(SIZE_MULT*100)}% of standard sizing)"); r += 1

    hdr(ws, r, ["Input","Value","Notes","","",""], bg="6B7280"); r += 1
    for lbl, val, note in [
        ("Portfolio Total Value ($)",           "", "← Enter your total portfolio value"),
        ("Max Allocation per Stock (%)",         "5%","← Suggested 3–7% per stock"),
        ("Full Position = Portfolio × Max Alloc.","","← Portfolio × max alloc %"),
    ]:
        c1 = ws.cell(row=r, column=1, value=lbl)
        c1.font = Font(bold=True, size=10); c1.fill = _fill("FEF9C3")
        c1.alignment = Alignment(horizontal="left", vertical="center"); c1.border = _bd()
        c2 = ws.cell(row=r, column=2, value=val)
        c2.font = Font(size=10); c2.fill = _fill("FFFBEB")
        c2.alignment = Alignment(horizontal="center", vertical="center"); c2.border = _bd()
        c3 = ws.cell(row=r, column=3, value=note)
        c3.font = Font(italic=True, size=9, color="6B7280"); c3.fill = _fill("FFFBEB")
        c3.alignment = Alignment(horizontal="left", vertical="center"); c3.border = _bd()
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        for col in range(4, 7): ws.cell(row=r, column=col).fill = _fill("FFFBEB")
        ws.row_dimensions[r].height = 16; r += 1

    blank(ws, r); r += 1

    hdr(ws, r, ["Rating","Std Size","Risk-Adj Size",
                "Full Position ×","Example $100K/5%",""]); r += 1
    for z_label, std_sz, adj_sz, mult, example in [
        ("TRIM",                  "—",    "—",             "Sell 25–50%",        "—"),
        (f"HOLD ← NOW",           "0%",   "0%",            "No new capital",     "—"),
        ("GOOD ENTRY",            "30%",  f"{ADJ_GE_SZ}%", f"× {ADJ_GE_SZ/100:.2f}", f"${round(5000*ADJ_GE_SZ/100)}"),
        ("ELITE BUY",             "50%",  f"{ADJ_EB_SZ}%", f"× {ADJ_EB_SZ/100:.2f}", f"${round(5000*ADJ_EB_SZ/100)}"),
        ("GENERATIONAL",          "70%",  f"{ADJ_GEN_SZ}%",f"× {ADJ_GEN_SZ/100:.2f}",f"${round(5000*ADJ_GEN_SZ/100)}"),
        ("PUT YOUR LIFE SAVINGS", "100%", f"{ADJ_PLS_SZ}%",f"× {ADJ_PLS_SZ/100:.2f}",f"${round(5000*ADJ_PLS_SZ/100)}"),
    ]:
        base = z_label.replace(" ← NOW","")
        bg, _ = ZONE_COLORS.get(base, ("FFFFFF","000000"))
        is_cur = "NOW" in z_label
        cells(ws, r, [z_label, std_sz, adj_sz, mult, example, ""],
              bg=CURRENT_COLOR if is_cur else bg, bold=is_cur,
              aligns=["left","center","center","center","center",""])
        r += 1

    blank(ws, r); r += 1

    # ── SECTION 4b ────────────────────────────────────────────────────────────
    sec(ws, r, f"SECTION 4b — STAGED ENTRY PLAN  "
               f"(GOOD ENTRY Zone: ${GE}–${HOLD}  |  Target size at GE: {ADJ_GE_SZ}% of max alloc.)"); r += 1
    hdr(ws, r, ["Tranche","Entry Price","Size","Cumulative","Condition","Notes"]); r += 1

    ge_mid = round((GE + HOLD) / 2)
    for tranche, price, size, cum, cond, note, bg in [
        ("1st — Zone Entry",  f"${HOLD-5}–${HOLD}",  "10% of max", "10%",
         f"First close below ${HOLD} (HOLD line)",
         "Enter on confirmed zone break; small size",   "DCFCE7"),
        ("2nd — Zone Mid",    f"~${ge_mid}",           "8% of max",  "18%",
         f"Pullback to zone midpoint ~${ge_mid}",
         "Add to position; verify thesis still intact", "BBF7D0"),
        ("3rd — Zone Floor",  f"~${GE+10}–${GE+20}",  "3% of max",  f"{ADJ_GE_SZ}%",
         f"Approaching ELITE BUY line (${GE})",
         "Final GE tranche; re-read Q3 earnings",       "86EFAC"),
    ]:
        cells(ws, r, [tranche, price, size, cum, cond, note], bg=bg,
              aligns=["left","center","center","center","left","left"])
        ws.row_dimensions[r].height = 20; r += 1

    note_cell = ws.cell(row=r, column=1,
        value=f"If price drops to ELITE BUY (≤${GE}): add to {ADJ_EB_SZ}% total.  "
              f"GENERATIONAL (≤${EB}): add to {ADJ_GEN_SZ}%.  "
              f"PUT LIFE SAVINGS (≤${GEN}): max at {ADJ_PLS_SZ}%.  "
              f"Re-read earnings report and verify thesis at each lower zone before adding.")
    note_cell.font = Font(italic=True, size=9, color="374151")
    note_cell.fill = _fill("F0FDF4")
    note_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    note_cell.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 30; r += 1

    blank(ws, r); r += 1

    # ── SECTION 5 ─────────────────────────────────────────────────────────────
    sec(ws, r, "SECTION 5 — EXIT TARGETS  (current: HOLD — trim if price rises to these levels)"); r += 1
    hdr(ws, r, ["Exit","Price","Action","Hold-through condition","",""]); r += 1
    for exit_name, price, action, hold, bg in [
        ("First Trim",    f"${TRIM}",        "Sell 25%",           "Revenue growth still >50% YoY; margins expanding", "FEF9C3"),
        ("Second Trim",   f"${STREET_HIGH}", "Sell 50% of remain", "Consecutive guidance raises; EML dominance intact",  "FED7AA"),
        ("Full Reassess", "Above $1,300",    "Re-underwrite",      "Hold only if FY2027+ thesis materially stronger",   "FECACA"),
    ]:
        cells(ws, r, [exit_name, price, action, hold, "", ""], bg=bg,
              aligns=["left","center","left","left","",""])
        ws.row_dimensions[r].height = 20; r += 1

    blank(ws, r); r += 1

    # ── SECTION 6 ─────────────────────────────────────────────────────────────
    sec(ws, r, "SECTION 6 — STOP LOSS"); r += 1
    hdr(ws, r, ["Level","Price / Trigger","Action","","",""]); r += 1
    HARD_STOP = round(DCF_BEAR * 0.90)
    for level, price, action, bg in [
        ("Soft Stop",    f"${GE}",                  "Exit half; re-evaluate if AI demand structurally slowing", "FEF9C3"),
        ("Hard Stop",    f"${HARD_STOP}  (DCF Bear × 0.90)", "Full exit — catastrophic bear case",            "FED7AA"),
        ("Thesis Stop",  "2+ checklist items red",  "Exit regardless of price",                                "FECACA"),
        ("Time Stop",    "August 2028",              "Reassess if thesis not materializing within 2 years",    "F3F4F6"),
    ]:
        cells(ws, r, [level, price, action, "", "", ""], bg=bg,
              aligns=["left","center","left","","",""])
        r += 1

    blank(ws, r); r += 1

    # ── SECTION 7 ─────────────────────────────────────────────────────────────
    sec(ws, r, "SECTION 7 — THESIS MONITORING CHECKLIST  (Exit if 2+ flip red in one quarter)"); r += 1
    hdr(ws, r, ["Metric","Threshold","Status","Last Checked","",""]); r += 1
    CHECK_BG = {"✅": "DCFCE7", "⚠️": "FEF9C3", "❌": "FECACA"}
    for metric, threshold, status, checked in [
        ("Revenue YoY growth",             "> 50% YoY",          "✅  +90% Q3",      DATE),
        ("Non-GAAP gross margin",          "> 45%",              "✅  47.9%",         DATE),
        ("Q guidance vs consensus",        "At/above consensus", "✅  +3.7% Q4 guide",DATE),
        ("AI hyperscaler capex intact",    "No signs of pause",  "✅  Intact",        DATE),
        ("Competitive moat (COHR/SiPh)",   "No major share loss","⚠️  Monitor COHR",  DATE),
    ]:
        bg = CHECK_BG.get(status[:2].strip(), "FFFFFF")
        cells(ws, r, [metric, threshold, status, checked, "", ""], bg=bg,
              aligns=["left","center","center","center","",""])
        r += 1

    summ = ws.cell(row=r, column=1,
        value="Current: 4/5 green. Thesis intact. Monitor COHR share gains and silicon photonics timeline quarterly.")
    summ.font = Font(bold=True, size=10); summ.fill = _fill("DBEAFE")
    summ.alignment = Alignment(horizontal="left", vertical="center"); summ.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 18; r += 1

    blank(ws, r); r += 1

    # Footer
    foot = ws.cell(row=r, column=1,
        value=f"Update after every earnings release (next: Q4 FY2026, August 2026).  "
              f"Re-score risk factors on competitive events (COHR, silicon photonics) or hyperscaler capex changes.  "
              f"Cross-ref: LITE_Q3FY2026_Earnings_Update_2026-05-21.md")
    foot.font = Font(italic=True, size=9, color="6B7280")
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

    print(f"Buying Entries sheet → {WORKBOOK}")
    print(f"\nRisk Profile:")
    print(f"  ST Score: {ST_SCORE:.2f}/5  ({risk_label(ST_SCORE)})  → {round(SIZE_MULT*100)}% of std sizing")
    print(f"  LT Score: {LT_SCORE:.2f}/5  ({risk_label(LT_SCORE)})  → {ZONE_DISC*100:.2f}% zone discount")
    print(f"  MoS Multiplier: {MOS_MULT:.4f}")
    print(f"\nStandard zones (85/15 blend):")
    print(f"  TRIM_S: ≥ ${TRIM_S}  |  HOLD_S: ${HOLD_S}–${TRIM_S}  |  GE_S: ${GE_S}–${HOLD_S}")
    print(f"  EB_S: ${EB_S}–${GE_S}  |  GEN_S: ${GEN_S}–${EB_S}")
    print(f"\nRisk-adjusted zones:")
    print(f"  TRIM:             ≥ ${TRIM}  (std ${TRIM_S})")
    print(f"  HOLD ← NOW:       ${HOLD}–${TRIM}  (std ${HOLD_S}–${TRIM_S})  current ${CURRENT_PRICE}")
    print(f"  GOOD ENTRY:       ${GE}–${HOLD}  (std ${GE_S}–${HOLD_S})")
    print(f"  ELITE BUY:        ${EB}–${GE}  (std ${EB_S}–${GE_S})")
    print(f"  GENERATIONAL:     ${GEN}–${EB}  (std ${GEN_S}–${EB_S})")
    print(f"  PUT LIFE SAVINGS: ≤ ${GEN}  (std ≤ ${GEN_S})")


if __name__ == "__main__":
    main()
