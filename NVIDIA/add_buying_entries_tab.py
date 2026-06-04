#!/usr/bin/env python3
"""
add_buying_entries_tab.py  (v2 — risk-adjusted)
Chain: analyst/DCF inputs → 80/20 blend → risk discount → operative zones
"""

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = "NVDA_DCF_Model_2026-05-21.xlsx"
SHEET_NAME = "Buying Entries"

# ── Inputs ────────────────────────────────────────────────────────────────────
TICKER        = "NVDA"
CURRENT_PRICE = 223.31
DATE          = "May 21, 2026"

STREET_HIGH = 380; STREET_HIGH_FIRM = "Rosenblatt"
STREET_AVG  = 291
STREET_LOW  = 265; STREET_LOW_FIRM  = "Goldman"
DCF_BULL    = 384
DCF_BASE    = 225
DCF_BEAR    = 96

W_A = 0.80; W_D = 0.20   # platform / ecosystem tier

# ── Step 1: Blended standard zones ───────────────────────────────────────────
AS1  = round(STREET_LOW * 0.75)
AS2  = round(STREET_LOW * 0.55)
DB75 = round(DCF_BASE   * 0.75)

TRIM_S = round(W_A*STREET_HIGH + W_D*DCF_BULL)
HOLD_S = round(W_A*STREET_AVG  + W_D*DCF_BASE)
GE_S   = round(W_A*STREET_LOW  + W_D*DCF_BASE)
EB_S   = round(W_A*AS1         + W_D*DB75)
GEN_S  = round(W_A*AS2         + W_D*DCF_BEAR)

# ── Step 2: Risk profile ──────────────────────────────────────────────────────
ST_FACTORS = [
    ("Earnings beat/miss consistency",   1, "4/4 beats trailing four quarters"),
    ("Guidance trend",                   1, "Consecutive raises; last Q +4.1% above est."),
    ("Revenue / segment concentration",  2, "Data Center 92% of rev; enterprise-diversified"),
    ("Balance sheet health",             1, "Net cash ~$45B; $35B+ annual FCF"),
    ("Near-term catalyst / reg. risk",   3, "China export ban active; AI regulation pending"),
]
LT_FACTORS = [
    ("Moat width",                        1, "CUDA lock-in; Blackwell ecosystem depth"),
    ("Competitive position",              2, "AMD / custom ASICs 3+ years behind in CUDA parity"),
    ("Industry structure",                1, "AI infrastructure: secular multi-decade build-out"),
    ("Management quality",                1, "Jensen Huang — visionary; elite capital allocator"),
    ("Structural / regulatory tail risk", 3, "Antitrust risk; hyperscaler custom chip programs"),
]

ST_SCORE  = sum(f[1] for f in ST_FACTORS) / len(ST_FACTORS)  # 1.60
LT_SCORE  = sum(f[1] for f in LT_FACTORS) / len(LT_FACTORS)  # 1.60

ZONE_DISC = (LT_SCORE - 1) / 4 * 0.35   # 5.25%
MOS_MULT  = 1 - ZONE_DISC                # 0.9475
SIZE_MULT = 1 - (ST_SCORE - 1) / 4 * 0.65  # 0.9025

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

CURRENT_ZONE = "ELITE BUY"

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
CURRENT_COLOR = "4ADE80"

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
        value=f"{DATE}  |  Platform / Ecosystem Tier: 80/20 blend  |  "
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

    # Side-by-side ST / LT headers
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

    # Score summary row
    hdr(ws, r, ["SHORT-TERM SCORE", f"{ST_SCORE:.2f} / 5  →  {risk_label(ST_SCORE)}",
                "", "LONG-TERM SCORE", f"{LT_SCORE:.2f} / 5  →  {risk_label(LT_SCORE)}", ""],
        bg="0F172A", fg="FFFFFF"); r += 1

    # Risk impact row
    hdr(ws, r, ["Zone Discount",
                f"{ZONE_DISC*100:.2f}%  (= (LT–1)/4 × 35%)",
                "", "MoS Multiplier",
                f"{MOS_MULT:.4f}",
                f"Size Mult: {SIZE_MULT:.4f}  →  ~{round(SIZE_MULT*100)}% of std sizing"],
        bg="1E3A5F", fg="FFFFFF"); r += 1

    blank(ws, r); r += 1

    # ── SECTION 1 ─────────────────────────────────────────────────────────────
    sec(ws, r, f"SECTION 1 — ZONE BOUNDARY CALCULATIONS  "
               f"(80/20 blend × {MOS_MULT:.4f} risk multiplier)"); r += 1
    hdr(ws, r, ["Boundary","Standard (80/20)","× Risk Mult","Risk-Adjusted","Zone",""]); r += 1

    bnd_rows = [
        ("TRIM line",                  TRIM_S, TRIM, "TRIM"),
        ("HOLD / GOOD ENTRY",          HOLD_S, HOLD, "HOLD"),
        ("GOOD ENTRY / ELITE BUY",     GE_S,   GE,   "GOOD ENTRY"),
        ("ELITE BUY / GENERATIONAL",   EB_S,   EB,   "ELITE BUY"),
        ("GENERATIONAL / PUT LIFE SAV",GEN_S,  GEN,  "GENERATIONAL"),
    ]
    for label, std, adj, zone in bnd_rows:
        bg, _ = ZONE_COLORS.get(zone, ("FFFFFF","000000"))
        cells(ws, r, [label, f"${std}", f"×{MOS_MULT:.4f}", f"${adj}",
                      f"${std}→${adj}", f"Δ –${std-adj} (–{round((std-adj)/std*100, 1)}%)"],
              bg=bg, aligns=["left","center","center","center","center","left"])
        r += 1

    blank(ws, r); r += 1

    # ── SECTION 2 ─────────────────────────────────────────────────────────────
    sec(ws, r, "SECTION 2 — CONVICTION ZONE MAP  (risk-adjusted operative ranges)"); r += 1
    hdr(ws, r, ["Rating","Risk-Adj. Range","Std. Range","Position Size","Trigger","Today"]); r += 1

    zone_rows = [
        ("TRIM",               f"≥ ${TRIM}",        f"≥ ${TRIM_S}",   "Sell 25–50%",
         "At/above blended bull ceiling",                              ""),
        ("HOLD",               f"${HOLD}–${TRIM}",  f"${HOLD_S}–${TRIM_S}", "0% new",
         "Fairly to fully valued",                                     ""),
        ("GOOD ENTRY",         f"${GE}–${HOLD}",    f"${GE_S}–${HOLD_S}",  f"{ADJ_GE_SZ}% of max",
         "Below analyst floor; standard entry",                        ""),
        ("ELITE BUY",          f"${EB}–${GE}",      f"${EB_S}–${GE_S}",    f"{ADJ_EB_SZ}% of max",
         "Deep discount; below every analyst target",                  f"← ${CURRENT_PRICE}"),
        ("GENERATIONAL",       f"${GEN}–${EB}",     f"${GEN_S}–${EB_S}",   f"{ADJ_GEN_SZ}% of max",
         "Major dislocation; re-verify thesis",                        ""),
        ("PUT YOUR LIFE SAVINGS",f"≤ ${GEN}",       f"≤ ${GEN_S}",          f"{ADJ_PLS_SZ}% of max",
         "Full panic; confirm thesis before buying",                   ""),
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
    hdr(ws, r, ["Field","Value","","","",""], bg="4ADE80", fg="000000"); r += 1
    for label, val in [
        ("Current Price",  f"${CURRENT_PRICE}"),
        ("Current Rating", CURRENT_ZONE),
        ("Risk-Adj. Zone", f"${EB} – ${GE}  (std: ${EB_S} – ${GE_S})"),
        ("Rationale",      f"${CURRENT_PRICE} sits between ELITE BUY line (${EB}) and GOOD ENTRY "
                           f"line (${GE}). ${GE - round(CURRENT_PRICE)} below every analyst's floor. "
                           f"30% upside to Street Average ${STREET_AVG}. 100% of 30 analysts rate Buy."),
    ]:
        c1 = ws.cell(row=r, column=1, value=label)
        c1.font = Font(bold=True, size=10); c1.fill = _fill("DCFCE7")
        c1.alignment = Alignment(horizontal="left", vertical="center"); c1.border = _bd()
        c2 = ws.cell(row=r, column=2, value=val)
        c2.font = Font(bold=(label == "Current Rating"), size=10); c2.fill = _fill("DCFCE7")
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c2.border = _bd()
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        for col in range(3, 7):
            ws.cell(row=r, column=col).fill = _fill("DCFCE7")
        ws.row_dimensions[r].height = 24 if label == "Rationale" else 16
        r += 1

    blank(ws, r); r += 1

    # ── SECTION 4 ─────────────────────────────────────────────────────────────
    sec(ws, r, f"SECTION 4 — POSITION SIZING  "
               f"(ST Risk {ST_SCORE:.1f}/5 → {round(SIZE_MULT*100)}% of standard sizing)"); r += 1

    hdr(ws, r, ["Input","Value","Notes","","",""], bg="6B7280"); r += 1
    for label, val, note in [
        ("Portfolio Total Value ($)", "", "← Enter your total portfolio value"),
        ("Max Allocation per Stock (%)", "5%", "← Suggested 3–7% per stock"),
        ("Full Position = Portfolio × Max Alloc.", "", "← Portfolio × max alloc %"),
    ]:
        c1 = ws.cell(row=r, column=1, value=label)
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
        ("TRIM",                  "—",    "—",            "Sell 25–50%",       "—"),
        ("HOLD",                  "0%",   "0%",           "No new capital",    "—"),
        ("GOOD ENTRY",            "30%",  f"{ADJ_GE_SZ}%",f"× {ADJ_GE_SZ/100:.2f}", f"${round(5000*ADJ_GE_SZ/100)}"),
        (f"ELITE BUY ← NOW",      "50%",  f"{ADJ_EB_SZ}%",f"× {ADJ_EB_SZ/100:.2f}", f"${round(5000*ADJ_EB_SZ/100)}"),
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
               f"(ELITE BUY Zone: ${EB}–${GE}  |  Target full size: {ADJ_EB_SZ}% of max alloc.)"); r += 1
    hdr(ws, r, ["Tranche","Entry Price","Size","Cumulative","Condition","Notes"]); r += 1

    mid = round((EB + GE) / 2)
    for tranche, price, size, cum, cond, note, bg in [
        ("1st — Zone Entry",  f"${GE-3}–${GE}",  "20% of max", "20%",
         f"First confirmed close below ${GE}",
         "Open on zone entry; size conservatively", "DCFCE7"),
        ("2nd — Zone Mid",    f"~${mid}",          "15% of max", "35%",
         f"Price pulls back to midpoint ~${mid}",
         "Add to position; confirm thesis intact",  "BBF7D0"),
        ("3rd — Zone Floor",  f"~${EB+5}–${EB+10}","10% of max", f"{ADJ_EB_SZ}%",
         f"Approaching ELITE BUY line (${EB})",
         "Final tranche; re-read earnings first",   "86EFAC"),
    ]:
        cells(ws, r, [tranche, price, size, cum, cond, note], bg=bg,
              aligns=["left","center","center","center","left","left"])
        ws.row_dimensions[r].height = 20; r += 1

    note = ws.cell(row=r, column=1,
        value=f"If price drops to GENERATIONAL (≤${EB}): add to {ADJ_GEN_SZ}% total.  "
              f"If PUT LIFE SAVINGS (≤${GEN}): max at {ADJ_PLS_SZ}%.  "
              f"Re-verify thesis at each lower zone.")
    note.font = Font(italic=True, size=9, color="374151")
    note.fill = _fill("F0FDF4")
    note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    note.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 22; r += 1

    blank(ws, r); r += 1

    # ── SECTION 5 ─────────────────────────────────────────────────────────────
    sec(ws, r, "SECTION 5 — EXIT TARGETS"); r += 1
    hdr(ws, r, ["Exit","Price","Action","Hold-through condition","",""]); r += 1
    for exit_name, price, action, hold, bg in [
        ("First Trim",   f"${STREET_AVG}", "Sell 25%",           "Data Center growth accelerating QoQ", "DCFCE7"),
        ("Second Trim",  "$352",           "Sell 50% of remain", "Gross margin expanding >76%; NIM software emerging", "BBF7D0"),
        ("Full Reassess",f"${TRIM}",       "Re-underwrite",      "Hold only if thesis materially stronger than at purchase", "FEF9C3"),
    ]:
        cells(ws, r, [exit_name, price, action, hold, "", ""], bg=bg,
              aligns=["left","center","left","left","",""])
        ws.row_dimensions[r].height = 20; r += 1

    blank(ws, r); r += 1

    # ── SECTION 6 ─────────────────────────────────────────────────────────────
    sec(ws, r, "SECTION 6 — STOP LOSS"); r += 1
    hdr(ws, r, ["Level","Price / Trigger","Action","","",""]); r += 1
    for level, price, action, bg in [
        ("Soft Stop",    "$175",                   "Re-evaluate; re-read earnings before deciding", "FEF9C3"),
        ("Hard Stop",    "$150",                   "Exit full position — no discretion",            "FED7AA"),
        ("Thesis Stop",  "3+ checklist items red", "Exit regardless of price",                      "FECACA"),
        ("Time Stop",    "May 2028",               "Reassess if not at $265+ within 24 months",     "F3F4F6"),
    ]:
        cells(ws, r, [level, price, action, "", "", ""], bg=bg,
              aligns=["left","center","left","","",""])
        r += 1

    blank(ws, r); r += 1

    # ── SECTION 7 ─────────────────────────────────────────────────────────────
    sec(ws, r, "SECTION 7 — THESIS MONITORING CHECKLIST  (Exit if 3+ flip red in one quarter)"); r += 1
    hdr(ws, r, ["Metric","Threshold","Status","Last Checked","",""]); r += 1
    CHECK_BG = {"✅": "DCFCE7", "⚠️": "FEF9C3", "❌": "FECACA"}
    for metric, threshold, status, checked in [
        ("Data Center revenue YoY growth", "> 50%",            "✅  +92%",  DATE),
        ("Non-GAAP gross margin",          "> 72%",            "✅  75.0%", DATE),
        ("Q guidance vs consensus",        "Beat by > 2%",     "✅  +4.1%", DATE),
        ("Competitive position",           "Intact",           "✅  Intact",DATE),
        ("Export restriction risk",        "No major escalation","⚠️  China excluded", DATE),
    ]:
        bg = CHECK_BG.get(status[:2].strip(), "FFFFFF")
        cells(ws, r, [metric, threshold, status, checked, "", ""], bg=bg,
              aligns=["left","center","center","center","",""])
        r += 1

    summ = ws.cell(row=r, column=1, value="Current: 4/5 green. Thesis intact. Monitor export restrictions quarterly.")
    summ.font = Font(bold=True, size=10); summ.fill = _fill("DCFCE7")
    summ.alignment = Alignment(horizontal="left", vertical="center"); summ.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 18; r += 1

    blank(ws, r); r += 1

    # Footer
    foot = ws.cell(row=r, column=1,
        value=f"Update after every earnings release.  "
              f"Re-score risk factors when thesis events occur (exports, competitive, regulatory).  "
              f"Cross-ref: NVDA_Q1FY2027_Earnings_Update_2026-05-21.md")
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
    print(f"\nRisk-adjusted zones:")
    print(f"  TRIM:             ≥ ${TRIM}  (std ${TRIM_S})")
    print(f"  HOLD:             ${HOLD}–${TRIM}  (std ${HOLD_S}–${TRIM_S})")
    print(f"  GOOD ENTRY:       ${GE}–${HOLD}  (std ${GE_S}–${HOLD_S})")
    print(f"  ELITE BUY ← now: ${EB}–${GE}  (std ${EB_S}–${GE_S})  current ${CURRENT_PRICE}")
    print(f"  GENERATIONAL:     ${GEN}–${EB}  (std ${GEN_S}–${EB_S})")
    print(f"  PUT LIFE SAVINGS: ≤ ${GEN}  (std ≤ ${GEN_S})")


if __name__ == "__main__":
    main()
