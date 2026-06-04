#!/usr/bin/env python3
"""
NVDA add_technical_tab.py
Adds a "Key Levels" tab to the NVDA DCF workbook.
Focus: weekly chart — support, resistance, gaps, moving averages, scenarios.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "NVDA_DCF_Model.xlsx"
SHEET_NAME = "Key Levels"

# ── Data ──────────────────────────────────────────────────────────────────────
TICKER         = "NVDA"
CURRENT_PRICE  = 223.31
DATE           = "May 21, 2026"
WEEK_52_HIGH   = 237.00   # January 2026 high
WEEK_52_LOW    = 129.00   # April 2025 low (tariff selloff)
TREND          = "Uptrend (recovering from April 2026 lows)"
TREND_DETAIL   = ("Long-term uptrend: NVDA made a 52-week low of ~$129 in April 2025, rallied to $237 in Jan 2026, "
                  "then pulled back to ~$200 in April 2026 (China export ban concerns) before recovering post-Q1 FY2027 earnings. "
                  "Currently reclaiming key MAs after strong Q1 beat.")

# Weekly MAs (approximate as of May 21, 2026)
MA_10W  = 215.0   # 10-week MA
MA_20W  = 203.0   # 20-week MA — recent support
MA_50W  = 178.0   # 50-week MA — major support level
MA_200W = 120.0   # 200-week MA — long-term structural support

# Support levels
SUPPORTS = [
    (223.31, "Current price",                  "Post-Q1 FY2027 earnings. Recovering from April lows."),
    (218.0,  "Short-term consolidation",        "Recent trading range floor. Needs to hold as new support."),
    (215.0,  "10-week MA",                      "10W MA — immediate support. Key weekly trend gauge."),
    (210.0,  "Prior resistance → support",      "Breakout level from March 2026. Former resistance now support."),
    (203.0,  "20-week MA",                      "20W MA — confirmed support multiple times. Intermediate floor."),
    (195.0,  "April 2026 recovery base",        "Low from China export ban selloff. Post-recovery support."),
    (178.0,  "50-week MA / prior breakout",     "50W MA rising. Also prior Q3 2025 breakout level."),
    (160.0,  "2025 consolidation zone",         "Extended consolidation from mid-2025. Strong support cluster."),
    (129.0,  "52-week low",                     "April 2025 low during tariff selloff. Long-term structural floor."),
]

# Resistance levels
RESISTANCES = [
    (225.0,  "Intraday high / short-term resistance", "Near-term ceiling. Close above = continuation signal."),
    (228.0,  "Pre-Q1 FY2027 earnings resistance",     "Trading range ceiling pre-earnings. Must clear to reach highs."),
    (232.0,  "November 2025 high",                    "Intermediate resistance. Break = next leg higher."),
    (237.0,  "52-week high",                          "All-time recent high. Major resistance. New ATH territory above here."),
    (250.0,  "Psychological round number",            "First major target post-breakout. Analyst target cluster region."),
    (270.0,  "Street Low analyst target",             "Goldman low-end target. Supply expected here."),
    (285.0,  "Street Average analyst target cluster", "Dense analyst target range $270–$310. Major distribution zone."),
    (310.0,  "Street High range",                     "High-end analyst targets. Rosenblatt $380 is bull outlier."),
    (361.0,  "TRIM line (model)",                     "Risk-adjusted buying entries TRIM zone. Reduce position at this level."),
]

# Open gaps (weekly chart)
GAPS = [
    {
        "name":      "Earnings Gap-Up Q1 FY2027",
        "date":      "May 20–21, 2026",
        "direction": "UP",
        "from_":     215.0,
        "to_":       222.0,
        "size_pct":  3.3,
        "status":    "RECENTLY OPENED",
        "note":      "Post-Q1 FY2027 earnings beat. $19.3B revenue (+69% YoY) vs $18.8B est. "
                     "Gap-up on strong results. Support at $215–$222 (fill zone). "
                     "If gap closes (weekly close below $215), re-evaluate.",
    },
    {
        "name":      "China Export Ban Gap-Down",
        "date":      "April 2026 (est.)",
        "direction": "DOWN",
        "from_":     213.0,
        "to_":       198.0,
        "size_pct":  7.0,
        "status":    "PARTIALLY FILLED",
        "note":      "Export control escalation caused sharp selloff from ~$213 to ~$198. "
                     "Partially filled on recovery — $210+ now acts as support. "
                     "Full fill would require re-test of $198.",
    },
    {
        "name":      "January 2026 Pullback Gap",
        "date":      "Jan 2026 (est.)",
        "direction": "DOWN",
        "from_":     235.0,
        "to_":       220.0,
        "size_pct":  6.4,
        "status":    "OPEN (overhead)",
        "note":      "Post-52-week-high pullback created an area of thin trading $220–$235. "
                     "This zone may provide resistance as NVDA attempts to reclaim highs. "
                     "Clean break above $237 needed to confirm new highs.",
    },
]

# Weekly scenarios
SCENARIOS = [
    {
        "name":  "Bull Case — Break to New Highs",
        "prob":  45,
        "color": "DCFCE7",
        "desc":  ("NVDA holds above 10W MA ($215), clears 52-week high ($237) on continued "
                  "Blackwell momentum, and extends to $250+. "
                  "Catalyst: Q2 FY2027 guidance raise, NIM software revenue acceleration, "
                  "export ban partial reversal."),
        "target_val": 250,
        "inv_level":  215,
    },
    {
        "name":  "Base Case — Range-Bound Consolidation",
        "prob":  40,
        "color": "DBEAFE",
        "desc":  ("NVDA consolidates $210–$237 for several weeks as market digests strong "
                  "earnings. Finds support at 10W/20W MA zone. Eventually breaks out to "
                  "new highs ahead of Q2 FY2027 earnings. "
                  "Support: $203–$215. Resistance: $228–$237."),
        "target_val": 237,
        "inv_level":  200,
    },
    {
        "name":  "Bear Case — Macro Selloff",
        "prob":  15,
        "color": "FEF9C3",
        "desc":  ("Risk-off macro event, export control escalation, or unexpected Q2 miss "
                  "forces NVDA below 20W MA ($203). Tests $178–$195 zone. "
                  "This zone is ELITE BUY territory per buying entries model. "
                  "Do NOT sell into a fundamental thesis intact selloff."),
        "target_val": 178,
        "inv_level":  210,
    },
]

# ── Style helpers ─────────────────────────────────────────────────────────────
TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def _fill(h):
    return PatternFill("solid", fgColor=h)

def _bd(color="D1D5DB"):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def sec(ws, r, text, cols=7):
    c = ws.cell(row=r, column=1, value=text)
    c.font = Font(name=TNR, bold=True, size=11, color="FFFFFF")
    c.fill = _fill("1F4E79")
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cols)
    ws.row_dimensions[r].height = 20

def hdr(ws, r, values, bg="374151", fg="FFFFFF"):
    for col, v in enumerate(values, 1):
        c = ws.cell(row=r, column=col, value=v)
        c.font = Font(name=TNR, bold=True, size=10, color=fg)
        c.fill = _fill(bg)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _bd()
    ws.row_dimensions[r].height = 18

def row_data(ws, r, values, bg="FFFFFF", bold=False, aligns=None):
    valid = ("left","center","right","general","justify")
    for col, val in enumerate(values, 1):
        a_raw = aligns[col-1] if aligns and col-1 < len(aligns) else "center"
        a = a_raw if a_raw in valid else "center"
        c = ws.cell(row=r, column=col, value=val)
        c.font = Font(name=TNR, bold=bold, size=10)
        c.fill = _fill(bg)
        c.alignment = Alignment(horizontal=a, vertical="center", wrap_text=True)
        c.border = _bd()
    ws.row_dimensions[r].height = 16

def blank(ws, r, cols=7):
    ws.row_dimensions[r].height = 8
    for col in range(1, cols+1):
        ws.cell(row=r, column=col).fill = _fill("F9FAFB")

def price_color(price, current, is_support=True):
    diff = abs(price - current) / current
    if diff < 0.03:  return "FEF3C7"
    if is_support:   return "F0FDF4"
    return              "FFF1F2"

# ── Sheet builder ─────────────────────────────────────────────────────────────
def build_sheet(ws):
    col_widths = [28, 12, 12, 14, 12, 36, 10]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    r = 1

    # Title
    t = ws.cell(row=r, column=1,
                value=f"{TICKER}  —  KEY TECHNICAL LEVELS  (Weekly Chart)")
    t.font = Font(name=TNR, bold=True, size=14, color="FFFFFF")
    t.fill = _fill("111827")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 28; r += 1

    s = ws.cell(row=r, column=1,
                value=f"{DATE}  |  Current Price: ${CURRENT_PRICE}  |  "
                      f"52W Range: ${WEEK_52_LOW:.0f}–${WEEK_52_HIGH:.0f}  |  "
                      f"Trend: {TREND}")
    s.font = Font(name=TNR, size=10, color="FFFFFF")
    s.fill = _fill("1F2937")
    s.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 16; r += 1

    td = ws.cell(row=r, column=1, value=TREND_DETAIL)
    td.font = Font(name=TNR, italic=True, size=9, color="374151")
    td.fill = _fill("F8FAFC")
    td.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    td.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 28; r += 1

    blank(ws, r); r += 1

    # Section 1: Support Levels
    sec(ws, r, "SECTION 1 — KEY SUPPORT LEVELS  (Weekly Chart)"); r += 1
    hdr(ws, r, ["Level", "Price ($)", "Distance", "Strength", "Type", "Notes", "MA Ref"],
        bg="166534", fg="FFFFFF"); r += 1

    for sup_price, sup_name, sup_note in SUPPORTS:
        dist = (sup_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"

        if sup_price >= CURRENT_PRICE * 0.97:
            strength = "★★★★★"
        elif sup_price >= CURRENT_PRICE * 0.94:
            strength = "★★★★☆"
        elif sup_price >= CURRENT_PRICE * 0.88:
            strength = "★★★☆☆"
        else:
            strength = "★★☆☆☆"

        ma_ref = ""
        if abs(sup_price - MA_10W)  < 8:  ma_ref = f"10W MA (${MA_10W:.0f})"
        elif abs(sup_price - MA_20W) < 8:  ma_ref = f"20W MA (${MA_20W:.0f})"
        elif abs(sup_price - MA_50W) < 10: ma_ref = f"50W MA (${MA_50W:.0f})"
        elif abs(sup_price - MA_200W) < 8: ma_ref = f"200W MA (${MA_200W:.0f})"

        bg = price_color(sup_price, CURRENT_PRICE, is_support=True)
        is_current = abs(sup_price - CURRENT_PRICE) < 2
        row_data(ws, r, [sup_name, f"${sup_price:.0f}", dist_str, strength, "Support", sup_note, ma_ref],
                 bg="FEF3C7" if is_current else bg, bold=is_current,
                 aligns=["left","center","center","center","center","left","center"])
        ws.row_dimensions[r].height = 16; r += 1

    blank(ws, r); r += 1

    # Section 2: Resistance Levels
    sec(ws, r, "SECTION 2 — KEY RESISTANCE LEVELS  (Weekly Chart)"); r += 1
    hdr(ws, r, ["Level", "Price ($)", "Distance", "Strength", "Type", "Notes", "Reference"],
        bg="7F1D1D", fg="FFFFFF"); r += 1

    for res_price, res_name, res_note in RESISTANCES:
        dist = (res_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"+{dist:.1%}" if dist >= 0 else f"{dist:.1%}"

        if res_price <= CURRENT_PRICE * 1.03:
            strength = "★★★★★"
        elif res_price <= CURRENT_PRICE * 1.07:
            strength = "★★★★☆"
        elif res_price <= CURRENT_PRICE * 1.15:
            strength = "★★★☆☆"
        else:
            strength = "★★☆☆☆"

        bg = price_color(res_price, CURRENT_PRICE, is_support=False)
        row_data(ws, r, [res_name, f"${res_price:.0f}", dist_str, strength, "Resistance", res_note, ""],
                 bg=bg, bold=False,
                 aligns=["left","center","center","center","center","left","center"])
        ws.row_dimensions[r].height = 18; r += 1

    blank(ws, r); r += 1

    # Section 3: Gaps
    sec(ws, r, "SECTION 3 — PRICE GAPS  (Weekly Chart — earnings and event-driven)"); r += 1
    hdr(ws, r, ["Gap Name", "Date", "Direction", "From ($)", "To ($)", "Notes", "Status"],
        bg="1E3A5F", fg="FFFFFF"); r += 1

    for gap in GAPS:
        is_open = "OPEN" in gap["status"] or "RECENTLY" in gap["status"]
        bg = "FEF3C7" if is_open else "F0F9FF"
        dir_color = "7F1D1D" if gap["direction"] == "DOWN" else "166534"

        row_vals = [
            gap["name"], gap["date"], gap["direction"],
            f"${gap['from_']:.0f}", f"${gap['to_']:.0f}",
            gap["note"], gap["status"],
        ]
        for col, val in enumerate(row_vals, 1):
            is_dir = col == 3
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name=TNR, bold=is_dir or is_open, size=10,
                          color=dir_color if is_dir else "000000")
            c.fill = _fill(bg)
            c.alignment = Alignment(
                horizontal="center" if col in (2,3,4,5,7) else "left",
                vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 30; r += 1

    gap_note = ws.cell(row=r, column=1,
        value=("KEY: The January 2026 pullback gap ($220–$235) is the primary overhead gap to fill. "
               "Q1 FY2027 earnings gap-up ($215→$222) provides new support floor. "
               "Watch for weekly close above $228 to confirm resumption of uptrend."))
    gap_note.font = Font(name=TNR, italic=True, size=9, color="1F4E79")
    gap_note.fill = _fill("EFF6FF")
    gap_note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    gap_note.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 24; r += 1

    blank(ws, r); r += 1

    # Section 4: Moving Averages
    sec(ws, r, "SECTION 4 — WEEKLY MOVING AVERAGES"); r += 1
    hdr(ws, r, ["MA Period", "Price ($)", "vs Current", "Slope", "Role", "Notes", "Signal"],
        bg="374151", fg="FFFFFF"); r += 1

    ma_data = [
        ("10-Week MA",  MA_10W,  "Rising", "Support",
         "Immediate trend filter. NVDA above 10W MA = uptrend. Holding on Q1 earnings gap-up.", "Bullish"),
        ("20-Week MA",  MA_20W,  "Rising", "Support",
         "Tested in April 2026 selloff and held. Key intermediate support. Break = re-entry opportunity.", "Bullish"),
        ("50-Week MA",  MA_50W,  "Rising", "Support",
         "Never violated during the AI bull run. Major structural floor. Ideal ELITE BUY zone.", "Bullish"),
        ("200-Week MA", MA_200W, "Rising", "Support",
         "Multi-year bull market support. Well below current. PUT LIFE SAVINGS zone if reached.", "Bullish"),
    ]
    ma_signals = {"Bullish": "1A7A1A", "Bearish": "7A1A1A", "Neutral": "7A6A00"}

    for ma_name, ma_price, slope, role, note, signal in ma_data:
        dist = (ma_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"
        bg = "F0FDF4" if ma_price < CURRENT_PRICE else "FFF1F2"
        for col, (val, align) in enumerate([
            (ma_name, "left"),
            (f"${ma_price:.0f}", "center"),
            (dist_str, "center"),
            (slope, "center"),
            (role, "center"),
            (note, "left"),
            (signal, "center"),
        ], 1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name=TNR, bold=(col == 7), size=10,
                          color=ma_signals.get(signal, "000000") if col == 7 else "000000")
            c.fill = _fill(bg)
            c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 20; r += 1

    blank(ws, r); r += 1

    # Section 5: Scenarios
    sec(ws, r, "SECTION 5 — WEEKLY CHART SCENARIOS  (Probabilities are technical, not fundamental)"); r += 1
    hdr(ws, r, ["Scenario", "Probability", "Target", "Invalidation", "Catalyst", "Description", ""],
        bg="374151", fg="FFFFFF"); r += 1

    for scen in SCENARIOS:
        for col, (val, align) in enumerate([
            (scen["name"],           "left"),
            (f"{scen['prob']}%",     "center"),
            (f"${scen['target_val']}","center"),
            (f"${scen['inv_level']}","center"),
            ("Q2 FY2027 guidance / macro", "left"),
            (scen["desc"],           "left"),
            ("",                     "center"),
        ], 1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name=TNR, bold=(col == 1), size=10)
            c.fill = _fill(scen["color"])
            c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 36; r += 1

    blank(ws, r); r += 1

    # Section 6: Quick Reference Map
    sec(ws, r, "SECTION 6 — QUICK REFERENCE PRICE MAP  (weekly view, descending)"); r += 1
    hdr(ws, r, ["Level", "Price ($)", "Proximity", "Type", "Action Zone", "", ""],
        bg="4B5563", fg="FFFFFF"); r += 1

    all_levels = (
        [(res_price, res_name, "RESISTANCE", "FFF1F2") for res_price, res_name, _ in RESISTANCES] +
        [(CURRENT_PRICE, "★ CURRENT PRICE", "CURRENT", "FEF3C7")] +
        [(sup_price, sup_name, "SUPPORT", "F0FDF4")
         for sup_price, sup_name, _ in SUPPORTS if sup_price < CURRENT_PRICE]
    )
    all_levels.sort(key=lambda x: x[0], reverse=True)

    for level_price, level_name, level_type, level_bg in all_levels:
        dist = (level_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"
        is_cur = level_type == "CURRENT"
        action = ""
        if level_type == "RESISTANCE":
            if level_price <= CURRENT_PRICE * 1.05:
                action = "Near-term resistance"
            elif level_price <= CURRENT_PRICE * 1.15:
                action = "Medium-term target"
            else:
                action = "Long-term target / trim"
        elif level_type == "SUPPORT":
            if level_price >= CURRENT_PRICE * 0.94:
                action = "Watch for bounce"
            elif level_price >= CURRENT_PRICE * 0.85:
                action = "Add — GOOD ENTRY zone"
            else:
                action = "ELITE BUY / GENERATIONAL zone"
        else:
            action = "← Current price"

        row_data(ws, r, [level_name, f"${level_price:.0f}", dist_str,
                         level_type, action, "", ""],
                 bg="FEF3C7" if is_cur else level_bg, bold=is_cur,
                 aligns=["left","center","center","center","left","",""])
        ws.row_dimensions[r].height = 16; r += 1

    blank(ws, r); r += 1

    foot = ws.cell(row=r, column=1,
        value=f"Technical levels sourced from weekly chart analysis as of {DATE}. "
              f"All MAs are estimated from price action trajectory — verify with live data. "
              f"Update after each weekly close when key levels are tested. "
              f"Cross-ref: NVDA_Q1FY2027_Earnings_Update_2026-05-21.md  |  Buying Entries sheet for zone context.")
    foot.font = Font(name=TNR, italic=True, size=8, color="6B7280")
    foot.fill = _fill("F9FAFB")
    foot.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 18


def main():
    if not os.path.exists(WORKBOOK):
        print(f"ERROR: {WORKBOOK} not found — run build_dcf.py first."); return

    wb = openpyxl.load_workbook(WORKBOOK)
    if SHEET_NAME in wb.sheetnames:
        del wb[SHEET_NAME]
    ws = wb.create_sheet(SHEET_NAME)
    build_sheet(ws)
    wb.save(WORKBOOK)
    print(f"Key Levels sheet → {WORKBOOK}")
    print(f"\nKey levels summary:")
    print(f"  Current: ${CURRENT_PRICE}")
    print(f"  Immediate resistance: $225–$228")
    print(f"  52-week high (major resistance): ${WEEK_52_HIGH:.0f}")
    print(f"  Immediate support: ${MA_10W:.0f} (10W MA)")
    print(f"  Key support: ${MA_20W:.0f} (20W MA)")


if __name__ == "__main__":
    main()
