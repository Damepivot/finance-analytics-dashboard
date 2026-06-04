#!/usr/bin/env python3
"""
LITE add_technical_tab.py
Adds a "Key Levels" tab to the LITE DCF workbook.
Focus: weekly chart — support, resistance, gaps, moving averages, scenarios.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "LITE_DCF_Model.xlsx"
SHEET_NAME = "Key Levels"

# ── Data ──────────────────────────────────────────────────────────────────────
TICKER         = "LITE"
CURRENT_PRICE  = 876.00
DATE           = "May 21, 2026"
WEEK_52_HIGH   = 975.00    # pre-earnings high
WEEK_52_LOW    = 517.00    # annual low
TREND          = "Uptrend (recovering)"
TREND_DETAIL   = "Long-term uptrend from $517 low. Post-earnings gap-down broke short-term uptrend. Needs to reclaim $912 to resume."

# Weekly MAs (approximate as of May 21, 2026)
MA_10W  = 865.0    # 10-week MA — immediate support zone
MA_20W  = 795.0    # 20-week MA — intermediate support
MA_50W  = 660.0    # 50-week MA — major support
MA_200W = 480.0    # 200-week MA — long-term support

# Support levels (descending from current)
SUPPORTS = [
    (876.0, "Post-gap consolidation level", "May 18 gap-down base. Now acts as support below current price."),
    (858.0, "10-week MA support",           "10W MA rising. First technical support below current. Watch for weekly close below."),
    (840.0, "Pre-gap close support",        "Consolidation from prior weeks. High volume support zone."),
    (795.0, "20-week MA",                   "20W MA — intermediate trend line. Key support for the primary uptrend."),
    (750.0, "Prior breakout → support",     "October/November 2025 breakout level. Former resistance now support."),
    (700.0, "Major psychological support",  "Round number + prior consolidation zone. Strong support on weekly chart."),
    (660.0, "50-week MA",                   "50W MA — major trend support. Break would signal significant deterioration."),
    (610.0, "Q2 FY2026 earnings base",      "Post-Q2 earnings gap-up base. Strong floor from February 2026 breakout."),
    (517.0, "52-week low",                  "Annual support. Long-term structural floor. Reached during AI rotation selloff."),
]

# Resistance levels (ascending from current)
RESISTANCES = [
    (885.0,  "Earnings gap-fill: lower edge",  "Bottom of May 18 gap-down. First overhead resistance. Must clear to resume uptrend."),
    (912.0,  "Earnings gap-fill: upper edge",  "Top of May 18 gap. Full gap fill needed to confirm recovery. Key resistance."),
    (944.0,  "Pre-earnings consolidation",     "Dense trading area from prior consolidation. Resistance cluster."),
    (970.0,  "52-week high / pre-earnings",    "All-time recent high. Major resistance. New highs require strong catalysts."),
    (975.0,  "52-week high zone",              "Breakout above here = new all-time high territory. Minimal prior overhead."),
    (1008.0, "Psychological + analyst cluster","Round number resistance. Analyst target cluster at $975–$1,075."),
    (1050.0, "Analyst target cluster",         "Multiple analyst targets in $1,000–$1,100 range. Supply likely at these levels."),
    (1127.0, "TRIM line (technical + model)",  "Standard blended TRIM zone from buying entries model. Take profits here."),
]

# Open gaps (weekly chart)
GAPS = [
    {
        "name":      "Earnings Gap-Down",
        "date":      "May 18, 2026",
        "direction": "DOWN",
        "from_":     965.0,
        "to_":       885.0,
        "size_pct":  8.3,
        "status":    "OPEN (unfilled)",
        "note":      "Post-Q3 FY2026 earnings. Stock fell -8.83% despite beats — likely institutional distribution. "
                     "Gap fill at $885–$965 is key overhead resistance. Partially filling the gap (>$912) would be "
                     "technically constructive.",
    },
    {
        "name":      "Post-Q2 Earnings Gap-Up",
        "date":      "Feb 2026 (est.)",
        "direction": "UP",
        "from_":     680.0,
        "to_":       750.0,
        "size_pct":  10.3,
        "status":    "FILLED (below current)",
        "note":      "Q2 FY2026 earnings beat (+65% YoY, beat est.) caused a gap-up. This area ($680-750) "
                     "now serves as support. Previously filled during March consolidation.",
    },
    {
        "name":      "AI Breakout Gap-Up",
        "date":      "Oct/Nov 2025 (est.)",
        "direction": "UP",
        "from_":     600.0,
        "to_":       660.0,
        "size_pct":  10.0,
        "status":    "FILLED (below current)",
        "note":      "Initial AI data center momentum gap-up. Support zone now $610–$660.",
    },
]

# Weekly scenarios
SCENARIOS = [
    {
        "name":  "Bull Case — Gap Fill & New Highs",
        "prob":  35,
        "color": "DCFCE7",
        "desc":  f"LITE holds above 10-week MA (${{MA_10W:.0f}}), rallies to fill earnings gap ($885–$965), "
                 f"then breaks to new highs above $975. Requires: AI demand confirmation in Q4 earnings, "
                 f"hyperscaler capex commentary positive, or sector re-rating.",
        "target":     1,
        "target_val": 1008,
        "inv_level":  840,
    },
    {
        "name":  "Base Case — Consolidation then Higher",
        "prob":  45,
        "color": "DBEAFE",
        "desc":  f"Stock consolidates in $840–$930 range, eventually fills gap to $912, then stalls. "
                 f"Gradual grind higher through Q4 FY2026 earnings (Aug 2026). "
                 f"Support: 10W MA (${{MA_10W:.0f}}). Resistance: gap upper edge ($912–$944).",
        "target":     1,
        "target_val": 912,
        "inv_level":  795,
    },
    {
        "name":  "Bear Case — Trend Break",
        "prob":  20,
        "color": "FEF9C3",
        "desc":  f"Weekly close below 10W MA (${{MA_10W:.0f}}) triggers further selling. "
                 f"Tests 20W MA (${{MA_20W:.0f}}). Potential further downside to $700–$750 if "
                 f"AI demand narrative weakens or silicon photonics risk resurfaces.",
        "target":     0,
        "target_val": 750,
        "inv_level":  858,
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

def hdr(ws, r, values, bg="374151", fg="FFFFFF", cols=None):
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
    if diff < 0.03:  return "FEF3C7"  # within 3% — amber warning
    if is_support:   return "F0FDF4"  # green tint for supports
    return              "FFF1F2"       # red tint for resistance

# ── Sheet builder ─────────────────────────────────────────────────────────────
def build_sheet(ws):
    # Column widths
    col_widths = [28, 12, 12, 14, 12, 36, 10]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    r = 1

    # ── Title ──────────────────────────────────────────────────────────────────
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

    # Trend detail
    td = ws.cell(row=r, column=1, value=TREND_DETAIL)
    td.font = Font(name=TNR, italic=True, size=9, color="374151")
    td.fill = _fill("F8FAFC")
    td.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    td.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 22; r += 1

    blank(ws, r); r += 1

    # ── Section 1: Support Levels ──────────────────────────────────────────────
    sec(ws, r, "SECTION 1 — KEY SUPPORT LEVELS  (Weekly Chart)"); r += 1
    hdr(ws, r, ["Level", "Price ($)", "Distance", "Strength", "Type", "Notes", "MA Ref"],
        bg="166534", fg="FFFFFF"); r += 1

    for sup_price, sup_name, sup_note in SUPPORTS:
        dist = (sup_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"
        # Strength classification
        if sup_price >= CURRENT_PRICE * 0.97:
            strength = "★★★★★"
        elif sup_price >= CURRENT_PRICE * 0.94:
            strength = "★★★★☆"
        elif sup_price >= CURRENT_PRICE * 0.88:
            strength = "★★★☆☆"
        else:
            strength = "★★☆☆☆"

        # MA reference
        ma_ref = ""
        if abs(sup_price - MA_10W)  < 15: ma_ref = f"10W MA (${MA_10W:.0f})"
        elif abs(sup_price - MA_20W) < 20: ma_ref = f"20W MA (${MA_20W:.0f})"
        elif abs(sup_price - MA_50W) < 25: ma_ref = f"50W MA (${MA_50W:.0f})"
        elif abs(sup_price - MA_200W) < 20: ma_ref = f"200W MA (${MA_200W:.0f})"

        bg = price_color(sup_price, CURRENT_PRICE, is_support=True)
        is_current = abs(sup_price - CURRENT_PRICE) < 5
        row_data(ws, r, [sup_name, f"${sup_price:.0f}", dist_str, strength, "Support", sup_note, ma_ref],
                 bg="FEF3C7" if is_current else bg, bold=is_current,
                 aligns=["left","center","center","center","center","left","center"])
        ws.row_dimensions[r].height = 18; r += 1

    blank(ws, r); r += 1

    # ── Section 2: Resistance Levels ──────────────────────────────────────────
    sec(ws, r, "SECTION 2 — KEY RESISTANCE LEVELS  (Weekly Chart)"); r += 1
    hdr(ws, r, ["Level", "Price ($)", "Distance", "Strength", "Type", "Notes", "Reference"],
        bg="7F1D1D", fg="FFFFFF"); r += 1

    for res_price, res_name, res_note in RESISTANCES:
        dist = (res_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"+{dist:.1%}" if dist >= 0 else f"{dist:.1%}"

        if res_price <= CURRENT_PRICE * 1.04:
            strength = "★★★★★"
        elif res_price <= CURRENT_PRICE * 1.08:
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

    # ── Section 3: Open Gaps ──────────────────────────────────────────────────
    sec(ws, r, "SECTION 3 — PRICE GAPS  (Weekly Chart — earnings and event-driven)"); r += 1
    hdr(ws, r, ["Gap Name", "Date", "Direction", "From ($)", "To ($)", "Notes", "Status"],
        bg="1E3A5F", fg="FFFFFF"); r += 1

    for gap in GAPS:
        is_open = "OPEN" in gap["status"]
        bg = "FEF3C7" if is_open else "F0F9FF"
        dir_color = "7F1D1D" if gap["direction"] == "DOWN" else "166534"

        # Direction cell with color
        row_vals = [
            gap["name"],
            gap["date"],
            gap["direction"],
            f"${gap['from_']:.0f}",
            f"${gap['to_']:.0f}",
            gap["note"],
            gap["status"],
        ]
        for col, val in enumerate(row_vals, 1):
            c = ws.cell(row=r, column=col, value=val)
            is_dir = col == 3
            c.font = Font(name=TNR, bold=is_dir or is_open, size=10,
                          color=dir_color if is_dir else ("000000"))
            c.fill = _fill(bg)
            c.alignment = Alignment(
                horizontal="center" if col in (2,3,4,5,7) else "left",
                vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 28; r += 1

    # Gap fill note
    gap_note = ws.cell(row=r, column=1,
        value=(f"KEY: The May 18, 2026 earnings gap-down ($965→$885) is the primary technical overhang. "
               f"Gap fill to $912+ would confirm bullish recovery. Price currently below the gap — "
               f"watch for weekly close above $885 as first step."))
    gap_note.font = Font(name=TNR, italic=True, size=9, color="1F4E79")
    gap_note.fill = _fill("EFF6FF")
    gap_note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    gap_note.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 28; r += 1

    blank(ws, r); r += 1

    # ── Section 4: Moving Averages ────────────────────────────────────────────
    sec(ws, r, "SECTION 4 — WEEKLY MOVING AVERAGES"); r += 1
    hdr(ws, r, ["MA Period", "Price ($)", "vs Current", "Slope", "Role", "Notes", "Signal"],
        bg="374151", fg="FFFFFF"); r += 1

    ma_data = [
        (f"10-Week MA",  MA_10W,  "Rising", "Support", "Short-term trend filter. LITE above 10W MA — uptrend intact. Pullback here = buy opportunity.", "Bullish"),
        (f"20-Week MA",  MA_20W,  "Rising", "Support", "Intermediate MA. Strong support in any pullback. Break = bearish signal for intermediate trend.", "Bullish"),
        (f"50-Week MA",  MA_50W,  "Rising", "Support", "Long-term MA. Last tested during AI correction. Major floor for fundamental thesis.", "Bullish"),
        (f"200-Week MA", MA_200W, "Rising", "Support", "Multi-year moving average. Structural bull market support. Never tested during the AI rally.", "Bullish"),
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

    # ── Section 5: Weekly Scenarios ───────────────────────────────────────────
    sec(ws, r, "SECTION 5 — WEEKLY CHART SCENARIOS  (Probabilities are technical, not fundamental)"); r += 1
    hdr(ws, r, ["Scenario", "Probability", "Target", "Invalidation", "Trigger", "Description", ""],
        bg="374151", fg="FFFFFF"); r += 1

    for scen in SCENARIOS:
        for col, (val, align) in enumerate([
            (scen["name"],                      "left"),
            (f"{scen['prob']}%",                "center"),
            (f"${scen['target_val']}",          "center"),
            (f"${scen['inv_level']}",           "center"),
            ("Q4 FY2026 earnings / MA behavior","left"),
            (scen["desc"].format(MA_10W=MA_10W, MA_20W=MA_20W), "left"),
            ("",                                "center"),
        ], 1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name=TNR, bold=(col == 1), size=10)
            c.fill = _fill(scen["color"])
            c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 40; r += 1

    blank(ws, r); r += 1

    # ── Section 6: Price Anchor Summary ───────────────────────────────────────
    sec(ws, r, "SECTION 6 — QUICK REFERENCE PRICE MAP  (weekly view, descending)"); r += 1
    hdr(ws, r, ["Level", "Price ($)", "Proximity", "Type", "Action Zone", "", ""],
        bg="4B5563", fg="FFFFFF"); r += 1

    all_levels = (
        [(res_price, res_name, "RESISTANCE", "FFF1F2") for res_price, res_name, _ in RESISTANCES] +
        [(CURRENT_PRICE, f"★ CURRENT PRICE", "CURRENT",   "FEF3C7")] +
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
                action = "Short-term resistance"
            elif level_price <= CURRENT_PRICE * 1.15:
                action = "Medium-term target"
            else:
                action = "Long-term target / trim"
        elif level_type == "SUPPORT":
            if level_price >= CURRENT_PRICE * 0.94:
                action = "Watch for bounce"
            elif level_price >= CURRENT_PRICE * 0.85:
                action = "Add if thesis intact"
            else:
                action = "GOOD ENTRY / ELITE BUY zone"
        else:
            action = "← Current price"

        row_data(ws, r, [level_name, f"${level_price:.0f}", dist_str,
                         level_type, action, "", ""],
                 bg="FEF3C7" if is_cur else level_bg, bold=is_cur,
                 aligns=["left","center","center","center","left","",""])
        ws.row_dimensions[r].height = 16; r += 1

    blank(ws, r); r += 1

    # Footer
    foot = ws.cell(row=r, column=1,
        value=f"Technical levels sourced from weekly chart analysis as of {DATE}. "
              f"All MAs are estimated from price action trajectory — verify with live data. "
              f"Update after each weekly close when key levels are tested. "
              f"Cross-ref: LITE_Q3FY2026_Earnings_Update_2026-05-21.md")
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
    print(f"  Immediate resistance: $885 (gap fill lower edge)")
    print(f"  Key resistance: $912 (gap fill upper edge)")
    print(f"  Immediate support: ${MA_10W:.0f} (10W MA)")
    print(f"  Key support: ${MA_20W:.0f} (20W MA)")
    print(f"  Open gap: $885–$965 (May 18 earnings gap-down)")


if __name__ == "__main__":
    main()
