#!/usr/bin/env python3
"""
META add_technical_tab.py
Adds a "Key Levels" tab to the META DCF workbook.
Focus: weekly chart — support, resistance, gaps, moving averages, scenarios.
52W range: $520.26 - $796.25
Current price: $635.26 (May 28, 2026)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "META_DCF_Model.xlsx"
SHEET_NAME = "Key Levels"

# -- Data ---------------------------------------------------------------------
TICKER         = "META"
CURRENT_PRICE  = 635.26
DATE           = "May 28, 2026"
WEEK_52_HIGH   = 796.25   # approximate ATH reached in recent months
WEEK_52_LOW    = 520.26   # 52-week low
TREND          = "Recovery/Range (below 52W high; above 52W low midpoint)"
TREND_DETAIL   = ("META made a 52-week low of ~$520 during the broad Q1 2026 market selloff period. "
                  "Stock rallied back toward $700+ range before the April 29 Q1 earnings CapEx raise caused a ~7% "
                  "after-hours drop. Currently trading at $635.26, recovering from the post-earnings selloff. "
                  "Long-term uptrend intact — advertising engine compounding strongly. CapEx narrative is the current headwind. "
                  "Key levels: $593 (GOOD ENTRY line), $756 (HOLD line), $634-$640 (near-term consolidation).")

# Weekly MAs (approximate as of May 28, 2026)
MA_10W  = 625.0   # 10-week MA — just below current; recovering
MA_20W  = 592.0   # 20-week MA — near GOOD ENTRY line ($593)
MA_50W  = 554.0   # 50-week MA
MA_200W = 450.0   # 200-week MA — structural support (approximate)

# Support levels (descending from current)
SUPPORTS = [
    (635.26, "Current Price",                   "Post-Q1 2026 earnings recovery. CapEx selloff absorbed."),
    (630.0,  "Short-term consolidation base",   "Base forming after April 29 post-earnings flush. Key near-term floor."),
    (625.0,  "10-Week MA",                      "10W MA — immediate trend gauge. Holding above = uptrend resuming."),
    (610.0,  "Pre-earnings support",            "Trading range before Q1 earnings. Former support now being retested."),
    (592.0,  "20-Week MA / GOOD ENTRY line",    "20W MA and model GOOD ENTRY line ($593) align here — very strong support."),
    (580.0,  "DCF Base Case price",             "DCF intrinsic value (Base). Fundamental floor for long-term holders."),
    (555.0,  "50-Week MA",                      "50W MA — structural support in extended pullback scenario."),
    (520.0,  "52-Week Low",                     "Q1 2026 market selloff floor. Long-term structural floor."),
    (450.0,  "200-Week MA",                     "Multi-year bull market structural support. PUT LIFE SAVINGS zone."),
]

# Resistance levels (ascending from current)
RESISTANCES = [
    (640.0,  "Near-term ceiling (consolidation)", "Immediate resistance. Post-earnings recovery struggling here. Close above = continuation."),
    (660.0,  "Short-term resistance",             "Reclaim of pre-selloff trading range. Key level to confirm recovery."),
    (700.0,  "Scotiabank target / round number",  "Scotiabank raised target to $700. Psychological round number. Supply expected."),
    (720.0,  "Prior support turned resistance",   "Former support zone. Dense trading activity. Must clear to reach $750+."),
    (756.0,  "HOLD line (model)",                 "Risk-adjusted HOLD line. Blended 80/20 (0.80x$834 + 0.20x$580) x 0.965."),
    (796.0,  "52-Week High / ATH",                "All-time recent high. Major resistance. New ATH territory above here."),
    (834.0,  "Street Average analyst target",     "37-analyst consensus. Dense distribution target. Trim zone begins."),
    (951.0,  "TRIM line (model)",                 "Risk-adjusted TRIM zone. (0.80x$1,015 + 0.20x$870) x 0.965. Reduce here."),
    (1015.0, "Street High (Rosenblatt)",          "Most bullish analyst target. Full AI ecosystem optionality valued."),
]

# Open price gaps (weekly chart)
GAPS = [
    {
        "name":      "Post-Q1 2026 Earnings Gap-Down",
        "date":      "Apr 29-30, 2026",
        "direction": "DOWN",
        "from_":     670.0,
        "to_":       630.0,
        "size_pct":  6.0,
        "status":    "PARTIALLY FILLED",
        "note":      "Q1 earnings CapEx raise ($125-145B) caused ~7% AH drop. Gap from ~$670 to ~$630. "
                     "Partially recovering. Full fill at ~$670 needed to confirm recovery. "
                     "Support at $625-$635 (10W MA zone).",
    },
    {
        "name":      "52W Low Reversal Gap",
        "date":      "Q1 2026 market selloff",
        "direction": "UP",
        "from_":     520.0,
        "to_":       560.0,
        "size_pct":  7.7,
        "status":    "FILLED",
        "note":      "Stock recovered from $520 52W low with a gap-up as market stabilized. "
                     "Area of $520-$560 is now structural support. Would need severe macro event to revisit.",
    },
    {
        "name":      "ATH Breakdown Gap",
        "date":      "Q1 2026 (est.)",
        "direction": "DOWN",
        "from_":     760.0,
        "to_":       700.0,
        "size_pct":  7.9,
        "status":    "OPEN (overhead)",
        "note":      "When META broke from near-ATH levels ($796) down toward the $700 zone, "
                     "thin trading area was left between $700-$760. This is overhead resistance. "
                     "Clean break above $760 (HOLD line area) needed to confirm new ATH attempt.",
    },
]

# Weekly scenarios
SCENARIOS = [
    {
        "name":  "Bull Case — Reclaim HOLD Line and ATH",
        "prob":  40,
        "color": "DCFCE7",
        "desc":  ("META breaks above $660 resistance, fills the post-earnings gap to $670+, "
                  "then reclaims the HOLD line ($756) and targets new ATH ($796+). "
                  "Catalyst: Q2 earnings beat on July 29 + any evidence AI CapEx is generating revenue. "
                  "Target: $800-$834 (ATH and Street Average)."),
        "target_val": 834,
        "inv_level":  610,
    },
    {
        "name":  "Base Case — Consolidation then Grind Higher",
        "prob":  45,
        "color": "DBEAFE",
        "desc":  ("META consolidates $593-$660 range for several weeks. Q2 earnings (Jul 29) "
                  "provides catalyst for breakout above $660. Stock gradually reclaims HOLD line "
                  "by Q4 2026 as CapEx ROI narrative improves. "
                  "Support: $593-$625 (20W MA / GOOD ENTRY zone). Resistance: $660-$720."),
        "target_val": 756,
        "inv_level":  585,
    },
    {
        "name":  "Bear Case — CapEx Narrative Selloff to ELITE BUY",
        "prob":  15,
        "color": "FEF9C3",
        "desc":  ("Macro risk-off or Q2 miss drives META below 20W MA ($592/GOOD ENTRY line). "
                  "Tests $540-$555 zone (50W MA area). "
                  "This would be ELITE BUY territory ($444 line) only if much deeper. "
                  "At $540-$555 zone: still GOOD ENTRY. Do NOT sell into a fundamental thesis intact selloff."),
        "target_val": 555,
        "inv_level":  610,
    },
]

# -- Style helpers ------------------------------------------------------------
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

# -- Sheet builder ------------------------------------------------------------
def build_sheet(ws):
    col_widths = [32, 12, 12, 14, 12, 40, 10]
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
                      f"52W Range: ${WEEK_52_LOW:.2f}-${WEEK_52_HIGH:.2f}  |  "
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
    ws.row_dimensions[r].height = 36; r += 1

    blank(ws, r); r += 1

    # Section 1: Support Levels
    sec(ws, r, "SECTION 1 — KEY SUPPORT LEVELS  (Weekly Chart)"); r += 1
    hdr(ws, r, ["Level", "Price ($)", "Distance", "Strength", "Type", "Notes", "MA Ref"],
        bg="166534", fg="FFFFFF"); r += 1

    for sup_price, sup_name, sup_note in SUPPORTS:
        dist = (sup_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"

        if sup_price >= CURRENT_PRICE * 0.97:
            strength = "SSSSS"
        elif sup_price >= CURRENT_PRICE * 0.94:
            strength = "SSSS-"
        elif sup_price >= CURRENT_PRICE * 0.88:
            strength = "SSS--"
        else:
            strength = "SS---"

        ma_ref = ""
        if abs(sup_price - MA_10W)  < 10:  ma_ref = f"10W MA (~${MA_10W:.0f})"
        elif abs(sup_price - MA_20W) < 10:  ma_ref = f"20W MA (~${MA_20W:.0f})"
        elif abs(sup_price - MA_50W) < 10:  ma_ref = f"50W MA (~${MA_50W:.0f})"
        elif abs(sup_price - MA_200W) < 10: ma_ref = f"200W MA (~${MA_200W:.0f})"

        bg = price_color(sup_price, CURRENT_PRICE, is_support=True)
        is_current = abs(sup_price - CURRENT_PRICE) < 2
        row_data(ws, r, [sup_name, f"${sup_price:.2f}", dist_str, strength, "Support", sup_note, ma_ref],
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
            strength = "SSSSS"
        elif res_price <= CURRENT_PRICE * 1.07:
            strength = "SSSS-"
        elif res_price <= CURRENT_PRICE * 1.15:
            strength = "SSS--"
        else:
            strength = "SS---"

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
        is_open = "OPEN" in gap["status"] or "PARTIALLY" in gap["status"]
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
        value=("KEY: The ATH breakdown gap ($700-$760) is the primary overhead gap to fill. "
               "Post-Q1 earnings gap-down ($670->$630) partially filled. "
               "Watch for weekly close above $660 to confirm recovery. "
               "GOOD ENTRY zone ($593-$756) is the operative buying range at current levels."))
    gap_note.font = Font(name=TNR, italic=True, size=9, color="1F4E79")
    gap_note.fill = _fill("EFF6FF")
    gap_note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    gap_note.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 28; r += 1

    blank(ws, r); r += 1

    # Section 4: Moving Averages
    sec(ws, r, "SECTION 4 — WEEKLY MOVING AVERAGES"); r += 1
    hdr(ws, r, ["MA Period", "Price ($)", "vs Current", "Slope", "Role", "Notes", "Signal"],
        bg="374151", fg="FFFFFF"); r += 1

    ma_data = [
        ("10-Week MA",  MA_10W,  "Rising", "Support",
         "Below current ($625 vs $635). Just recovered above 10W MA after post-earnings flush. Holding = uptrend intact.", "Bullish"),
        ("20-Week MA",  MA_20W,  "Rising", "Support",
         "Near GOOD ENTRY line ($592 vs $593 model line). Very strong support cluster. Tested during April 2026 volatility.", "Bullish"),
        ("50-Week MA",  MA_50W,  "Rising", "Support",
         "Well below current. Long-term structural floor. GOOD ENTRY zone by the time 50W MA is tested.", "Bullish"),
        ("200-Week MA", MA_200W, "Rising", "Support",
         "Multi-year bull market floor. ~$450 level. PUT LIFE SAVINGS zone per buying entries model.", "Bullish"),
    ]
    ma_signals = {"Bullish": "1A7A1A", "Bearish": "7A1A1A", "Neutral": "7A6A00"}

    for ma_name, ma_price, slope, role, note, signal in ma_data:
        dist = (ma_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"
        bg = "F0FDF4" if ma_price < CURRENT_PRICE else "FFF1F2"
        for col, (val, align) in enumerate([
            (ma_name,            "left"),
            (f"${ma_price:.0f}", "center"),
            (dist_str,           "center"),
            (slope,              "center"),
            (role,               "center"),
            (note,               "left"),
            (signal,             "center"),
        ], 1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name=TNR, bold=(col == 7), size=10,
                          color=ma_signals.get(signal, "000000") if col == 7 else "000000")
            c.fill = _fill(bg)
            c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 22; r += 1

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
            ("Q2 Jul 29 earnings / CapEx ROI", "left"),
            (scen["desc"],           "left"),
            ("",                     "center"),
        ], 1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name=TNR, bold=(col == 1), size=10)
            c.fill = _fill(scen["color"])
            c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 40; r += 1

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
                action = "Near-term resistance — watch for rejection"
            elif level_price <= CURRENT_PRICE * 1.20:
                action = "Medium-term target — HOLD zone"
            else:
                action = "Long-term target / trim zone"
        elif level_type == "SUPPORT":
            if level_price >= CURRENT_PRICE * 0.96:
                action = "Immediate support — watch for bounce"
            elif level_price >= CURRENT_PRICE * 0.90:
                action = "GOOD ENTRY zone — add on touch"
            elif level_price >= CURRENT_PRICE * 0.80:
                action = "ELITE BUY zone — size up significantly"
            else:
                action = "GENERATIONAL / PUT LIFE SAVINGS zone"
        else:
            action = "<- Current price  |  GOOD ENTRY zone"

        row_data(ws, r, [level_name, f"${level_price:.2f}", dist_str,
                         level_type, action, "", ""],
                 bg="FEF3C7" if is_cur else level_bg, bold=is_cur,
                 aligns=["left","center","center","center","left","",""])
        ws.row_dimensions[r].height = 16; r += 1

    blank(ws, r); r += 1

    foot = ws.cell(row=r, column=1,
        value=f"Technical levels sourced from weekly chart analysis as of {DATE}. "
              f"All MAs are estimated from price action trajectory — verify with live data. "
              f"Update after each weekly close when key levels are tested. "
              f"Cross-ref: META_Q1FY2026_Earnings_Update_2026-05-28.md  |  Buying Entries sheet for zone context. "
              f"GOOD ENTRY zone: ${593}-${756} (risk-adjusted operative range).")
    foot.font = Font(name=TNR, italic=True, size=8, color="6B7280")
    foot.fill = _fill("F9FAFB")
    foot.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 20


def main():
    if not os.path.exists(WORKBOOK):
        print(f"ERROR: {WORKBOOK} not found — run build_dcf.py first."); return

    wb = openpyxl.load_workbook(WORKBOOK)
    if SHEET_NAME in wb.sheetnames:
        del wb[SHEET_NAME]
    ws = wb.create_sheet(SHEET_NAME)
    build_sheet(ws)
    wb.save(WORKBOOK)
    print(f"Key Levels sheet -> {WORKBOOK}")
    print(f"\nKey levels summary:")
    print(f"  Current: ${CURRENT_PRICE}")
    print(f"  Immediate resistance: $640-$660")
    print(f"  HOLD line (model): $756")
    print(f"  52-week high (ATH): ${WEEK_52_HIGH:.2f}")
    print(f"  Immediate support: ${MA_10W:.0f} (10W MA)")
    print(f"  GOOD ENTRY line: ~$593 (20W MA)")
    print(f"  Hard support: ${MA_50W:.0f} (50W MA)")


if __name__ == "__main__":
    main()
