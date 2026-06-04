#!/usr/bin/env python3
"""
SMH add_technical_tab.py
Adds a "Key Levels" tab to the SMH DCF workbook.
Focus: weekly chart — support, resistance, moving averages, scenarios.
Current price: ~$245 (May 29, 2026)
52W range: ~$175–$280
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "SMH_DCF_Model.xlsx"
SHEET_NAME = "Key Levels"

# -- Data ---------------------------------------------------------------------
TICKER         = "SMH"
DATE           = "May 29, 2026"
WEEK_52_HIGH   = 280.0
WEEK_52_LOW    = 175.0
TREND          = "Recovery from AI CapEx uncertainty; consolidating below all-time highs"
TREND_DETAIL   = ("SMH peaked near $280 (52W high) and corrected to ~$175 during the AI CapEx uncertainty period "
                  "(export control fears + inventory overhang). The ETF has recovered toward ~$245 driven by: "
                  "NVDA Blackwell ramp confirmation, hyperscaler CapEx guidance upgrades, and HBM supply tightness. "
                  "Key model zone: GOOD ENTRY at $169-$233 (GE-HOLD range). "
                  "Weekly chart: uptrend from $175 low; holding above 50W MA (~$225). "
                  "Primary resistance: $255 (analyst base target) and $274 (TRIM line). "
                  "Primary support: $233 (HOLD line) and $220-225 (50W MA zone).")

try:
    import yfinance as yf
    _price = yf.Ticker("SMH").fast_info.last_price
    CURRENT_PRICE = round(float(_price), 2) if _price and float(_price) > 10 else 245.00
except Exception:
    CURRENT_PRICE = 245.00

# Weekly MAs (approximate as of May 29, 2026)
MA_20W  = 240.0    # 20-week MA — just below current; support
MA_50W  = 225.0    # 50-week MA — key medium-term support
MA_200W = 200.0    # 200-week MA — major long-term support

# Support levels (descending from current)
SUPPORTS = [
    (CURRENT_PRICE, "Current Price",                           "AI CapEx recovery trend. Consolidating. Watch for break above $255 or hold at $233."),
    (240.0,         "20-Week MA (est.)",                       "20W MA just below current. Holding above = uptrend intact. Break = retest 50W MA."),
    (233.0,         "HOLD line (model)",                       "Risk-adjusted HOLD line ($255 x 0.9125). Key technical + fundamental support."),
    (225.0,         "50-Week MA (est.)",                       "50W MA major medium-term support. Former resistance now support. Dense order flow."),
    (220.0,         "Prior breakout / consolidation zone",     "Consolidation zone from AI CapEx uncertainty period. Multiple weekly touches."),
    (200.0,         "200-Week MA (est.)",                      "200W MA long-term structural support. Psychological $200 round number."),
    (185.0,         "Bear scenario target / prior lows",       "Bear case target ($185). Would require export escalation + AI CapEx cut to reach."),
    (175.0,         "52-Week Low",                             "52W low. Structural floor. Major panic selloff required to revisit."),
    (169.0,         "GOOD ENTRY line (model)",                 "Risk-adjusted GOOD ENTRY zone ($185 x 0.9125). Model support floor."),
]

# Resistance levels (ascending from current)
RESISTANCES = [
    (255.0, "Base scenario target / analyst consensus",  "Primary near-term target. Dense analyst coverage. Expect distribution here."),
    (265.0, "Prior ATH area / round number resistance",  "Prior trading range ceiling. $265-$270 supply zone."),
    (274.0, "TRIM line (model)",                         "Risk-adjusted TRIM line ($300 x 0.9125). Sell 20-40% of position here."),
    (280.0, "52-Week High",                              "52W high. Full recovery from AI CapEx fear. Breakout above = new bull phase."),
    (300.0, "Bull target / Needham/Goldman",             "Street High bull target. Requires NVDA Blackwell supercycle + no export escalation."),
]

# Open price gaps (weekly chart)
GAPS = [
    {
        "name":      "AI CapEx Fear Selloff Gap",
        "date":      "Q4 2025 / Q1 2026",
        "direction": "DOWN",
        "from_":     255.0,
        "to_":       210.0,
        "size_pct":  17.6,
        "status":    "PARTIALLY FILLED",
        "note":      "AI CapEx uncertainty + China export control fears drove SMH from $255 toward $210. "
                     "Current price $245 has partially filled this gap. Full fill at $255 (base target). "
                     "Resistance at $255 is reinforced by this gap overhead supply.",
    },
    {
        "name":      "Export Control Shock Gap",
        "date":      "Late 2025",
        "direction": "DOWN",
        "from_":     220.0,
        "to_":       185.0,
        "size_pct":  15.9,
        "status":    "FILLED",
        "note":      "Export control announcement shock gap. Stock recovered from $175-$185 low back above $220. "
                     "This gap zone ($185-$220) is now structural support. "
                     "Recovery confirms AI semiconductor demand is more resilient than export control fears implied.",
    },
    {
        "name":      "AI CapEx Recovery Gap-Up",
        "date":      "Q1-Q2 2026",
        "direction": "UP",
        "from_":     220.0,
        "to_":       245.0,
        "size_pct":  11.4,
        "status":    "FILLED — support level",
        "note":      "Recovery gap as NVDA Blackwell ramp confirmed and hyperscaler CapEx guidance upgraded. "
                     "The $220-$240 zone is now support. Any pullback toward $220-$225 should hold. "
                     "NVL72 system demand from MSFT/AMZN/META is the primary catalyst.",
    },
]

# Weekly scenarios
SCENARIOS = [
    {
        "name":  "Bull Case — Blackwell Ramp + No Export Escalation",
        "prob":  25,
        "color": "DCFCE7",
        "desc":  ("SMH breaks above $255 (base target) and $265 (prior ATH area). "
                  "Catalyst: NVDA beats Q2 FY2027 + guides up; Computex product roadmap excites market; "
                  "no new BIS export restrictions. Target: $274 (TRIM line) to $300 (bull). "
                  "Entry: add on any $233-$240 pullback."),
        "target_val": 274,
        "inv_level":  233,
    },
    {
        "name":  "Base Case — AI CapEx Steady; Inventory Normalizes by Q4 2026",
        "prob":  50,
        "color": "DBEAFE",
        "desc":  ("SMH consolidates $233-$255 range. NVDA meets (not beats) expectations. "
                  "Inventory normalization completes by Q4 2026. Export controls remain status quo. "
                  "Gradual appreciation toward $255 by year-end. Support: $233 (HOLD) and $225 (50W MA). "
                  "Resistance: $255 (analyst base). 50% probability scenario."),
        "target_val": 255,
        "inv_level":  225,
    },
    {
        "name":  "Bear Case — Export Escalation + AI CapEx Cuts",
        "prob":  25,
        "color": "FEF9C3",
        "desc":  ("BIS expands export restrictions to all AI chips or hyperscalers cut CapEx guidance >15%. "
                  "SMH breaks $233 (HOLD line) and retests $200-$215 zone. "
                  "At $185 (GE line) = maximum opportunity if AI structural thesis intact. "
                  "Do NOT panic sell if export controls are temporary and NVDA domestic demand still growing."),
        "target_val": 200,
        "inv_level":  255,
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
    if diff < 0.05:  return "FEF3C7"
    if is_support:   return "F0FDF4"
    return              "FFF1F2"

# -- Sheet builder ------------------------------------------------------------
def build_sheet(ws):
    col_widths = [32, 12, 12, 14, 12, 42, 10]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    r = 1

    # Title
    t = ws.cell(row=r, column=1,
                value=f"{TICKER}  —  KEY TECHNICAL LEVELS  (Weekly Chart)  |  Tier 5 ETF / AI CapEx Cycle")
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
    ws.row_dimensions[r].height = 48; r += 1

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
        elif sup_price >= CURRENT_PRICE * 0.90:
            strength = "SSSS-"
        elif sup_price >= CURRENT_PRICE * 0.80:
            strength = "SSS--"
        else:
            strength = "SS---"
        ma_ref = ""
        if abs(sup_price - MA_20W) < 10:   ma_ref = f"20W MA (~${MA_20W:.0f})"
        elif abs(sup_price - MA_50W) < 10:  ma_ref = f"50W MA (~${MA_50W:.0f})"
        elif abs(sup_price - MA_200W) < 10: ma_ref = f"200W MA (~${MA_200W:.0f})"
        bg = price_color(sup_price, CURRENT_PRICE, is_support=True)
        is_current = abs(sup_price - CURRENT_PRICE) < 3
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
        dist_str = f"+{dist:.1%}"
        if res_price <= CURRENT_PRICE * 1.05:
            strength = "SSSSS"
        elif res_price <= CURRENT_PRICE * 1.15:
            strength = "SSSS-"
        elif res_price <= CURRENT_PRICE * 1.30:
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
    sec(ws, r, "SECTION 3 — PRICE GAPS  (Weekly Chart — event-driven gaps)"); r += 1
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
        ws.row_dimensions[r].height = 36; r += 1

    gap_note = ws.cell(row=r, column=1,
        value=("KEY: The $210-$255 gap (AI CapEx fear selloff) is partially filled — full fill at $255 base target. "
               "The $220-$240 recovery gap is now support. $225-$233 is the key support zone (50W MA + HOLD line). "
               "Watch for weekly close above $255 to confirm bull case continuation. "
               "GOOD ENTRY zone ($169-$233) is for adding on pullbacks."))
    gap_note.font = Font(name=TNR, italic=True, size=9, color="1F4E79")
    gap_note.fill = _fill("EFF6FF")
    gap_note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    gap_note.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 36; r += 1

    blank(ws, r); r += 1

    # Section 4: Moving Averages
    sec(ws, r, "SECTION 4 — WEEKLY MOVING AVERAGES  (Estimated from price trajectory)"); r += 1
    hdr(ws, r, ["MA Period", "Price ($)", "vs Current", "Slope", "Role", "Notes", "Signal"],
        bg="374151", fg="FFFFFF"); r += 1

    ma_data = [
        ("20-Week MA",  MA_20W,  "Rising",     "Support",
         f"~${MA_20W:.0f} — just below current price. Holding above 20W = short-term uptrend intact. "
         "Key support on pullbacks. Break = retest 50W MA.", "Bullish"),
        ("50-Week MA",  MA_50W,  "Flattening", "Support",
         f"~${MA_50W:.0f} — key medium-term support. Former resistance, now support. "
         "ETF held 50W MA through AI CapEx uncertainty. Must hold on any pullback.", "Neutral"),
        ("200-Week MA", MA_200W, "Rising",     "Support",
         f"~${MA_200W:.0f} — long-term structural support at $200. "
         "ETF recovered from 52W low above this level — confirms secular AI demand thesis.", "Bullish"),
    ]
    ma_signals = {"Bullish": "1A7A1A", "Bearish": "7A1A1A", "Neutral": "7A6A00"}

    for ma_name, ma_price, slope, role, note, signal in ma_data:
        dist = (ma_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"
        bg = "F0FDF4" if ma_price < CURRENT_PRICE else "FFF1F2"
        for col, (val, align) in enumerate([
            (ma_name,              "left"),
            (f"~${ma_price:.0f}", "center"),
            (dist_str,             "center"),
            (slope,                "center"),
            (role,                 "center"),
            (note,                 "left"),
            (signal,               "center"),
        ], 1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name=TNR, bold=(col == 7), size=10,
                          color=ma_signals.get(signal, "000000") if col == 7 else "000000")
            c.fill = _fill(bg)
            c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 24; r += 1

    blank(ws, r); r += 1

    # Section 5: Scenarios
    sec(ws, r, "SECTION 5 — WEEKLY CHART SCENARIOS  (AI CapEx + Export Control Matrix)"); r += 1
    hdr(ws, r, ["Scenario", "Probability", "Target", "Invalidation", "Catalyst", "Description", ""],
        bg="374151", fg="FFFFFF"); r += 1

    for scen in SCENARIOS:
        for col, (val, align) in enumerate([
            (scen["name"],             "left"),
            (f"{scen['prob']}%",       "center"),
            (f"${scen['target_val']}", "center"),
            (f"${scen['inv_level']}",  "center"),
            ("NVDA earnings / Computex / BIS policy update", "left"),
            (scen["desc"],             "left"),
            ("",                       "center"),
        ], 1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name=TNR, bold=(col == 1), size=10)
            c.fill = _fill(scen["color"])
            c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 44; r += 1

    blank(ws, r); r += 1

    # Section 6: Quick Reference Map
    sec(ws, r, "SECTION 6 — QUICK REFERENCE PRICE MAP  (weekly view, descending)"); r += 1
    hdr(ws, r, ["Level", "Price ($)", "Proximity", "Type", "Action Zone", "", ""],
        bg="4B5563", fg="FFFFFF"); r += 1

    all_levels = (
        [(res_price, res_name, "RESISTANCE", "FFF1F2") for res_price, res_name, _ in RESISTANCES] +
        [(CURRENT_PRICE, "★ CURRENT PRICE", "CURRENT", "FEF3C7")] +
        [(sup_price, sup_name, "SUPPORT", "F0FDF4")
         for sup_price, sup_name, _ in SUPPORTS if sup_price < CURRENT_PRICE - 2]
    )
    all_levels.sort(key=lambda x: x[0], reverse=True)

    for level_price, level_name, level_type, level_bg in all_levels:
        dist = (level_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"
        is_cur = level_type == "CURRENT"
        action = ""
        if level_type == "RESISTANCE":
            if level_price <= CURRENT_PRICE * 1.06:
                action = "Near-term resistance — watch for rejection or breakout"
            elif level_price <= CURRENT_PRICE * 1.20:
                action = "TRIM zone — begin reducing position"
            else:
                action = "Bull target — full trim zone"
        elif level_type == "SUPPORT":
            if level_price >= CURRENT_PRICE * 0.96:
                action = "Immediate support — add on pullback to 20W MA"
            elif level_price >= CURRENT_PRICE * 0.90:
                action = "HOLD line — strong support; add 1-2% allocation"
            elif level_price >= CURRENT_PRICE * 0.80:
                action = "GOOD ENTRY zone — add on touch; monitor export controls"
            elif level_price >= CURRENT_PRICE * 0.65:
                action = "ELITE BUY zone — size up (within 5% ETF cap)"
            else:
                action = "GENERATIONAL zone — max position (still 5% cap)"
        else:
            action = f"<- Current  |  {CURRENT_PRICE}  |  AI CapEx recovery zone"

        row_data(ws, r, [level_name, f"${level_price:.0f}", dist_str,
                         level_type, action, "", ""],
                 bg="FEF3C7" if is_cur else level_bg, bold=is_cur,
                 aligns=["left","center","center","center","left","",""])
        ws.row_dimensions[r].height = 16; r += 1

    blank(ws, r); r += 1

    foot = ws.cell(row=r, column=1,
        value=f"Technical levels sourced from weekly chart analysis as of {DATE}. "
              f"All MAs are estimated — verify with live data. "
              f"ETF levels are approximate; 25 holdings create broader support/resistance zones vs single stocks. "
              f"Update after NVDA earnings, export control announcements, or major AI CapEx events. "
              f"HOLD zone: ${233}–${274}  |  GOOD ENTRY: ${169}–${233}  |  ELITE BUY: ${127}  |  HARD STOP: $75  |  MAX POSITION: 3-5%.")
    foot.font = Font(name=TNR, italic=True, size=8, color="6B7280")
    foot.fill = _fill("F9FAFB")
    foot.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 24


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
    print(f"\nKey levels summary (SMH):")
    print(f"  Current: ${CURRENT_PRICE}")
    print(f"  Immediate resistance: $255 (base target / analyst consensus)")
    print(f"  TRIM line (model): $274")
    print(f"  Bull target: $300")
    print(f"  Immediate support: $240 (20W MA)")
    print(f"  HOLD line (model): $233")
    print(f"  50W MA support: ~$225")
    print(f"  GOOD ENTRY line: $169")
    print(f"  52-week low: ${WEEK_52_LOW:.0f}")
    print(f"  HARD STOP: $75")


if __name__ == "__main__":
    main()
