#!/usr/bin/env python3
"""
HOOD add_technical_tab.py
Adds a "Key Levels" tab to the HOOD DCF workbook.
Focus: weekly chart — support, resistance, open price gaps, moving averages, scenarios.
52W range: $22.01 – $93.11 (approximate)
Current price: live via yfinance
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "HOOD_DCF_Model.xlsx"
SHEET_NAME = "Key Levels"

# -- Data ---------------------------------------------------------------------
TICKER = "HOOD"
DATE   = "May 29, 2026"

try:
    import yfinance as yf
    CURRENT_PRICE = round(yf.Ticker("HOOD").fast_info.last_price, 2)
    print(f"yfinance price: ${CURRENT_PRICE}")
except Exception as e:
    CURRENT_PRICE = 75.00
    print(f"yfinance failed ({e}), using fallback ${CURRENT_PRICE}")

WEEK_52_HIGH  = 93.11   # approximate 52W high
WEEK_52_LOW   = 22.01   # approximate 52W low (pre-crypto bull run)
TREND         = "Bull Run Recovery / HOLD Zone (post-2025 crypto rally; ~$25→$80+)"
TREND_DETAIL  = (
    "HOOD ran from ~$25 to $80+ during 2025 driven by the crypto bull market tailwind. "
    "FY2025 revenue ~$3.0B with GAAP profitability inflection. "
    "Stock pulled back from 52W high ~$93 and is currently trading near the HOLD zone ($71). "
    "Weekly chart shows strong uptrend from $22 lows. "
    "Key levels: $71 (HOLD line), $48 (GOOD ENTRY), $85-90 (near-term resistance), $100 (psychological). "
    "Crypto price action (BTC) is the primary driver of short-term moves."
)

# Weekly MAs (approximate as of May 29, 2026)
MA_20W  = 72.0    # 20-week MA — near HOLD line
MA_50W  = 58.0    # 50-week MA — near Street Low / GE zone
MA_200W = 38.0    # 200-week MA — structural long-term support

# Support levels (descending from current price)
SUPPORTS = [
    (85.0,   "Near-term support (post-pullback)",       "Former resistance zone from the $80+ run. Now acts as near-term support. Watch for bounce."),
    (80.0,   "Round number / psychological",            "$80 is a key psychological level. Pre-2025 crypto bull breakout area."),
    (75.0,   "Current trading range mid",               "Current price area. Consolidation zone post-52W high pullback."),
    (71.0,   "HOLD line (model)",                       "Risk-adjusted HOLD line. 75/25 blend: (0.75x$95 + 0.25x$48) x 0.86. Very strong model support."),
    (72.0,   "20-Week MA",                              "20W MA ~$72. Aligns closely with HOLD line. Structural trend support."),
    (65.0,   "Gap support / prior consolidation",       "Area of prior consolidation from Q4 2025 / Q1 2026 trading. Would attract buyers."),
    (58.0,   "Street Low / 50-Week MA / GOOD ENTRY",    "Street bear target $58 aligns with 50W MA ~$58 and GOOD ENTRY zone. Strong triple support."),
    (48.0,   "GOOD ENTRY line / DCF Base",              "GOOD ENTRY line ($48) and DCF Base Case intrinsic value. Fundamental floor."),
    (42.0,   "Strong weekly support",                   "Weekly chart: $42-45 zone is significant support from 2024 base. Pre-bull consolidation."),
    (36.0,   "ELITE BUY line",                          "ELITE BUY zone ($36). Below every analyst target."),
    (26.0,   "GENERATIONAL line",                       "GENERATIONAL buy zone ($26). Near pre-crypto-bull base levels."),
    (22.0,   "52-Week Low / HARD STOP territory",       "52W low ~$22. Hard Stop at $20 (DCF Bear x 0.90). Absolute structural floor."),
]

# Resistance levels (ascending from current price)
RESISTANCES = [
    (85.0,   "Near-term resistance",                    "First resistance above current. Post-ATH pullback zone. Watch for sellers."),
    (90.0,   "Strong resistance",                       "Approaching 52W high zone. Dense supply from recent ATH sellers."),
    (93.11,  "52-Week High (ATH)",                      "All-time recent high ~$93.11. Major resistance. New ATH above here."),
    (100.0,  "Psychological round number",              "$100 is a major psychological barrier. Street average ~$95. Supply expected."),
    (104.0,  "TRIM line (model)",                       "Risk-adjusted TRIM line ($104). (0.75x$135 + 0.25x$78) x 0.86. Reduce position here."),
    (115.0,  "Bull target zone",                        "Upper end of analyst distribution. Crypto supercycle + expansion scenario."),
    (120.0,  "Bull target zone (upper)",                "Street High distribution cluster. High-conviction bull targets."),
    (135.0,  "Street High (JMP Securities)",            "Most bullish analyst target. Crypto supercycle + international + wealth management."),
]

# Open price gaps (weekly chart)
GAPS = [
    {
        "name":      "2025 Crypto Bull Breakout Gap",
        "date":      "Mid-2025 (est.)",
        "direction": "UP",
        "from_":     35.0,
        "to_":       45.0,
        "size_pct":  28.6,
        "status":    "FILLED",
        "note":      "HOOD broke above $35 with significant gap-up momentum as BTC crossed $60K+ in 2025. "
                     "Area $35-45 now forms structural support (ELITE BUY zone). Filled on the run up.",
    },
    {
        "name":      "ATH Run Consolidation Gap",
        "date":      "Late 2025 (est.)",
        "direction": "UP",
        "from_":     65.0,
        "to_":       75.0,
        "size_pct":  15.4,
        "status":    "PARTIALLY FILLED",
        "note":      "As HOOD approached $80+, there was a thin trading zone $65-75 from rapid breakout. "
                     "Current price in this zone — some filling occurring. $65 is key support.",
    },
    {
        "name":      "Post-ATH Pullback Gap",
        "date":      "May 2026 (est.)",
        "direction": "DOWN",
        "from_":     90.0,
        "to_":       80.0,
        "size_pct":  11.1,
        "status":    "OPEN (overhead)",
        "note":      "Pullback from 52W high ~$93 left a thin overhead zone $80-90. "
                     "This is near-term resistance to retest. A weekly close above $90 needed to target ATH again.",
    },
]

# Weekly scenarios
SCENARIOS = [
    {
        "name":  "Bull Case — Reclaim ATH and Target $100+",
        "prob":  35,
        "color": "DCFCE7",
        "desc":  ("HOOD holds HOLD zone ($71-$104), fills overhead gap to $90+, "
                  "retests 52W high ($93) and breaks to new ATH above $100. "
                  "Catalyst: Q2 earnings beat (Aug 6) + BTC sustaining $100K+ + no PFOF news. "
                  "Target: $95-$104 (Street Average / TRIM line)."),
        "target_val": 100,
        "inv_level":  71,
    },
    {
        "name":  "Base Case — HOLD Zone Consolidation",
        "prob":  45,
        "color": "DBEAFE",
        "desc":  ("HOOD consolidates $71-$85 range. Q2 earnings (Aug 6) is the next catalyst. "
                  "Stock holds HOLD line ($71) as support. Slow grind toward $85-90. "
                  "Crypto environment stable. Fed holds rates, NII stable. "
                  "No new buys until pullback to GOOD ENTRY ($48-$71)."),
        "target_val": 85,
        "inv_level":  65,
    },
    {
        "name":  "Bear Case — Pullback to GOOD ENTRY Zone",
        "prob":  20,
        "color": "FEF9C3",
        "desc":  ("Crypto market softens (BTC <$80K) or PFOF news creates sell pressure. "
                  "HOOD breaks HOLD line ($71) and tests $58-65 range (50W MA / Street Low). "
                  "At $58-$65: approaches GOOD ENTRY zone — do NOT sell. "
                  "At $48: GOOD ENTRY line — start accumulating in size. Re-verify thesis."),
        "target_val": 58,
        "inv_level":  80,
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
    if diff < 0.04:  return "FEF3C7"
    if is_support:   return "F0FDF4"
    return               "FFF1F2"

# -- Sheet builder ------------------------------------------------------------
def build_sheet(ws):
    col_widths = [32, 12, 12, 14, 12, 42, 10]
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
    ws.row_dimensions[r].height = 42; r += 1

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
        elif sup_price >= CURRENT_PRICE * 0.93:
            strength = "SSSS-"
        elif sup_price >= CURRENT_PRICE * 0.85:
            strength = "SSS--"
        else:
            strength = "SS---"

        ma_ref = ""
        if abs(sup_price - MA_20W)  < 5:   ma_ref = f"20W MA (~${MA_20W:.0f})"
        elif abs(sup_price - MA_50W) < 5:   ma_ref = f"50W MA (~${MA_50W:.0f})"
        elif abs(sup_price - MA_200W) < 5:  ma_ref = f"200W MA (~${MA_200W:.0f})"

        bg = price_color(sup_price, CURRENT_PRICE, is_support=True)
        is_current = abs(sup_price - CURRENT_PRICE) < 3
        row_data(ws, r, [sup_name, f"${sup_price:.2f}", dist_str, strength, "Support", sup_note, ma_ref],
                 bg="FEF3C7" if is_current else bg, bold=is_current,
                 aligns=["left","center","center","center","center","left","center"])
        ws.row_dimensions[r].height = 18; r += 1

    blank(ws, r); r += 1

    # Section 2: Resistance Levels
    sec(ws, r, "SECTION 2 — KEY RESISTANCE LEVELS  (Weekly Chart)"); r += 1
    hdr(ws, r, ["Level", "Price ($)", "Distance", "Strength", "Type", "Notes", "Reference"],
        bg="7F1D1D", fg="FFFFFF"); r += 1

    for res_price, res_name, res_note in RESISTANCES:
        dist = (res_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"+{dist:.1%}" if dist >= 0 else f"{dist:.1%}"

        if res_price <= CURRENT_PRICE * 1.04:
            strength = "SSSSS"
        elif res_price <= CURRENT_PRICE * 1.10:
            strength = "SSSS-"
        elif res_price <= CURRENT_PRICE * 1.20:
            strength = "SSS--"
        else:
            strength = "SS---"

        bg = price_color(res_price, CURRENT_PRICE, is_support=False)
        row_data(ws, r, [res_name, f"${res_price:.2f}", dist_str, strength, "Resistance", res_note, ""],
                 bg=bg, bold=False,
                 aligns=["left","center","center","center","center","left","center"])
        ws.row_dimensions[r].height = 18; r += 1

    blank(ws, r); r += 1

    # Section 3: Gaps
    sec(ws, r, "SECTION 3 — PRICE GAPS  (Weekly Chart — key event-driven gaps)"); r += 1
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
        ws.row_dimensions[r].height = 32; r += 1

    gap_note = ws.cell(row=r, column=1,
        value=("KEY: Post-ATH pullback gap ($80-$90) is overhead resistance to fill. "
               "Current price in HOLD zone ($71-$104). "
               "Watch for weekly close above $90 to confirm ATH retest. "
               "GOOD ENTRY zone ($48-$71) is the operative entry range for new/added positions."))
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
        ("20-Week MA",  MA_20W,  "Rising", "Support",
         "~$72 — aligns with HOLD line ($71). Very strong support cluster. Long-term uptrend intact.", "Bullish"),
        ("50-Week MA",  MA_50W,  "Rising", "Support",
         "~$58 — aligns with Street Low and GOOD ENTRY zone. Excellent structural support area if tested.", "Bullish"),
        ("200-Week MA", MA_200W, "Rising", "Support",
         "~$38 — multi-year structural floor. ELITE BUY zone. Would require significant dislocation to test.", "Bullish"),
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
            ("Q2 Aug 6 earnings / BTC price / PFOF news", "left"),
            (scen["desc"],           "left"),
            ("",                     "center"),
        ], 1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name=TNR, bold=(col == 1), size=10)
            c.fill = _fill(scen["color"])
            c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 42; r += 1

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
            if level_price <= CURRENT_PRICE * 1.06:
                action = "Near-term resistance — watch for rejection"
            elif level_price <= CURRENT_PRICE * 1.25:
                action = "Medium-term target — HOLD / TRIM zone"
            else:
                action = "Long-term target / trim zone"
        elif level_type == "SUPPORT":
            if level_price >= CURRENT_PRICE * 0.96:
                action = "Immediate support — watch for bounce"
            elif level_price >= CURRENT_PRICE * 0.88:
                action = "HOLD zone floor — add on confirmed bounce"
            elif level_price >= CURRENT_PRICE * 0.70:
                action = "GOOD ENTRY zone — add on touch"
            elif level_price >= CURRENT_PRICE * 0.55:
                action = "ELITE BUY zone — size up significantly"
            else:
                action = "GENERATIONAL / PUT LIFE SAVINGS zone"
        else:
            action = f"<- Current price  |  {('HOLD zone' if CURRENT_PRICE >= 71 else 'GOOD ENTRY zone')}"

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
              f"HOOD weekly chart driven heavily by crypto (BTC) correlation. "
              f"HOLD zone: ${71}-${104}  |  GOOD ENTRY zone: ${48}-${71}  |  Hard Stop: $20.")
    foot.font = Font(name=TNR, italic=True, size=8, color="6B7280")
    foot.fill = _fill("F9FAFB")
    foot.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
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
    print(f"\nKey levels summary:")
    print(f"  Current: ${CURRENT_PRICE}")
    print(f"  Immediate resistance: $85-90")
    print(f"  ATH: ${WEEK_52_HIGH:.2f}")
    print(f"  TRIM line (model): $104")
    print(f"  HOLD line (model): $71 | 20W MA: ~$72")
    print(f"  GOOD ENTRY line: $48 | 50W MA: ~$58")
    print(f"  Hard Stop: $20")


if __name__ == "__main__":
    main()
