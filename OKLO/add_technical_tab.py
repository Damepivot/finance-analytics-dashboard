#!/usr/bin/env python3
"""
OKLO add_technical_tab.py
Adds a "Key Levels" tab to the OKLO DCF workbook.
Focus: weekly chart — support, resistance, gaps, moving averages, scenarios.
52W range: $44.88 - $193.84
Current price: $67.82 (May 28, 2026)
Down ~65% from all-time high of $193.84
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "OKLO_DCF_Model.xlsx"
SHEET_NAME = "Key Levels"

# -- Data ---------------------------------------------------------------------
TICKER         = "OKLO"
CURRENT_PRICE  = 67.82
DATE           = "May 28, 2026"
WEEK_52_HIGH   = 193.84
WEEK_52_LOW    = 44.88
TREND          = "Weekly downtrend from $193 ATH; potential base formation at $55-70"
TREND_DETAIL   = ("OKLO peaked near $193.84 (52W high) and has declined ~65% to $67.82 current price. "
                  "The selloff reflects the speculative SMR space correction and profit-taking from the 2024 nuclear/AI data center hype cycle. "
                  "Stock is now forming a potential base in the $55-70 zone, supported by $2.54B cash, NRC PDC approval (May 6, 2026), "
                  "and the NVIDIA partnership (Apr 23, 2026). Key model zone: GOOD ENTRY at $58-$82 (GE-HOLD range). "
                  "Weekly chart remains in downtrend until a clear breakout above $82 (HOLD line) and $90-$95 (major resistance).")

# Weekly MAs (approximate as of May 28, 2026)
MA_20W  = 65.0    # 20-week MA — near current; recovering
MA_50W  = 75.0    # 50-week MA — overhead resistance
MA_200W = 90.0    # 200-week MA — major overhead resistance

# Support levels (descending from current)
SUPPORTS = [
    (67.82, "Current Price",                      "Forming potential base. NRC PDC catalyst support. Watch $65-70 zone."),
    (65.0,  "20-Week MA (est.)",                  "20W MA near current. Holding above = stabilization. Break below = retest 52-60 zone."),
    (58.0,  "GOOD ENTRY line (model)",            "Risk-adjusted GOOD ENTRY zone. Key technical + fundamental support confluence."),
    (55.0,  "Recent consolidation base",          "Price consolidation area ($52-55). Former resistance flipped to support after Oct 2025 bounce."),
    (52.0,  "Prior support cluster",              "Multiple touches in Q1 2026 selloff. Dense order flow expected. Strong support zone."),
    (44.88, "52-Week Low",                        "52W low. Structural floor. Would require major NRC negative or macro crisis to revisit."),
    (37.0,  "GENERATIONAL zone (model)",          "Model GENERATIONAL line. At this price: maximum opportunity; re-verify thesis first."),
    (32.0,  "GENERATIONAL line (risk-adj.)",      "Risk-adjusted GENERATIONAL line = $32. Last zone before HARD STOP ($22). Deep capitulation."),
]

# Resistance levels (ascending from current)
RESISTANCES = [
    ( 72.0, "Near-term resistance cluster",       "Multiple rejections in the $72-75 range. Near-term ceiling. Break = path to $82 HOLD line."),
    ( 75.0, "50-Week MA (est.)",                  "50W MA overhead. Major moving average resistance. Must clear to confirm new trend."),
    ( 82.0, "HOLD line (model)",                  "Risk-adjusted HOLD line (1.00 x $95 x 0.86). Reclaiming this = HOLD zone; no new buys."),
    ( 90.0, "200-Week MA (est.)",                 "200W MA — multi-year structural resistance. Also near Street Average $95."),
    ( 95.0, "Street Average analyst target",      "~16-analyst consensus. Dense analyst target cluster. Significant overhead at this level."),
    (105.0, "Major resistance / round number",    "Prior trading range ceiling (Q3 2025 area). Psychological $100 + $105 supply zone."),
    (130.0, "Mid-bull resistance",                "Mid-point between Street Avg ($95) and Street High ($175). Dense supply expected."),
    (150.0, "TRIM line (model)",                  "Risk-adjusted TRIM zone (Tier 5 cap). (1.00 x $175) x 0.86, capped at $150. Trim heavily here."),
    (175.0, "Street High / Full Bull",            "Street High target (B. Riley). Full bull scenario: fast-track NRC + NVIDIA mega-deal."),
    (193.84,"52-Week High (ATH)",                 "All-time high from 2024-2025 nuclear/AI hype peak. Would require massive fundamental de-risking."),
]

# Open price gaps (weekly chart)
GAPS = [
    {
        "name":      "Oct 2025 ATH Breakdown — Major Gap Down",
        "date":      "Oct 2025 (est.)",
        "direction": "DOWN",
        "from_":     150.0,
        "to_":       120.0,
        "size_pct":  20.0,
        "status":    "OPEN (major overhead)",
        "note":      "When OKLO broke from ~$150+ toward $120 during the Oct 2025 nuclear sector correction, "
                     "large gap left unfilled. This gap zone ($120-$150) is dense overhead supply. "
                     "Any rally into $120+ zone will face significant selling. "
                     "Full bull case needed to clear this gap.",
    },
    {
        "name":      "Q1 2026 Speculation Selloff Gap",
        "date":      "Q1 2026",
        "direction": "DOWN",
        "from_":     85.0,
        "to_":       62.0,
        "size_pct":  27.1,
        "status":    "PARTIALLY FILLED",
        "note":      "Broad SMR/speculative selloff in Q1 2026 drove OKLO from ~$85 toward the $44-62 range. "
                     "Stock has partially recovered to $67.82. Full fill at ~$85 (Street Average zone) "
                     "would confirm recovery. NRC PDC approval catalyst driving partial fill.",
    },
    {
        "name":      "52W Low Reversal — Bounce",
        "date":      "Q1 2026 bottom",
        "direction": "UP",
        "from_":     44.88,
        "to_":       58.0,
        "size_pct":  29.3,
        "status":    "FILLED",
        "note":      "OKLO bounced hard from the $44.88 52W low, creating a gap-up recovery area. "
                     "The $45-58 zone is now structural support. NRC PDC news and NVIDIA partnership "
                     "catalysts drove the reversal. Would need catastrophic NRC denial to revisit.",
    },
]

# Weekly scenarios
SCENARIOS = [
    {
        "name":  "Bull Case — NRC COLA + NVIDIA Deal",
        "prob":  25,
        "color": "DCFCE7",
        "desc":  ("OKLO breaks above $75 (50W MA), reclaims $82 (HOLD line), targets $95 (Street Average). "
                  "Catalyst: NRC COLA filing + NVIDIA formal power purchase agreement. "
                  "Bull target: $150-$175 (multi-year). Near-term: $82-$95 if catalysts land Q3-Q4 2026."),
        "target_val": 95,
        "inv_level":  58,
    },
    {
        "name":  "Base Case — Consolidation and Catalyst-Driven Grind",
        "prob":  50,
        "color": "DBEAFE",
        "desc":  ("OKLO consolidates $55-75 for several months. Incremental NRC milestones (COLA filing) "
                  "drive gradual appreciation. Stock reaches $82-$95 (HOLD zone) by Q4 2026. "
                  "Support: $58-$65 (GOOD ENTRY + 20W MA). Resistance: $75-$82. "
                  "Key: no major NRC setbacks, cash burn stable."),
        "target_val": 82,
        "inv_level":  55,
    },
    {
        "name":  "Bear Case — NRC Delay; Retest 52W Low Zone",
        "prob":  25,
        "color": "FEF9C3",
        "desc":  ("NRC announces COLA delays or site license complications -> selloff to $45-$52 zone. "
                  "Retests 52W low support cluster. Would be ELITE BUY territory ($44 line) at $44-$52. "
                  "Do NOT panic sell if thesis (cash runway, NRC still on track) intact. "
                  "Add at $44 ELITE BUY line if NRC thesis confirmed."),
        "target_val": 52,
        "inv_level":  75,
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
                value=f"{TICKER}  —  KEY TECHNICAL LEVELS  (Weekly Chart)  |  Tier 5 Speculative")
    t.font = Font(name=TNR, bold=True, size=14, color="FFFFFF")
    t.fill = _fill("111827")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 28; r += 1

    s = ws.cell(row=r, column=1,
                value=f"{DATE}  |  Current Price: ${CURRENT_PRICE}  |  "
                      f"52W Range: ${WEEK_52_LOW:.2f}–${WEEK_52_HIGH:.2f}  |  "
                      f"Down {round((1 - CURRENT_PRICE/WEEK_52_HIGH)*100)}% from ATH  |  "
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
        if abs(sup_price - MA_20W) < 8:   ma_ref = f"20W MA (~${MA_20W:.0f})"
        elif abs(sup_price - MA_50W) < 8:  ma_ref = f"50W MA (~${MA_50W:.0f})"
        elif abs(sup_price - MA_200W) < 8: ma_ref = f"200W MA (~${MA_200W:.0f})"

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

        if res_price <= CURRENT_PRICE * 1.08:
            strength = "SSSSS"
        elif res_price <= CURRENT_PRICE * 1.20:
            strength = "SSSS-"
        elif res_price <= CURRENT_PRICE * 1.50:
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
        value=("KEY: The Oct 2025 ATH breakdown gap ($120-$150) is the primary overhead gap. "
               "Q1 2026 selloff gap ($62-$85) is partially filled — target $75-$85 to confirm recovery. "
               "Watch for weekly close above $75 (50W MA) to signal recovery. "
               "GOOD ENTRY zone ($58-$82) is the operative buying range at current levels. "
               "Do NOT chase; add on pullbacks toward $58-$65 for better margin of safety."))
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
        ("20-Week MA",  MA_20W,  "Flattening", "Support",
         f"~${MA_20W} — near current price. Potential base forming. Holding above 20W MA = stabilization confirmed.", "Neutral"),
        ("50-Week MA",  MA_50W,  "Declining",  "Resistance",
         f"~${MA_50W} — overhead resistance. Reclaiming 50W MA = significant technical positive. "
         "Also near HOLD line ($82).", "Bearish"),
        ("200-Week MA", MA_200W, "Declining",  "Resistance",
         f"~${MA_200W} — major long-term resistance. Confluence with Street Average ($95). "
         "Reclaiming 200W MA = bull market resumption signal.", "Bearish"),
    ]
    ma_signals = {"Bullish": "1A7A1A", "Bearish": "7A1A1A", "Neutral": "7A6A00"}

    for ma_name, ma_price, slope, role, note, signal in ma_data:
        dist = (ma_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"
        bg = "F0FDF4" if ma_price < CURRENT_PRICE else "FFF1F2"
        for col, (val, align) in enumerate([
            (ma_name,             "left"),
            (f"~${ma_price:.0f}", "center"),
            (dist_str,            "center"),
            (slope,               "center"),
            (role,                "center"),
            (note,                "left"),
            (signal,              "center"),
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
    sec(ws, r, "SECTION 5 — WEEKLY CHART SCENARIOS  (Probabilities are technical + fundamental, not pure technical)"); r += 1
    hdr(ws, r, ["Scenario", "Probability", "Target", "Invalidation", "Catalyst", "Description", ""],
        bg="374151", fg="FFFFFF"); r += 1

    for scen in SCENARIOS:
        for col, (val, align) in enumerate([
            (scen["name"],             "left"),
            (f"{scen['prob']}%",       "center"),
            (f"${scen['target_val']}", "center"),
            (f"${scen['inv_level']}",  "center"),
            ("NRC COLA / NVIDIA deal / Q2 2026 earnings", "left"),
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
         for sup_price, sup_name, _ in SUPPORTS if sup_price < CURRENT_PRICE]
    )
    all_levels.sort(key=lambda x: x[0], reverse=True)

    for level_price, level_name, level_type, level_bg in all_levels:
        dist = (level_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"
        is_cur = level_type == "CURRENT"
        action = ""
        if level_type == "RESISTANCE":
            if level_price <= CURRENT_PRICE * 1.10:
                action = "Near-term resistance — watch for rejection"
            elif level_price <= CURRENT_PRICE * 1.40:
                action = "Medium-term target — HOLD/TRIM zone"
            else:
                action = "Long-term bull target — trim zone"
        elif level_type == "SUPPORT":
            if level_price >= CURRENT_PRICE * 0.94:
                action = "Immediate support — watch for bounce"
            elif level_price >= CURRENT_PRICE * 0.82:
                action = "GOOD ENTRY zone — add on touch"
            elif level_price >= CURRENT_PRICE * 0.60:
                action = "ELITE BUY zone — size up (within 2% cap)"
            else:
                action = "GENERATIONAL zone — max position (still 2% cap)"
        else:
            action = "<- Current price  |  GOOD ENTRY zone (barely above $58 GE)"

        row_data(ws, r, [level_name, f"${level_price:.2f}", dist_str,
                         level_type, action, "", ""],
                 bg="FEF3C7" if is_cur else level_bg, bold=is_cur,
                 aligns=["left","center","center","center","left","",""])
        ws.row_dimensions[r].height = 16; r += 1

    blank(ws, r); r += 1

    foot = ws.cell(row=r, column=1,
        value=f"Technical levels sourced from weekly chart analysis as of {DATE}. "
              f"All MAs are estimated — verify with live data. OKLO is pre-revenue; technical levels are secondary to NRC milestones. "
              f"Update after each NRC announcement or earnings release. "
              f"Cross-ref: OKLO_Q12026_Company_Update_2026-05-28.md  |  Buying Entries sheet for zone context. "
              f"GOOD ENTRY zone: ${58}–${82}  |  ELITE BUY: ${44}  |  HARD STOP: $22  |  MAX POSITION: 1-2%.")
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
    print(f"\nKey levels summary (OKLO):")
    print(f"  Current: ${CURRENT_PRICE}  (down {round((1-CURRENT_PRICE/WEEK_52_HIGH)*100)}% from ATH ${WEEK_52_HIGH})")
    print(f"  Immediate resistance: $72-$75 (near-term ceiling / 50W MA)")
    print(f"  HOLD line (model): $82")
    print(f"  Street Average: $95  |  200W MA: ~$90")
    print(f"  TRIM line (model, Tier 5 cap): $150")
    print(f"  52-week ATH: ${WEEK_52_HIGH}")
    print(f"  Immediate support: $65 (20W MA)")
    print(f"  GOOD ENTRY line: $58")
    print(f"  52-week low: ${WEEK_52_LOW}")
    print(f"  GENERATIONAL zone: $32-$37")
    print(f"  HARD STOP: $22")


if __name__ == "__main__":
    main()
