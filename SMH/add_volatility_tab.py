#!/usr/bin/env python3
"""
SMH add_volatility_tab.py
Adds / replaces a "High Volatility Events" sheet in SMH_DCF_Model_2026-05-29.xlsx.
Covers: NVDA/AMD/ASML earnings, Computex, FOMC, export control updates, CapEx events.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

WORKBOOK   = Path(__file__).parent / "SMH_DCF_Model.xlsx"
SHEET_NAME = "High Volatility Events"

TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def _fill(h):
    return PatternFill("solid", fgColor=h)

def _bd():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)

def sec(ws, r, text, cols=5):
    c = ws.cell(row=r, column=1, value=text)
    c.font = Font(name=TNR, bold=True, size=11, color="FFFFFF")
    c.fill = _fill("1F4E79")
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cols)
    ws.row_dimensions[r].height = 18

def hdr(ws, r, labels, cols=5):
    for j, txt in enumerate(labels, start=1):
        c = ws.cell(row=r, column=j, value=txt)
        c.font = Font(name=TNR, bold=True, size=10)
        c.fill = _fill("D9E1F2")
        c.alignment = Alignment(horizontal="center")
        c.border = _bd()

def row_data(ws, r, cols_vals, bg=None):
    for j, v in enumerate(cols_vals, start=1):
        c = ws.cell(row=r, column=j, value=v)
        c.font = Font(name=TNR, size=10)
        c.alignment = Alignment(horizontal="left" if j in (2,4,5) else "center",
                                 wrap_text=(j == 5))
        c.border = _bd()
        if bg:
            c.fill = _fill(bg)

# -- Event data ---------------------------------------------------------------
# (Date, Event, Type, Vol Level, Notes)
# Type: EARN=Earnings, CONF=Conference, MACRO=Macro/Fed, POLICY=Export Control/Policy, IND=Industry

EVENTS = [
    ("Jun 2-5, 2026",      "Computex — NVDA/AMD Product Announcements",         "CONF",   "Very High",
     "Computex Taipei — NVDA CEO Jensen Huang keynote expected. Watch for: GB300 roadmap update, "
     "NVLink Fusion partner ecosystem expansion, Blackwell architecture 2H 2026 ramp detail, "
     "AMD MI350/MI400 competitive response. Major AI chip narrative catalyst; ETF typically moves 3-5% on NVDA Computex news."),
    ("Jun 18, 2026",       "FOMC Rate Decision",                                "MACRO",  "Moderate",
     "Federal Reserve interest rate decision. Semi stocks are rate-sensitive (high-multiple). "
     "Surprise cut = bullish for SMH multiples. Hold/hike = neutral-negative for P/E compression. "
     "More important for ASML and longer-duration names than NVDA near-term."),
    ("Jun 24, 2026",       "Micron Q3 FY2026 Earnings  (MU — 4% of SMH)",      "EARN",   "Very High",
     "Micron is the primary HBM supply/demand barometer. Watch: HBM3E allocation status vs SK Hynix; "
     "DRAM pricing trend; data center vs consumer split; FY2026 revenue guide update. "
     "Strong MU guide = AI memory demand confirmed = SMH bullish. Weak = cycle concern."),
    ("Jun 2026 (TBD)",     "Broadcom Q2 FY2026 Earnings  (AVGO — ~7% of SMH)",  "EARN",   "High",
     "Broadcom custom ASIC business for Google TPUs and Meta MTIA is a key AI revenue barometer. "
     "Also: VMware enterprise software integration; networking SoC demand. "
     "AI semiconductor revenue growing >$12B annually — confirms hyperscaler custom chip strategy."),
    ("Jul 2026 (TBD)",     "ASML Q2 2026 Earnings  (ASML — ~8% of SMH)",        "EARN",   "High",
     "ASML order backlog is the leading indicator for 2026-2027 semiconductor CapEx cycle. "
     "Watch: EUV system order intake; China revenue (existing vs new orders); N2 CoWoS demand. "
     "ASML orders dropped in Q1 2026 — Q2 recovery needed to confirm AI-driven WFE upcycle."),
    ("Jul 2026 (TBD)",     "Lam Research Q4 FY2026 Earnings  (LRCX — ~4%)",     "EARN",   "Moderate",
     "Etch equipment demand for leading-edge nodes; China revenue (~30%) is key risk. "
     "LRCX China export restriction impact on 2026 revenue guidance is most important item."),
    ("Jul 30, 2026",       "FOMC Rate Decision",                                "MACRO",  "Moderate",
     "Second FOMC decision before NVDA earnings. Rate path affects high-multiple tech valuations. "
     "Market pricing 1-2 cuts by year-end 2026 as of May 2026. Any surprise = semi volatility."),
    ("Aug 26, 2026",       "NVDA Q2 FY2027 Earnings  (NVDA — ~25% of SMH)",     "EARN",   "Very High",
     "MOST CRITICAL EVENT for SMH. NVDA reports August (approximate). Watch: Blackwell GB200 NVL72 "
     "system revenue recognition; data center guidance for FY2027Q3; hyperscaler order commentary; "
     "China H20 ban revenue impact; Hopper vs Blackwell mix; gross margin trend (Blackwell "
     "complex manufacturing costs). A 10% NVDA move = ~2.5% SMH move (25% weight x beta)."),
    ("Aug 2026 (TBD)",     "AMD Q2 2026 Earnings  (AMD — ~5% of SMH)",           "EARN",   "High",
     "AMD MI300X data center GPU ramp vs NVDA. Watch: AI accelerator revenue (was $3.8B Q1 2026 annual run rate); "
     "MI350/MI400 competitive positioning; x86 server CPU share; PC recovery. "
     "AMD is a proxy for 'NVDA alternative' demand — strong AMD AI rev = healthy market."),
    ("Aug 2026 (est.)",    "Applied Materials Q3 FY2026 Earnings  (AMAT — ~4%)", "EARN",   "Moderate",
     "CVD/PVD equipment for N3/N2 at TSMC and Samsung. China revenue (~30%) key watch. "
     "AMAT is the broadest equipment bellwether — results confirm overall WFE capex trend."),
    ("Sep 2026 (est.)",    "LRCX/KLAC Earnings Cycle",                           "EARN",   "Moderate",
     "Lam Research and KLA Corp late-September earnings. Final equipment cycle confirmation "
     "before NVDA Blackwell ramp translates into WFE orders. China exposure remains ~30% for both."),
    ("Sep 17, 2026",       "FOMC Rate Decision  (third 2026 FOMC)",              "MACRO",  "Moderate",
     "Third 2026 FOMC. By this point rate path clearer. If cutting, semi multiples re-rate higher. "
     "If on hold or hiking, P/E compression headwind continues into Q4 2026."),
    ("Oct 2026 (est.)",    "TSMC Q3 2026 Earnings  (TSM — ~11% of SMH)",         "EARN",   "High",
     "TSMC monthly revenue data (released monthly) plus quarterly call. Key watch: "
     "N3 (Blackwell) and N2 wafer starts; CoWoS advanced packaging capacity; "
     "2027 CapEx guidance for N2/N1.4 nodes; Taiwan geopolitical risk assessment from management."),
    ("Ongoing",            "US-China Export Control Updates  (BIS Policy)",      "POLICY", "Very High",
     "Bureau of Industry and Security (BIS) can issue new rules at any time. "
     "Watch: H20 GPU ban expansion to HBM or memory; A100/H100 ban enforcement updates; "
     "Dutch ASML export license restrictions (already in force). "
     "Each export control tightening = $5-10B+ China revenue risk for NVDA/AMAT/LRCX/ASML. "
     "Any escalation announcement can move SMH -3 to -8% in a single session."),
    ("Ongoing",            "Hyperscaler AI CapEx Guidance  (MSFT/GOOG/AMZN/META)", "MACRO", "Very High",
     "Every hyperscaler earnings call data point that cites AI infrastructure spend is a SMH catalyst. "
     "Watch for: CapEx guidance increases (bullish), deferrals (bearish), power constraints (bullish for NVDA). "
     "MSFT/AMZN/GOOG/META combined AI CapEx >$250B in 2026 — any 10% cut = semiconductor demand shock."),
    ("Ongoing",            "Sovereign AI / Government GPU Demand",               "MACRO",  "High",
     "Saudi Arabia, UAE, EU nations, India, Japan — all building national AI infrastructure with NVDA chips. "
     "Sovereign AI orders are NVDA's $5-10B incremental revenue opportunity beyond hyperscalers. "
     "Watch: NVDA partnership announcements with national governments; chip diplomacy deals."),
    ("Ongoing",            "NVDA Blackwell GB200/NVL72 Production Ramp",         "IND",    "Very High",
     "Blackwell GB200 NVL72 systems are the most complex compute systems ever built. "
     "Cooling (direct liquid), power, yield, and supply chain logistics are execution risks. "
     "Any delay announcement = -10% NVDA = -2.5% SMH. Any pull-in (faster ramp) = opposite. "
     "TSMC CoWoS capacity is the primary bottleneck — watch TSMC monthly revenue for confirmation."),
    ("Ongoing",            "Taiwan Geopolitical Risk  (Structural ETF Tail)",    "POLICY", "High",
     "TSMC manufactures ~90% of the world's most advanced chips in Taiwan. "
     "Any military tension escalation in the Taiwan Strait = immediate TSMC ADR selloff = SMH impact. "
     "Taiwan risk is the single largest tail risk for SMH — cannot be hedged easily. "
     "Position sizing should reflect this; max 5% of portfolio."),
]

TYPE_BG = {
    "EARN":   "EDE9FE",   # purple
    "CONF":   "DCFCE7",   # green
    "MACRO":  "DBEAFE",   # blue — Fed/macro
    "POLICY": "FEE2E2",   # red — export controls
    "IND":    "FEF9C3",   # yellow — industry
}
VOL_BOLD = {"Very High", "High"}

# -- Build / replace sheet ----------------------------------------------------
wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]
ws = wb.create_sheet(SHEET_NAME)

ws.column_dimensions["A"].width = 22
ws.column_dimensions["B"].width = 48
ws.column_dimensions["C"].width = 8
ws.column_dimensions["D"].width = 12
ws.column_dimensions["E"].width = 62

ws["A1"].value = "VANECK SEMICONDUCTOR ETF (SMH) — HIGH VOLATILITY EVENTS CALENDAR"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:E1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = ("As of May 29, 2026  |  ETF events are earnings + macro + export control policy  |  "
                  "EARN=Earnings  CONF=Conference  MACRO=Fed/CapEx  POLICY=Export Controls  IND=Industry")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:E2")
ws["A2"].alignment = Alignment(horizontal="center")

ws["A3"].value = ("TIER 5 ETF: NVDA (~25% weight) is the primary driver. A single NVDA earnings miss or "
                  "export control expansion can move the ETF -5 to -10% in a session. "
                  "Monitor AI CapEx trajectory and US-China policy as primary thesis drivers. "
                  "Max 3-5% portfolio position.")
ws["A3"].font = font("1E3A5F", bold=True, size=9)
ws["A3"].fill = _fill("EFF6FF")
ws["A3"].alignment = Alignment(horizontal="left", wrap_text=True)
ws.merge_cells("A3:E3")
ws.row_dimensions[3].height = 32

# Legend
sec(ws, 5, "EVENT TYPE LEGEND & COLOR KEY")
legends = [
    ("EARN",   "EDE9FE", "Earnings — NVDA (most critical), ASML, AVGO, AMD, MU, LRCX, AMAT, KLAC, TSMC"),
    ("CONF",   "DCFCE7", "Conferences — Computex (NVDA/AMD product announcements); GTC; Flash Memory Summit"),
    ("MACRO",  "DBEAFE", "Macro/CapEx — FOMC rate decisions; hyperscaler AI CapEx guidance; sovereign AI orders"),
    ("POLICY", "FEE2E2", "Export Controls — BIS/Commerce Dept rulings; ASML Netherlands restrictions; China tariffs"),
    ("IND",    "FEF9C3", "Industry — Blackwell ramp updates; WFE cycle; Taiwan geopolitical risk; HBM supply"),
]
for i, (typ, color, desc) in enumerate(legends):
    r = 6 + i
    ws.cell(row=r, column=1, value=typ).font = Font(name=TNR, bold=True, size=10)
    ws.cell(row=r, column=1).fill = _fill(color)
    ws.cell(row=r, column=1).border = _bd()
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=2, value=desc).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)

# Main event table
sec(ws, 13, "FULL EVENT CALENDAR  (chronological)")
hdr(ws, 14, ["Date", "Event", "Type", "Vol. Impact", "Trading Notes"])

for i, (date, event, etype, vol, notes) in enumerate(EVENTS):
    r = 15 + i
    bg = TYPE_BG.get(etype, "FFFFFF")
    row_data(ws, r, [date, event, etype, vol, notes], bg=bg)
    if vol in VOL_BOLD:
        ws.cell(row=r, column=2).font = Font(name=TNR, size=10, bold=True)
    ws.cell(row=r, column=5).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 44

# Quick summary
r_sum = 15 + len(EVENTS) + 2
sec(ws, r_sum, "TRADER'S QUICK SUMMARY — SMH TIER 5 ETF")
summary = (
    "HIGHEST-IMPACT UPCOMING: NVDA Q2 FY2027 Earnings (~Aug 26, 2026) — 25% ETF weight; +-10% NVDA = +-2.5% SMH\n"
    "NEAR-TERM CATALYST: Computex (Jun 2-5) — NVDA GB300/Rubin roadmap; AMD MI400 response\n"
    "CRITICAL MACRO: US-China export control updates (ongoing, any day) — $10B+ NVDA/AMAT/LRCX China rev at risk\n"
    "BULL CATALYST #1: NVDA Blackwell ramp ahead of schedule + hyperscaler pull-in of orders -> $300+\n"
    "BULL CATALYST #2: US-China trade deal includes AI chip carve-outs -> removes export control premium\n"
    "BEAR CATALYST #1: BIS expands H20 ban to all AI chips / adds HBM -> NVDA guides -$8-10B China rev\n"
    "BEAR CATALYST #2: Hyperscaler AI CapEx deferrals (e.g., MSFT $60B cut) -> semiconductor order slowdown\n"
    "POSITION RULE: Max 3-5% portfolio total. NVDA concentration means SMH is more volatile than typical ETF."
)
ws.cell(row=r_sum+1, column=1, value=summary).font = font("000000", size=10)
ws.cell(row=r_sum+1, column=1).alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells(start_row=r_sum+1, start_column=1, end_row=r_sum+1+6, end_column=5)
ws.row_dimensions[r_sum+1].height = 130

wb.save(WORKBOOK)
print(f"High Volatility Events sheet added -> {WORKBOOK}")
print(f"  {len(EVENTS)} events catalogued")
print(f"  Next key catalyst: Computex Jun 2-5 (NVDA/AMD product announcements)")
print(f"  Most critical event: NVDA Q2 FY2027 Earnings (~Aug 26, 2026)")
print(f"  Ongoing risk: US-China export control updates (any day)")
