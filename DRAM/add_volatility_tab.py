#!/usr/bin/env python3
"""
DRAM add_volatility_tab.py
Adds / replaces the "High Volatility Events" sheet in DRAM_Holdings_Model_2026-05-24.xlsx.
Events driven by top holdings earnings (Micron, SK Hynix, Samsung) + memory cycle macro.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

WORKBOOK   = Path(__file__).parent / "DRAM_Holdings_Model.xlsx"
SHEET_NAME = "High Volatility Events"
TNR        = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def _fill(h):
    return PatternFill("solid", fgColor=h)

def _bd():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)

def sec(ws, r, text, cols=7):
    c = ws.cell(row=r, column=1, value=text)
    c.font = Font(name=TNR, bold=True, size=11, color="FFFFFF")
    c.fill = _fill("1F4E79")
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cols)
    ws.row_dimensions[r].height = 18

def hdr(ws, r, labels):
    for j, txt in enumerate(labels, start=1):
        c = ws.cell(row=r, column=j, value=txt)
        c.font = Font(name=TNR, bold=True, size=10)
        c.fill = _fill("D9E1F2")
        c.alignment = Alignment(horizontal="center")
        c.border = _bd()

def row_data(ws, r, cols_vals, bg=None):
    for j, vv in enumerate(cols_vals, start=1):
        c = ws.cell(row=r, column=j, value=vv)
        c.font = Font(name=TNR, size=10)
        c.alignment = Alignment(horizontal="left" if j in (2, 5) else "center",
                                 wrap_text=(j == 5))
        c.border = _bd()
        if bg:
            c.fill = _fill(bg)

CATEGORIES = {
    "EARN": "Earnings",
    "MACRO": "Macro/Trade",
    "TECH":  "Technology",
    "COMP":  "Competitive",
    "CONF":  "Conference",
}

# (Date, Event, Category, Volatility, Description)
EVENTS = [
    # ── PAST ──
    ("Apr 23, 2026", "SK Hynix Q1 2026 Earnings  (Reported)",
     "EARN", "Very High",
     "Beat by wide margin. Revenue KRW 52.6T (+198% YoY), op profit KRW 37.6T (+405%), 72% operating margin — record in company history. "
     "Confirmed HBM3E supply shortage through 2027+. Customers booking years ahead. "
     "Primary validation of DRAM ETF thesis. ETF surged ~20%+ in days following report."),

    ("May 11, 2026", "UBS Raises SK Hynix PT to 1.7M KRW",
     "CONF", "High",
     "UBS upgraded SK Hynix EPS estimates by 22% (FY2026) and 29% (FY2027). PT raised 1.55M → 1.7M KRW. "
     "Cited 'a memory super-cycle unseen in nearly 30 years.' "
     "Additional analyst upgrades followed across memory sector."),

    ("May 19, 2026", "Mizuho Raises Micron (MU) PT to $800",
     "CONF", "Moderate",
     "Mizuho raised MU target from $740 to $800. Cites AI memory shortage extending through 2027. "
     "MU current ~$745. Near-term catalyst ahead of Q3 FY2026 earnings."),

    # ── UPCOMING ──
    ("Jun 25, 2026",   "Micron Q3 FY2026 Earnings  (Expected)",
     "EARN", "Very High",
     "Most critical near-term catalyst for DRAM ETF. Q3 guide: $33.5B ± $750M revenue, ~81% GM, EPS $19.15 ± $0.40. "
     "Markets will assess: (1) Does actual revenue hit $33-34B? (2) Is Q4 guidance tracking FY2026 consensus EPS $57.71? "
     "(3) Is HBM ramp on track for 25-30% share by 2027? "
     "Beat+raise = ETF likely tests/breaks ATH $56.38, targets $60-65. "
     "Miss = ETF re-tests $44-48 support zone."),

    ("Jul 2026",       "SK Hynix Q2 2026 Earnings  (Expected)",
     "EARN", "Very High",
     "Second most critical catalyst. Key questions: (1) Can SK Hynix sustain 70%+ operating margins? "
     "(2) Is HBM3E pricing holding vs Samsung HBM4 competitive pressure? "
     "(3) Q3 2026 guidance for HBM supply/demand. "
     "SKH is 23.7% of ETF — single largest holding. A miss here = immediate ETF correction. "
     "A beat = strong confirmation of 12-18 month supercycle thesis."),

    ("Jul 31, 2026",   "Samsung Q2 2026 DS Division Results  (Expected)",
     "EARN", "High",
     "Samsung DS (memory) division quarterly results. Key data point: Is HBM4 yield improving? "
     "Samsung (19.8% of ETF) regaining HBM share = bearish for SK Hynix premium. "
     "Samsung losing further share + HBM4 delays = bullish for ETF (SK Hynix margin expansion). "
     "Net: Samsung strong results are bullish for ETF (20% direct holding). Samsung HBM4 cert is mixed."),

    ("Aug 2026",       "NVIDIA Q2 FY2027 Earnings  (Expected)",
     "EARN", "High",
     "Critical indirect catalyst. NVIDIA GPU shipment volumes = forward HBM demand signal. "
     "NVIDIA guides based on datacenter orders, which are committed HBM units from SK Hynix/Micron. "
     "Strong NVDA data center guidance = confirmed HBM demand floor. "
     "Weak GPU guide = immediate risk to memory pricing outlook."),

    ("Q3–Q4 2026",    "Samsung HBM4 NVIDIA Qualification Decision",
     "COMP", "Very High",
     "The single most important competitive event for the DRAM ETF thesis. "
     "Samsung must get HBM4 certified by NVIDIA to regain meaningful HBM share. "
     "If Samsung HBM4 certified AND rapid ramp: SK Hynix loses pricing power → ETF bear risk (SKH 23.7% weight). "
     "If Samsung HBM4 delayed/not certified by Q4 2026: SK Hynix monopoly extends → very bullish for ETF. "
     "Watch: Samsung's own guidance on HBM4 yield and NVIDIA supplier announcements."),

    ("Sep 2026",       "Micron Q4 FY2026 / Full Year 2026 Results",
     "EARN", "High",
     "Full fiscal year 2026 validation for Micron. FY2026 EPS consensus: $57.71 (+651% YoY from $7.68). "
     "HBM share target: 25-30% by end FY2026. NAND recovery adds second tailwind. "
     "If FY2026 tracks consensus AND FY2027 guide approaches $97.77 consensus: "
     "MU re-rates significantly — major ETF upside catalyst."),

    ("Oct–Nov 2026",  "Memory Pricing Cycle Peak Watch",
     "MACRO", "High",
     "TrendForce and DRAMeXchange monthly spot price reports are leading indicators. "
     "A 3-month sequential DRAM spot price decline combined with capex guide-up from suppliers "
     "would signal the beginning of the oversupply cycle. "
     "Watch: monthly TrendForce DRAM contract price reports. Currently +40%+ YoY (H1 2026). "
     "Any turn negative = thesis inflection; reduce position."),

    ("Ongoing",        "US-China Export Controls on Semiconductors",
     "MACRO", "Moderate",
     "US export controls on advanced memory chips to China remain in force. "
     "China is a significant market for Samsung/SK Hynix commodity DRAM (non-HBM). "
     "Escalation of controls: bearish for Samsung (more China-exposed than SKH). "
     "De-escalation: broadly positive. Monitor: BIS semiconductor export rule updates."),

    ("Ongoing",        "AI Hyperscaler Capex Monitoring",
     "MACRO", "High",
     "Microsoft, Google, Meta, Amazon — all guiding record AI infrastructure capex. "
     "Each quarterly earnings from these companies is a demand signal for memory. "
     "Watch: data center capex guidance in Microsoft Q4 FY2026 (July), Google Q2 (July), "
     "Meta Q2 (July), Amazon Q2 (Aug). Any capex reduction = immediate risk to HBM demand thesis."),

    ("Jan 2027",       "SK Hynix Q4 2026 / Full Year 2026",
     "EARN", "Very High",
     "Full year 2026 validation of the HBM supercycle thesis for the ETF's largest holding. "
     "If SK Hynix sustains 65-72% operating margins for full-year 2026, "
     "the memory supercycle thesis is unambiguously confirmed. "
     "Analyst targets will need to be revised significantly upward. "
     "ETF catalyst: full re-rating toward $80-100+ bull scenario range."),
]

# ── Build / Replace Sheet ─────────────────────────────────────────────────────
wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]

idx = len(wb.sheetnames)
ws = wb.create_sheet(SHEET_NAME, idx)

ws.column_dimensions["A"].width = 20
ws.column_dimensions["B"].width = 38
ws.column_dimensions["C"].width = 12
ws.column_dimensions["D"].width = 12
ws.column_dimensions["E"].width = 55
ws.column_dimensions["F"].width = 8
ws.column_dimensions["G"].width = 8

ws["A1"].value = "ROUNDHILL MEMORY ETF (DRAM) — HIGH VOLATILITY EVENTS"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:G1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = ("Date: May 24, 2026  |  Key: EARN=Earnings  COMP=Competitive  MACRO=Macro/Policy  CONF=Analyst  |  "
                  "Primary drivers: Micron Q3 June 2026, SK Hynix Q2 July 2026, Samsung HBM4 qualification")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:G2")
ws["A2"].alignment = Alignment(horizontal="center")

sec(ws, 4, "CATALYSTS & HIGH VOLATILITY EVENTS", 7)
hdr(ws, 5, ["Date", "Event", "Category", "Volatility", "Description / ETF Thesis Impact", "", ""])
ws.merge_cells(start_row=5, start_column=6, end_row=5, end_column=7)

vol_colors = {
    "Very High": "FCA5A5",
    "High":      "FCD34D",
    "Moderate":  "FDE68A",
    "Low":       "D1FAE5",
}

for i, (date, event, cat, vol, desc) in enumerate(EVENTS):
    r = 6 + i
    bg = vol_colors.get(vol, "FFFFFF")
    is_past = any(x in date for x in ["Apr", "May 11", "May 19"])
    row_bg = "E5E7EB" if is_past else bg
    row_data(ws, r, [date, event, CATEGORIES.get(cat, cat), vol, desc, "", ""], bg=row_bg)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
    for col in [5, 6, 7]:
        ws.cell(row=r, column=col).fill = _fill(row_bg)
        ws.cell(row=r, column=col).border = _bd()
    if is_past:
        ws.cell(row=r, column=2).font = font("6B7280", italic=True, size=10)
    else:
        ws.cell(row=r, column=2).font = font("000000", bold=True, size=10)
    ws.row_dimensions[r].height = 54

# ── Summary Note ─────────────────────────────────────────────────────────────
r_note = 6 + len(EVENTS) + 2
ws.cell(row=r_note, column=1,
        value=("Investment Calendar Summary: The two most critical near-term catalysts are "
               "(1) Micron Q3 FY2026 earnings (~June 25, 2026) and (2) SK Hynix Q2 2026 earnings (July 2026). "
               "Together they answer whether the HBM/memory supercycle is tracking toward the base case ($70 ETF) or bear case ($35). "
               "The single biggest unknown is the Samsung HBM4 NVIDIA qualification (Q3-Q4 2026) — "
               "this is the competitive event that could most meaningfully shift the thesis. "
               "If Samsung HBM4 is NOT certified by Q4 2026, SK Hynix pricing power extends and the bull case ($100) becomes more plausible. "
               "If Samsung IS certified and ramps rapidly, SK Hynix's 23.7% ETF weight becomes a headwind. "
               "The AI hyperscaler capex trajectory (Microsoft, Google, Meta, Amazon quarterly earnings) is the ongoing demand-side heartbeat.")).font = font("595959", italic=True, size=9)
ws.merge_cells(start_row=r_note, start_column=1, end_row=r_note+1, end_column=7)
for col in range(1, 8):
    ws.cell(row=r_note, column=col).border = _bd()
ws.row_dimensions[r_note].height = 60

wb.save(WORKBOOK)
print(f"High Volatility Events tab added → {WORKBOOK}")
