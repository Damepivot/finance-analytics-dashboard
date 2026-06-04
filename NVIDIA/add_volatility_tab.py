#!/usr/bin/env python3
"""
NVDA add_volatility_tab.py
Adds / replaces a "High Volatility Events" sheet in NVDA_DCF_Model_2026-05-21.xlsx.
Covers: earnings, GPU/AI conferences, export-control events, hyperscaler capex announcements.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

WORKBOOK   = Path(__file__).parent / "NVDA_DCF_Model.xlsx"
SHEET_NAME = "High Volatility Events"

TNR = "Times New Roman"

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
    for j, v in enumerate(cols_vals, start=1):
        c = ws.cell(row=r, column=j, value=v)
        c.font = Font(name=TNR, size=10)
        c.alignment = Alignment(horizontal="left" if j in (2,4,5) else "center",
                                 wrap_text=(j == 5))
        c.border = _bd()
        if bg:
            c.fill = _fill(bg)

# ── Event data ────────────────────────────────────────────────────────────────
# (Date, Event, Type, Vol Level, Notes)
# Type colors: EARN=FEE2E2, CONF=DBEAFE, MACRO=FEF9C3, PROD=EDE9FE, PAST=F3F4F6

EVENTS = [
    # --- PAST (last 6 months, for context) ---
    ("Jan 6-9, 2026",    "CES 2026 — Las Vegas",                      "CONF", "High",
     "Jensen Huang keynote; Blackwell NIM / DGX announcements; sets AI PC narrative for year"),
    ("Mar 17-21, 2026",  "GTC 2026 — San Jose",                       "CONF", "Very High",
     "NVIDIA's flagship event; new product reveals; roadmap keynote by Jensen; market-moving historically"),
    ("Feb 26, 2026",     "Q4 FY2026 Earnings",                        "EARN", "Very High",
     "Blackwell ramp confirmation; data-center revenue beat; H20 restrictions; FY2027 guide issued"),
    ("Apr 2026",         "US Export Control Updates (H20)",            "MACRO","High",
     "US Commerce Dept H20 export restrictions tightened; NVDA flagged ~$5.5B inventory charge"),
    ("May 18-21, 2026",  "Microsoft Build 2026",                       "PROD", "Moderate",
     "Azure AI capacity announcements; Copilot stack updates; confirms NVDA GPU demand from MSFT"),
    # --- UPCOMING ---
    ("May 20, 2026",     "Q1 FY2027 Earnings  ✅ COMPLETED",           "EARN", "Very High",
     "Beat: EPS $1.87 vs $1.78 est · Rev $81.6B vs $79.2B · DC +92% YoY · $1T order book through 2027 · GM 75.0% · H20 ban ~$5.5B charge absorbed · Q2 guided ~$45B"),
    ("Jun 1, 2026",      "GTC Taipei Keynote — Jensen Huang",          "CONF", "Very High",
     "Jensen Huang keynote at Taipei Music Center 11am TWN (May 31 8pm PT). Vera Rubin ramp update expected; AI factory / physical AI roadmap; any supply commentary moves stock"),
    ("Jun 2-5, 2026",    "Computex 2026 — Taipei Nangang",             "CONF", "High",
     "AMD/Intel/Qualcomm also keynoting; competitive GPU benchmarks; NVIDIA partner ecosystem announcements; AI PC chip announcements"),
    ("Jun 8-12, 2026",   "Apple WWDC 2026",                            "CONF", "Low-Mod",
     "Apple AI/silicon; not directly NVDA but shapes AI chip narrative; NVDA not exposed"),
    ("Aug 17-19, 2026",  "Hot Chips 2026 — Stanford",                  "CONF", "Moderate",
     "Academic/industry chip presentations; architectural details on Blackwell/Rubin shared"),
    ("Aug 26, 2026",     "Q2 FY2027 Earnings  (confirmed)",            "EARN", "Very High",
     "Key quarter: first full Vera Rubin ramp update; data-center bookings; FY2027 guide update; China H20 sales replacement thesis"),
    ("Sep 15-18, 2026",  "AWS Summit / Partner Network Events",        "PROD", "Moderate",
     "Cloud hyperscaler capex commitments; NVDA GPU orders signal; AI inference demand"),
    ("Nov 16-20, 2026",  "SC26 — Supercomputing Conference",           "CONF", "High",
     "HPC + AI workloads; NVDA DGX / NIM showcases; major enterprise customer announcements"),
    ("Nov 19, 2026",     "Q3 FY2027 Earnings  (est.)",                 "EARN", "Very High",
     "Rubin GPU roadmap update likely; NIM platform traction; data-center capex cycle clarity"),
    ("Dec 1-5, 2026",    "AWS re:Invent 2026 — Las Vegas",             "PROD", "High",
     "Amazon CapEx + AWS H200/B200 commitments; NVDA GPU demand proxy; Trainium vs NVDA debate"),
    ("Jan 5-8, 2027",    "CES 2027 — Las Vegas",                       "CONF", "High",
     "Annual Jensen keynote; Rubin architecture preview; AI PC adoption metrics"),
    ("Feb 25, 2027",     "Q4 FY2027 Earnings  (est.)",                 "EARN", "Very High",
     "Full-year Blackwell ramp recap; FY2028 guide; Rubin GPU mass production timeline"),
    ("Mar 16-20, 2027",  "GTC 2027",                                   "CONF", "Very High",
     "Expected: Rubin GPU reveal; NVDA NIM platform V2; next-gen DGX system announcement"),
    # --- ONGOING ---
    ("Ongoing",          "US-China Export Controls (Commerce Dept)",   "MACRO","Very High",
     "Any tightening of AI chip exports to China = 5-10% single-day moves; watch for Entity List"),
    ("Ongoing",          "Hyperscaler CapEx Announcements",            "MACRO","High",
     "MSFT/GOOG/AMZN/META quarterly capex guidance directly signals NVDA GPU demand"),
    ("Ongoing",          "Blackwell Yield & Supply Reports",           "PROD", "High",
     "Supply chain checks, channel checks, analyst reports on CoWoS packaging capacity"),
    ("Ongoing",          "EU AI Act Implementation",                   "MACRO","Low-Mod",
     "Compliance requirements for AI systems; indirect regulatory pressure on NVDA customers"),
]

TYPE_BG = {
    "EARN":  "FEE2E2",
    "CONF":  "DBEAFE",
    "MACRO": "FEF9C3",
    "PROD":  "EDE9FE",
}
VOL_BOLD = {"Very High", "High"}

# ── Build / replace sheet ─────────────────────────────────────────────────────
wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]
ws = wb.create_sheet(SHEET_NAME)

ws.column_dimensions["A"].width = 18
ws.column_dimensions["B"].width = 38
ws.column_dimensions["C"].width = 10
ws.column_dimensions["D"].width = 12
ws.column_dimensions["E"].width = 55

ws["A1"].value = "NVIDIA CORP. (NVDA) — HIGH VOLATILITY EVENTS CALENDAR"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:E1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22
ws["A2"].value = ("As of May 27, 2026  |  Events that historically cause ≥3% intraday moves in NVDA  |  "
                  "EARN=Earnings  CONF=Conference  MACRO=Regulatory/Macro  PROD=Product/Partner")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:E2")
ws["A2"].alignment = Alignment(horizontal="center")

# Legend
sec(ws, 4, "EVENT TYPE LEGEND & COLOR KEY")
legends = [
    ("EARN", "FEE2E2", "Quarterly earnings reports — typically ±5-15% move day-of"),
    ("CONF", "DBEAFE", "GPU/AI conferences & tech summits — product announcements, keynotes"),
    ("MACRO","FEF9C3", "Regulatory / macro events — export controls, capex guidance"),
    ("PROD", "EDE9FE", "Product launches & partner events — demand signal proxies"),
]
for i, (typ, color, desc) in enumerate(legends):
    r = 5 + i
    ws.cell(row=r, column=1, value=typ).font = Font(name=TNR, bold=True, size=10)
    ws.cell(row=r, column=1).fill = _fill(color)
    ws.cell(row=r, column=1).border = _bd()
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=2, value=desc).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)

# Main event table
sec(ws, 11, "FULL EVENT CALENDAR  (chronological)")
hdr(ws, 12, ["Date", "Event", "Type", "Vol. Impact", "Trading Notes"])

for i, (date, event, etype, vol, notes) in enumerate(EVENTS):
    r = 13 + i
    bg = TYPE_BG.get(etype, "FFFFFF")
    row_data(ws, r, [date, event, etype, vol, notes], bg=bg)
    if vol in VOL_BOLD:
        ws.cell(row=r, column=2).font = Font(name=TNR, size=10, bold=True)
    ws.cell(row=r, column=5).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 30

# Quick summary
r_sum = 13 + len(EVENTS) + 2
sec(ws, r_sum, "TRADER'S QUICK SUMMARY")
summary = (
    "★  Q1 FY2027 COMPLETED May 20 ✅ (Beat: $81.6B rev, EPS $1.87, $1T order book) → NEXT: GTC Taipei Jun 1 → Computex Jun 2-5 → Q2 Aug 26 → Q3 Nov 19 → Q4 Feb 25, 2027\n"
    "★  HIGHEST-IMPACT RECURRING: Earnings (May 20✅ / Aug 26 / Nov 19 / Feb 25) + GTC Mar 16-20 + CES Jan 5-8\n"
    "★  WILDCARD RISK: US export control updates (can trigger -10% in hours; no warning)\n"
    "★  DEMAND SIGNAL: Hyperscaler CapEx guidance in their own earnings calls (MSFT/GOOG/AMZN/META)\n"
    "★  SUPPLY SIGNAL: CoWoS packaging capacity reports from TSMC; Blackwell yield channel checks\n"
    "★  CONSIDER: Reducing position or buying puts 2-3 days before earnings; IV crush after"
)
ws.cell(row=r_sum+1, column=1, value=summary).font = font("000000", size=10)
ws.cell(row=r_sum+1, column=1).alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells(start_row=r_sum+1, start_column=1, end_row=r_sum+1+5, end_column=5)
ws.row_dimensions[r_sum+1].height = 100

wb.save(WORKBOOK)
print(f"High Volatility Events sheet added → {WORKBOOK}")
