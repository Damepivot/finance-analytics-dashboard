#!/usr/bin/env python3
"""
LITE add_volatility_tab.py
Adds / replaces a "High Volatility Events" sheet in LITE_DCF_Model_2026-05-21.xlsx.
Covers: earnings, photonics/optical conferences, hyperscaler CapEx, Apple product cycle.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

WORKBOOK   = Path(__file__).parent / "LITE_DCF_Model.xlsx"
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

EVENTS = [
    # --- PAST ---
    ("Mar 2-6, 2026",    "OFC 2026 — San Francisco (Optical Fiber Conference)",  "CONF", "High",
     "Industry-defining optical networking event; LITE typically presents; datacenter interconnect demand signaled"),
    ("May 2026",         "CLEO 2026 — San Jose (Conference on Lasers & Electro-Optics)", "CONF","Moderate",
     "Academic/industry photonics; AI transceiver demand discussed; LITE technology presentations"),
    ("May 18, 2026",     "Q3 FY2026 Earnings  (Reported)",                       "EARN", "Very High",
     "BEAT: Revenue $785M vs $694M est; EPS $1.84 vs $1.31 est; stock +11% day-of; gap-up from $885→$965+"),
    # --- UPCOMING ---
    ("May 27-30, 2026",  "ECTC 2026 — Dallas (Electronic Components & Technology)", "CONF","Low-Mod",
     "Semiconductor packaging and component interconnect trends; AI chip packaging demand for transceivers"),
    ("Jun 9-11, 2026",   "Apple WWDC 2026",                                       "PROD", "Moderate",
     "Apple AI/vision hardware announcements; LITE supplies 3D sensing lasers for Face ID / LiDAR; watch for design wins"),
    ("Aug 13, 2026",     "Q4 FY2026 Earnings  (est.)",                            "EARN", "Very High",
     "Follow-up to massive Q3 beat; AI datacenter laser revenue trajectory; FY2027 guide critical for valuation"),
    ("Aug 17-19, 2026",  "Hot Chips 2026 — Stanford",                             "CONF", "Moderate",
     "AI chip architectures; optical interconnect demand signals from chip designers; LITE beneficiary"),
    ("Sep 8, 2026",      "Apple iPhone 18 Reveal  (est.)",                        "PROD", "High",
     "LITE supplies Face ID lasers and LiDAR; iPhone unit estimates drive LITE consumer segment; watch for design-win news"),
    ("Sep 14-18, 2026",  "ECOC 2026 (European Conference on Optical Communications)", "CONF","Moderate",
     "European optical networking; 800G/1.6T transceiver standards; LITE product roadmap discussions"),
    ("Nov 12, 2026",     "Q1 FY2027 Earnings  (est.)",                            "EARN", "Very High",
     "First quarter post-massive Q3 beat; AI laser revenue sustainability; ROCE and margin expansion update"),
    ("Nov 16-20, 2026",  "SC26 — Supercomputing Conference",                      "CONF", "High",
     "HPC + AI optical interconnect; AI cluster networking standards; 1.6T transceiver adoption timeline"),
    ("Feb 11, 2027",     "Q2 FY2027 Earnings  (est.)",                            "EARN", "Very High",
     "Valentine's quarter; FY2027 midpoint; AI laser revenue mix and gross margin expansion"),
    ("Mar 1-5, 2027",    "OFC 2027",                                              "CONF", "High",
     "Next major optical networking event; 1.6T standards ratification; LITE pipeline update"),
    # --- ONGOING / MACRO ---
    ("Ongoing",          "Hyperscaler CapEx Announcements (MSFT/GOOG/AMZN/META)",  "MACRO","Very High",
     "LITE sells AI datacenter transceivers to hyperscalers; capex guides = direct LITE revenue signal"),
    ("Ongoing",          "NVIDIA / Broadcom AI Cluster Orders",                   "MACRO","High",
     "NVDA DGX/GB200 NVL72 clusters use LITE 800G/1.6T transceivers; NVDA earnings = LITE demand indicator"),
    ("Ongoing",          "800G → 1.6T Datacenter Transition",                    "PROD", "High",
     "Speed upgrade cycle drives ASP + volume uplift for LITE; any delay or acceleration = significant P&L impact"),
    ("Ongoing",          "Apple iPhone Design Win Cycle",                         "PROD", "Moderate",
     "Annual iPhone refresh; LITE 3D sensing / LiDAR = ~25-30% of revenue; consumer electronics segment"),
    ("Ongoing",          "China Export Controls (Optical / Photonics)",           "MACRO","Moderate",
     "US-China tech restrictions; LITE has some China exposure; BIS Entity List additions can affect supply chain"),
]

TYPE_BG = {
    "EARN":  "FEE2E2",
    "CONF":  "DBEAFE",
    "MACRO": "FEF9C3",
    "PROD":  "EDE9FE",
}
VOL_BOLD = {"Very High", "High"}

wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]
ws = wb.create_sheet(SHEET_NAME)

ws.column_dimensions["A"].width = 22
ws.column_dimensions["B"].width = 44
ws.column_dimensions["C"].width = 10
ws.column_dimensions["D"].width = 12
ws.column_dimensions["E"].width = 55

ws["A1"].value = "LUMENTUM HOLDINGS (LITE) — HIGH VOLATILITY EVENTS CALENDAR"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:E1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22
ws["A2"].value = ("As of May 21, 2026  |  Events that historically cause ≥3% intraday moves in LITE  |  "
                  "EARN=Earnings  CONF=Conference  MACRO=Regulatory/Macro  PROD=Product/Partner")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:E2")
ws["A2"].alignment = Alignment(horizontal="center")

sec(ws, 4, "EVENT TYPE LEGEND & COLOR KEY")
legends = [
    ("EARN", "FEE2E2", "Quarterly earnings — typically ±8-15% move; LITE has high earnings volatility"),
    ("CONF", "DBEAFE", "Optical/photonics conferences — technology signals, product roadmap reveals"),
    ("MACRO","FEF9C3", "Macro events — hyperscaler CapEx, export controls, AI demand indicators"),
    ("PROD", "EDE9FE", "Product cycle events — Apple iPhone, AI cluster orders, transceiver standards"),
]
for i, (typ, color, desc) in enumerate(legends):
    r = 5 + i
    ws.cell(row=r, column=1, value=typ).font = Font(name=TNR, bold=True, size=10)
    ws.cell(row=r, column=1).fill = _fill(color)
    ws.cell(row=r, column=1).border = _bd()
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=2, value=desc).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)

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

r_sum = 13 + len(EVENTS) + 2
sec(ws, r_sum, "TRADER'S QUICK SUMMARY")
summary = (
    "★  NEXT CATALYST: Q4 FY2026 Earnings Aug 13, 2026 (est.) — VERY HIGH VOLATILITY (follow-on to massive Q3 beat)\n"
    "★  EARNINGS CALENDAR: Q4 Aug 13 → Q1 Nov 12 → Q2 Feb 11, 2027 — historically 8-15% day-of moves\n"
    "★  KEY PROXY: NVIDIA earnings (May 28) and hyperscaler CapEx guides = leading indicator for LITE revenue\n"
    "★  CONSUMER WILDCARD: Apple iPhone design wins / WWDC announcements affect LITE 3D sensing segment\n"
    "★  CONFERENCE SIGNAL: OFC (March) is the most important optical conference; LITE often announces products\n"
    "★  1.6T TRANSITION: Watch for 1.6T transceiver adoption news — biggest ASP/volume driver for next 2 years"
)
ws.cell(row=r_sum+1, column=1, value=summary).font = font("000000", size=10)
ws.cell(row=r_sum+1, column=1).alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells(start_row=r_sum+1, start_column=1, end_row=r_sum+1+5, end_column=5)
ws.row_dimensions[r_sum+1].height = 100

wb.save(WORKBOOK)
print(f"High Volatility Events sheet added → {WORKBOOK}")
