#!/usr/bin/env python3
"""
NFLX add_volatility_tab.py
Adds / replaces a "High Volatility Events" sheet in NFLX_DCF_Model_2026-05-21.xlsx.
Covers: earnings, governance events, advertising upfronts, content milestones, live sports.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

WORKBOOK   = Path(__file__).parent / "NFLX_DCF_Model.xlsx"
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
    ("Apr 17, 2026",     "Q1 FY2026 Earnings  (Reported)",                        "EARN", "Very High",
     "Miss: Q2 guide missed all 3 metrics (rev, EPS, op-income); Reed Hastings board exit announced; stock -10%"),
    ("May 2026",         "TV Upfront Season (Advertising Week)",                   "CONF", "Moderate",
     "NFLX advertising commitments for FY2026; ad-tier CPM pricing disclosed; direct revenue impact for ad segment"),
    # --- UPCOMING ---
    ("Jun 3, 2026",      "Reed Hastings Board Departure (Annual Meeting AGM)",     "MACRO","High",
     "Governance milestone; Hastings not standing for re-election; watch for investor reaction to Greg Peters solo"),
    ("Jun 26-29, 2026",  "VidCon 2026 — Anaheim",                                 "PROD", "Low-Mod",
     "Creator/content economy trends; YouTube vs Netflix creator strategy; NFLX content pipeline discussions"),
    ("Jul 15-17, 2026",  "Q2 FY2026 Earnings  ★ KEY QUARTER",                     "EARN", "Very High",
     "Q2 is the make-or-break quarter: did Q2 guide miss reflect one-time reset or structural slowdown? Ad-tier KPIs"),
    ("Sep 10, 2026",     "NFL Thursday Night Football Season Opener (Amazon)",     "PROD", "Moderate",
     "Competitive content benchmark; NFLX does not have NFL; any NFLX sports deal announcement = catalyst"),
    ("Sep 20, 2026",     "Emmy Awards 2026 Ceremony",                              "PROD", "Low-Mod",
     "Awards validate NFLX content quality; significant wins = subscriber/brand marketing boost"),
    ("Sep-Oct 2026",     "Fall Content Slate (Stranger Things, Squid Game S3)",   "PROD", "Moderate",
     "Major show releases drive subscriber adds and ad-tier engagement; subscriber pull-through"),
    ("Oct 14, 2026",     "Q3 FY2026 Earnings  (est.)",                            "EARN", "Very High",
     "Ad-tier revenue run-rate vs $3B target; subscriber adds; content cost discipline; international growth"),
    ("Nov 2026",         "Ad-Supported Tier Expansion Announcements",              "PROD", "Moderate",
     "New ad-tier markets or pricing changes; programmatic ad platform updates; key for $3B FY2026 ad target"),
    ("Dec 25, 2026",     "NFL Christmas Day Games (NFLX Broadcast)",               "PROD", "High",
     "NFLX exclusive NFL Christmas games; viewership data = ad-tier proof point; potential for subscriber announcement"),
    ("Jan 20, 2027",     "Q4 FY2026 Earnings  (est.)",                            "EARN", "Very High",
     "Seasonally strong Q4; Christmas + holiday engagement; Q1 2027 guide; advertising revenue full-year recap"),
    ("Apr 6-9, 2027",    "NAB Show 2027 — Las Vegas",                              "CONF", "Low-Mod",
     "Broadcast/streaming industry event; NFLX technology and advertising platform updates"),
    ("Apr 14, 2027",     "Q1 FY2027 Earnings  (est.)",                            "EARN", "Very High",
     "First anniversary of Q2 guide reset; year-over-year comparison favorable; ad-tier doubling confirmation"),
    # --- ONGOING ---
    ("Ongoing",          "Password Sharing Enforcement Progress",                  "PROD", "Moderate",
     "Any reversal or acceleration in password crackdown = subscriber add volatility; key thesis driver"),
    ("Ongoing",          "Disney+ / Max / Prime Video Competitive News",           "MACRO","Moderate",
     "Competitive subscriber data; content wars; bundle announcements from rivals = sentiment moves"),
    ("Ongoing",          "Ad-Tier Revenue KPIs (CPM, Fill Rate, Reach)",          "PROD", "Moderate",
     "Advertising metrics disclosed quarterly; any shortfall vs $3B FY2026 target = down move"),
    ("Ongoing",          "Content Budget Announcements",                           "PROD", "Moderate",
     "Content spend guidance affects FCF and margin expansion narrative; big slate = cost concern"),
    ("Ongoing",          "SAG-AFTRA / WGA Labor Negotiations",                    "MACRO","Low-Mod",
     "Labor disputes disrupt content production; 2023 strikes cost industry $6B+; renewal risk watch"),
    ("Ongoing",          "Streaming Industry Consolidation News",                  "MACRO","Moderate",
     "M&A rumors (Paramount+, AMC+, etc.) create M&A premium speculation for NFLX; sentiment mover"),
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

ws["A1"].value = "NETFLIX INC. (NFLX) — HIGH VOLATILITY EVENTS CALENDAR"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:E1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22
ws["A2"].value = ("As of May 21, 2026  |  Events that historically cause ≥3% intraday moves in NFLX  |  "
                  "EARN=Earnings  CONF=Conference  MACRO=Regulatory/Macro  PROD=Content/Product")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:E2")
ws["A2"].alignment = Alignment(horizontal="center")

sec(ws, 4, "EVENT TYPE LEGEND & COLOR KEY")
legends = [
    ("EARN", "FEE2E2", "Quarterly earnings — typically ±5-12% move; subscriber data is the key metric"),
    ("CONF", "DBEAFE", "Industry conferences — upfronts, NAB, VidCon; advertising and content deal signals"),
    ("MACRO","FEF9C3", "Governance and competitive events — Hastings exit, rival launches, regulation"),
    ("PROD", "EDE9FE", "Content/product events — major releases, live sports, ad-tier milestones"),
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
    "★  NEXT CATALYST: Reed Hastings AGM Jun 3 → Q2 Earnings Jul 15-17 → Q3 Oct 14 → Q4 Jan 20, 2027\n"
    "★  GOVERNANCE: Hastings AGM exit Jun 3, 2026 — watch Greg Peters investor day + any leadership surprise\n"
    "★  AD-TIER MILESTONE: Q2 earnings must show $3B FY2026 ad-revenue tracking — most watched metric\n"
    "★  SPORTS WILDCARD: Any NFLX announcement of new live sports rights = potential +5-10% catalyst\n"
    "★  NFL CHRISTMAS: Dec 2026 NFL games on NFLX — major ad-tier proof point; viewership KPIs matter\n"
    "★  CONSIDER: NFLX earnings moves average ±8% over past 8 quarters; manage size accordingly"
)
ws.cell(row=r_sum+1, column=1, value=summary).font = font("000000", size=10)
ws.cell(row=r_sum+1, column=1).alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells(start_row=r_sum+1, start_column=1, end_row=r_sum+1+5, end_column=5)
ws.row_dimensions[r_sum+1].height = 100

wb.save(WORKBOOK)
print(f"High Volatility Events sheet added → {WORKBOOK}")
