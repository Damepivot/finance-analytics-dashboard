"""
GOOGL — Add / Replace High Volatility Events sheet
Appends to GOOGL_DCF_Model_2026-05-28.xlsx
Times New Roman font throughout
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

OUTPUT = Path(__file__).parent / "GOOGL_DCF_Model.xlsx"
SHEET  = "Volatility Events"

TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def border(style="thin"):
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)

def section_header(ws, cell_range, text):
    start = cell_range.split(":")[0]
    ws[start].value = text
    ws[start].font = font("FFFFFF", bold=True, size=11)
    ws[start].fill = fill("1F4E79")
    ws[start].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(cell_range)
    ws.row_dimensions[ws[start].row].height = 18

def col_header(cell, text):
    cell.value = text
    cell.font = font("000000", bold=True)
    cell.fill = fill("D9E1F2")
    cell.alignment = Alignment(horizontal="center")
    cell.border = border()

wb = openpyxl.load_workbook(OUTPUT)

if SHEET in wb.sheetnames:
    del wb[SHEET]

ws = wb.create_sheet(SHEET)

# Column widths
ws.column_dimensions["A"].width = 28
ws.column_dimensions["B"].width = 14
ws.column_dimensions["C"].width = 14
ws.column_dimensions["D"].width = 14
ws.column_dimensions["E"].width = 60

# Title
ws["A1"].value = "ALPHABET INC. (GOOGL) — HIGH VOLATILITY EVENTS CALENDAR"
ws["A1"].font = font("000000", bold=True, size=14)
ws.merge_cells("A1:E1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = "As of May 28, 2026  |  Current Price: ~$390  |  All events are potential volatility catalysts"
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:E2")
ws["A2"].alignment = Alignment(horizontal="center")

section_header(ws, "A4:E4", "VOLATILITY EVENT CALENDAR")

headers = ["Event", "Date", "Type", "Vol. Impact", "What to Watch"]
for i, h in enumerate(headers):
    col_header(ws.cell(row=5, column=i+1), h)

# VOL IMPACT COLORS: Very High=Red, High=Orange, Moderate=Yellow, Low-Mod=LightGreen, Resolved=Gray
vol_colors = {
    "Very High": "C00000",
    "High": "E26B0A",
    "Moderate": "7F7F00",
    "Low-Mod": "375623",
    "Resolved": "595959",
}

events = [
    # (Event, Date, Type, Vol Impact, What to Watch)
    ("Q1 FY2026 Earnings ✅",
     "Apr 29, 2026",
     "EARN",
     "Resolved",
     "Historic beat: Revenue $109.9B (+22% YoY), Cloud $20.03B (+63%), EPS $5.11 (+82% YoY). Cloud backlog $462B nearly doubled QoQ. Stock surged to ATH territory in AH. CapEx guidance raised to $180-190B for FY2026."),

    ("Google Cloud Next '26 ✅",
     "Apr 22–24, 2026",
     "PROD",
     "Resolved",
     "260 announcements at Mandalay Bay, Las Vegas. Key: Gemini Enterprise Agent Platform, 8th-gen TPUs, Agentic Data Cloud. Customer wins: doubled $100M–$1B deals YoY; multiple $1B+ deals signed. Confirmed Cloud momentum heading into Q1 earnings."),

    ("Google I/O 2026 ✅",
     "May 19–20, 2026",
     "PROD",
     "Resolved",
     "Major AI platform announcements: Gemini 3.5 Flash (action-capable model), Gemini Omni (multimodal), AI agents in Search (Antigravity platform), Universal Cart for shopping, TPU 8t/8i processors. Confirms Google's AI transition is product-complete, not just R&D."),

    ("EU DMA Fine — Google Search ★",
     "~Jun 2026 (imminent)",
     "REG",
     "High",
     "EU Commission nearing record DMA fine for Google search self-preferencing (as of May 27, 2026). Could exceed previous record fine. Fine itself is manageable (~$2–5B), but ruling could require structural changes to Google Search results pages — impacts Search CPM and market share. Watch for any forced remedy requiring equal treatment of rival search engines in SERP."),

    ("EU DMA Final Binding Decision",
     "By Jul 27, 2026",
     "REG",
     "High",
     "EU Commission must issue final binding decisions on: (1) Android interoperability — AI services get equal access to Android hardware/software APIs; (2) Search data access — rivals get FRAND access to Google Search query/click data. Either could reshape Google's Android and Search competitive moat. Android interoperability is the larger risk (affects Google's mobile default advantage)."),

    ("Q2 FY2026 Earnings ★",
     "Jul 29, 2026 (confirmed AC)",
     "EARN",
     "Very High",
     "Consensus: ~$112–115B revenue est. Watch: (1) Cloud — does $462B backlog convert to $21B+ quarterly revenue? (2) Search — sustain 16-18% YoY growth; AI Mode monetization data. (3) CapEx — will $180-190B FY2026 guide hold or raise again? (4) Operating margin — sustain 36%+ vs. CapEx pressure. Miss on Cloud would be significant derating event."),

    ("DOJ Antitrust Appeals Arguments",
     "Late 2026 / Early 2027",
     "REG",
     "Very High",
     "Both Google and DOJ filed cross-appeals against Judge Mehta's behavioral remedies (Sept 2025). DOJ seeks Chrome/Android forced divestitures (rejected at district court). Google challenges data-sharing requirements. If appeals court upholds DOJ's stronger remedies, structural breakup of Chrome or Android is on the table — existential tail risk for GOOGL's mobile Search revenue (~$20B Apple deal). Any ruling favorable to DOJ = immediate significant derating."),

    ("Waymo 1M Rides/Week Target",
     "Q3–Q4 2026 (milestone)",
     "PROD",
     "Moderate",
     "Waymo currently at 500K rides/week across 10 US cities. Targeting 1M rides/week by year-end 2026. Each 100K weekly rides milestone is a press catalyst. Tokyo testing and London pre-launch are international milestones. Waymo $126B valuation = ~$10/GOOGL share in unrecognized value. Any sign of operational issues (accidents, city pullbacks) is a negative catalyst."),

    ("Pixel 10 Hardware Event",
     "~Oct 2026",
     "PROD",
     "Low-Mod",
     "Annual Pixel hardware launch. Pixel 10 expected with Tensor G5 chip and deep Gemini integration. Watch for hardware margin trends — Pixel has historically been dilutive. Potential positive if Tensor G5 demonstrates Apple-like silicon performance differential. Also: new AI hardware features (Gemini Live, real-time translation) as consumer AI monetization demonstration."),

    ("Q3 FY2026 Earnings ★",
     "~Oct 28, 2026 (est.)",
     "EARN",
     "Very High",
     "Third quarter in the Cloud acceleration sequence. By Q3, we will have: (1) Full-year Cloud growth trajectory (must sustain 50%+ to justify bull thesis); (2) CapEx ROI early signal — is Cloud revenue scaling faster than CapEx? (3) Holiday advertising pre-season signal for YouTube and Search. (4) DOJ appeals court timeline update. Key margin watch: will Q3 margins hold vs. accelerating CapEx."),

    ("Google Cloud Next 2027",
     "Apr 13–15, 2027 (confirmed)",
     "PROD",
     "Moderate",
     "Already announced: Mandalay Bay, Las Vegas. Forward planning event. Will be the first Cloud Next post-full-year 2026 results. Watch for: Cloud revenue exit rate targets, new enterprise AI product roadmap, CapEx ROI data, and whether Gemini has achieved AWS Bedrock-like enterprise adoption scale."),

    ("AI Search Market Share Reports",
     "Ongoing (quarterly)",
     "COMP",
     "High",
     "Google holds ~90% traditional search share but only ~18% of AI search traffic (ChatGPT 60.7%, Microsoft Copilot 13.2% = ~74% for OpenAI/Microsoft alliance). Each quarter that AI search share grows without proportional Google AI Mode growth = incremental bear signal for Search long-term. Watch: Google AI Mode user count vs. ChatGPT Search growth rate."),

    ("OpenAI / Perplexity Competition",
     "Ongoing",
     "COMP",
     "High",
     "OpenAI SearchGPT + Perplexity AI are capturing informational query share. Watch: (1) Any OpenAI deal with Apple (to replace Google as default on iOS) — would be the single most negative GOOGL catalyst possible (loss of ~$20B Apple search deal); (2) Perplexity advertising product launch — if successful, validates AI search monetization outside Google; (3) ChatGPT's expansion into shopping/transactional queries (Google's highest-CPM category)."),

    ("Apple Search Deal Renewal",
     "Ongoing / 2025–2027",
     "REG/COMP",
     "Very High",
     "Google pays Apple ~$20B+/year to be default search engine on iOS/Safari. DOJ remedies specifically prohibit exclusive search default contracts. If DOJ appeal succeeds and Apple is forced to offer search choice, Google's iOS search share could decline materially. Apple Intelligence is also building AI search capability natively. This is the single largest revenue-at-risk item in the GOOGL thesis."),

    ("CapEx ROI / Data Center Announcements",
     "Ongoing",
     "CORP",
     "Moderate",
     "FY2026 CapEx guided at $180-190B; FY2027 to 'significantly increase.' Watch: (1) Any Google announcement of specific data center capacity additions (gigawatts, locations); (2) Energy deals (nuclear, renewable) — signals long-term supply commitment; (3) Any hyperscaler commentary on data center delays or cost overruns; (4) Quarterly Cloud revenue vs. CapEx ratio — must trend favorable for margin story."),

    ("Fed Rate Decisions",
     "Ongoing (8× per year)",
     "MACRO",
     "Moderate",
     "GOOGL's DCF is sensitive to WACC. 50bps rate cut → WACC drops ~50bps → DCF implied price increases ~$20-30. Rate hike → inverse. Digital advertising is also cyclically sensitive: recession = ad budget cuts = Search CPM pressure. Watch: Fed dot plot, CPI prints, and any forward guidance on rate trajectory. A Fed pivot to cutting is modestly bullish for GOOGL multiple."),

    ("S&P 500 / Nasdaq 100 Rebalancing",
     "Ongoing (quarterly)",
     "CORP",
     "Low-Mod",
     "GOOGL is a top-5 weight in both S&P 500 and Nasdaq 100. Quarterly rebalancing creates predictable institutional flows. Unusual rebalancing (e.g., Nasdaq reducing GOOGL weight due to market cap rules) can create short-term dislocations. Watch: Nasdaq 100 special rebalance announcements and S&P 500 quarterly rebalance dates."),

    ("YouTube NFL / Sports Rights",
     "Ongoing / Next renewal",
     "PROD",
     "Moderate",
     "YouTube TV holds NFL Sunday Ticket rights through multi-year deal. Sports rights are a key YouTube Premium/TV subscriber driver. Watch: (1) NFL ratings on YouTube vs. linear TV; (2) Any early renewal or renegotiation announcement; (3) NBA/MLB streaming rights — YouTube is a contender for next major sports streaming deal. Live sports = premium ad CPMs and subscription retention driver."),

    ("EU / Global Ad Tech Antitrust",
     "Ongoing",
     "REG",
     "High",
     "Separate from the DMA/search case: US DOJ and EU are pursuing ad tech antitrust cases against Google's ad exchange (AdX). Closing arguments completed in 2026. Potential forced divestiture of DV360, AdX, or Google Ad Manager. These tools generate ~$10B+ annually in ad tech revenue. Any ruling requiring structural separation of Google's buy-side and sell-side ad tools = negative for Google Services operating margin."),

    ("Q4 FY2026 Earnings ★",
     "~Jan 27, 2027 (est.)",
     "EARN",
     "Very High",
     "Full-year 2026 verdict. Key: (1) Full-year Cloud revenue and growth rate vs. $462B backlog burn-through; (2) FY2027 CapEx guidance — the 'significantly increase' signal becomes a number; (3) Full-year operating margin vs. CapEx pressure; (4) EPS growth sustainability (+82% YoY in Q1 2026 = impossible to sustain, but 30-40% is the 2026 full-year target). Holiday Search/YouTube ad revenue is Q4's primary driver."),
]

vol_impact_bgs = {
    "Very High": "FCE4D6",
    "High": "FFF2CC",
    "Moderate": "E2EFDA",
    "Low-Mod": "DDEBF7",
    "Resolved": "F2F2F2",
}

for i, (event, date, etype, vol, watch) in enumerate(events):
    r = 6 + i
    bg = vol_impact_bgs.get(vol, "FFFFFF")
    fc = vol_colors.get(vol, "000000")

    ws[f"A{r}"].value = event
    ws[f"A{r}"].font = font("000000", bold=True, size=9)
    ws[f"A{r}"].border = border()
    ws[f"A{r}"].alignment = Alignment(horizontal="left", wrap_text=True)

    ws[f"B{r}"].value = date
    ws[f"B{r}"].font = font("000000", size=9)
    ws[f"B{r}"].border = border()
    ws[f"B{r}"].alignment = Alignment(horizontal="center", wrap_text=True)

    ws[f"C{r}"].value = etype
    ws[f"C{r}"].font = font("000000", bold=True, size=9)
    ws[f"C{r}"].border = border()
    ws[f"C{r}"].alignment = Alignment(horizontal="center")

    ws[f"D{r}"].value = vol
    ws[f"D{r}"].font = font(fc, bold=True, size=9)
    ws[f"D{r}"].fill = fill(bg)
    ws[f"D{r}"].border = border()
    ws[f"D{r}"].alignment = Alignment(horizontal="center", wrap_text=True)

    ws[f"E{r}"].value = watch
    ws[f"E{r}"].font = font("000000", size=9)
    ws[f"E{r}"].border = border()
    ws[f"E{r}"].alignment = Alignment(horizontal="left", wrap_text=True)

    ws.row_dimensions[r].height = 55

# Legend
last_r = 6 + len(events) + 1
section_header(ws, f"A{last_r}:E{last_r}", "LEGEND")
legend = [
    ("EARN", "Quarterly earnings release — highest market-moving potential"),
    ("PROD", "Product launch / developer conference — signals competitive positioning"),
    ("REG",  "Regulatory / legal — antitrust, DMA, DOJ; direct existential risk for GOOGL"),
    ("COMP", "Competitive development — AI search rivals, cloud market share"),
    ("MACRO","Macroeconomic — Fed, recession risk, ad market cycle"),
    ("CORP", "Corporate action — CapEx, M&A, index rebalancing"),
    ("DATA", "Data release — market share reports, subscriber counts"),
]
for i, (ltype, desc) in enumerate(legend):
    r = last_r + 1 + i
    ws[f"A{r}"].value = ltype
    ws[f"A{r}"].font = font("000000", bold=True)
    ws[f"A{r}"].border = border()
    ws[f"B{r}"].value = desc
    ws[f"B{r}"].font = font("000000", size=9)
    ws[f"B{r}"].border = border()
    ws.merge_cells(f"B{r}:E{r}")

footer_r = last_r + len(legend) + 2
ws[f"A{footer_r}"].value = "Last updated: May 28, 2026  |  Sources: Alphabet earnings call, DOJ filings, EU Commission DMA proceedings, Waymo press releases, analyst research"
ws[f"A{footer_r}"].font = font("595959", italic=True, size=9)
ws.merge_cells(f"A{footer_r}:E{footer_r}")

wb.save(OUTPUT)
print(f"Volatility Events tab saved → {OUTPUT}")
