#!/usr/bin/env python3
"""Build haven-launch-projections.xlsx — sample 90-day launch projections
for Haven Home Services (fictional company), San Antonio launch."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = "/home/hatch/workspace/github/market-launch-playbook/haven-launch-projections.xlsx"

NAVY = "1F3864"
NAVY_LIGHT = "2E5A88"
GREY = "F2F2F2"
WHITE = "FFFFFF"
GREEN = "E2EFDA"
RED = "FCE4E4"

TITLE_FONT = Font(name="Calibri", size=14, bold=True, color=NAVY)
SUB_FONT = Font(name="Calibri", size=10, italic=True, color="595959")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color=WHITE)
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
BODY_FONT = Font(name="Calibri", size=11)
BOLD = Font(name="Calibri", size=11, bold=True)
SMALL = Font(name="Calibri", size=10, color="595959")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# ---------------- Weekly data (sample projections) ----------------
WEEKS = list(range(1, 14))
PHASES = (["Phase 1 — Foundation"] * 4 + ["Phase 2 — Scale"] * 4
          + ["Phase 3 — Optimize"] * 5)
NEW_MEMBERS = [8, 10, 14, 18, 20, 25, 25, 30, 25, 28, 30, 32, 35]
VISITS = [8, 15, 24, 35, 48, 62, 76, 92, 108, 122, 136, 150, 165]
HANDYMEN = [2, 3, 4, 5, 7, 8, 10, 12, 14, 16, 17, 19, 20]
COMPLETION = [0.88, 0.90, 0.91, 0.92, 0.93, 0.94, 0.94, 0.95, 0.96, 0.96, 0.97, 0.98, 0.98]
ONTIME = [0.82, 0.84, 0.85, 0.87, 0.89, 0.90, 0.91, 0.92, 0.93, 0.94, 0.95, 0.96, 0.96]
RATING = [4.6, 4.7, 4.7, 4.7, 4.8, 4.8, 4.8, 4.8, 4.8, 4.9, 4.9, 4.9, 4.9]
RESPONSE_TARGET = (["≤ 2 hours"] * 4) + (["≤ 1 hour"] * 9)

AVG_REVENUE_PER_VISIT = 85   # sample $
VARIABLE_COST_PER_VISIT = 55  # sample $
FIXED_WEEKLY_COST = 2000     # sample $

wb = Workbook()


def style_header_row(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def style_range(ws, min_row, max_row, ncols, alt=True):
    for r in range(min_row, max_row + 1):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = BODY_FONT
            cell.border = BORDER
            if alt and r % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=GREY)


# ================= 1. Weekly Projections =================
ws = wb.active
ws.title = "Weekly Projections"
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.page_setup.orientation = "landscape"

ws.merge_cells("A1:M1")
ws["A1"] = "Haven Home Services — San Antonio Launch: Weekly Projections (Sample)"
ws["A1"].font = TITLE_FONT
ws.merge_cells("A2:M2")
ws["A2"] = ("SAMPLE PROJECTIONS — fictional company. All figures are illustrative. "
            "Revenue = visits × $85 avg revenue per visit (sample). "
            "Cost = $2,000/week fixed launch cost + visits × $55 variable cost per visit (sample).")
ws["A2"].font = SUB_FONT
ws["A2"].alignment = Alignment(wrap_text=True, vertical="center")
ws.row_dimensions[2].height = 30

headers = ["Week", "Phase", "New members", "Members\n(cumulative)", "Visits\ncompleted",
           "Handymen\nactive", "Visit\ncompletion %", "On-time %", "Avg member\nrating",
           "Revenue\n(sample $)", "Cost\n(sample $)", "Margin\n(sample $)", "Margin %"]
for c, h in enumerate(headers, start=1):
    ws.cell(row=3, column=c, value=h)
style_header_row(ws, 3, len(headers))
ws.row_dimensions[3].height = 32

for i, w in enumerate(WEEKS):
    r = 3 + i + 1  # rows 4..16
    ws.cell(row=r, column=1, value=w)
    ws.cell(row=r, column=2, value=PHASES[i])
    ws.cell(row=r, column=3, value=NEW_MEMBERS[i])
    # cumulative members: formula
    if i == 0:
        ws.cell(row=r, column=4, value=f"=C{r}")
    else:
        ws.cell(row=r, column=4, value=f"=D{r-1}+C{r}")
    ws.cell(row=r, column=5, value=VISITS[i])
    ws.cell(row=r, column=6, value=HANDYMEN[i])
    ws.cell(row=r, column=7, value=COMPLETION[i])
    ws.cell(row=r, column=8, value=ONTIME[i])
    ws.cell(row=r, column=9, value=RATING[i])
    ws.cell(row=r, column=10, value=f"=E{r}*{AVG_REVENUE_PER_VISIT}")
    ws.cell(row=r, column=11, value=f"={FIXED_WEEKLY_COST}+E{r}*{VARIABLE_COST_PER_VISIT}")
    ws.cell(row=r, column=12, value=f"=J{r}-K{r}")
    ws.cell(row=r, column=13, value=f"=IF(J{r}=0,0,L{r}/J{r})")

style_range(ws, 4, 16, len(headers))
for r in range(4, 17):
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=2).alignment = Alignment(horizontal="left")
    for c in (3, 4, 5, 6):
        ws.cell(row=r, column=c).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=c).number_format = '#,##0'
    for c in (7, 8, 13):
        ws.cell(row=r, column=c).number_format = '0%'
        ws.cell(row=r, column=c).alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=9).number_format = '0.0'
    ws.cell(row=r, column=9).alignment = Alignment(horizontal="center")
    for c in (10, 11, 12):
        ws.cell(row=r, column=c).number_format = '"$"#,##0'
        ws.cell(row=r, column=c).alignment = Alignment(horizontal="right")

# Totals row (row 17)
ws.cell(row=17, column=1, value="TOTAL").font = BOLD
ws.cell(row=17, column=2, value="Weeks 1–13").font = BOLD
for c, formula in [(3, "=SUM(C4:C16)"), (5, "=SUM(E4:E16)"),
                   (10, "=SUM(J4:J16)"), (11, "=SUM(K4:K16)"),
                   (12, "=SUM(L4:L16)"), (13, "=IF(J17=0,0,L17/J17)")]:
    cell = ws.cell(row=17, column=c, value=formula)
    cell.font = BOLD
    cell.number_format = '#,##0' if c in (3, 5) else ('0%' if c == 13 else '"$"#,##0')
for c in range(1, len(headers) + 1):
    cell = ws.cell(row=17, column=c)
    cell.border = BORDER
    cell.fill = PatternFill("solid", fgColor="D9E2F3")
    if c not in (1, 2, 3, 5, 10, 11, 12, 13):
        cell.font = BOLD

widths = [7, 22, 11, 12, 11, 11, 11, 10, 11, 12, 12, 12, 10]
for i, wd in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = wd
ws.freeze_panes = "A4"
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_title_rows = "1:3"

# ================= 2. Launch Dashboard =================
db = wb.create_sheet("Launch Dashboard")
db.sheet_properties.pageSetUpPr.fitToPage = True
db.page_setup.fitToWidth = 1
db.page_setup.fitToHeight = 1
db.page_setup.orientation = "portrait"

db.merge_cells("A1:E1")
db["A1"] = "Haven Home Services — San Antonio Launch Dashboard"
db["A1"].font = TITLE_FONT
db.merge_cells("A2:E2")
db["A2"] = "SAMPLE PROJECTIONS — fictional company. All figures are illustrative targets, not actual results."
db["A2"].font = SUB_FONT
db["A2"].alignment = Alignment(wrap_text=True, vertical="center")
db.row_dimensions[2].height = 28

# By-phase targets table (formulas linked to Weekly Projections)
db.merge_cells("A4:E4")
db["A4"] = "Targets by phase — linked to Weekly Projections"
db["A4"].font = Font(name="Calibri", size=12, bold=True, color=NAVY)

db_headers = ["KPI", "Day 30\n(end of Week 4)", "Day 60\n(end of Week 8)", "Day 90\n(end of Week 13)", "Target"]
for c, h in enumerate(db_headers, start=1):
    db.cell(row=5, column=c, value=h)
style_header_row(db, 5, 5)
db.row_dimensions[5].height = 32

# Weekly Projections rows: W4=row 7, W8=row 11, W13=row 16
# (title row 1, subtitle row 2, header row 3, weeks rows 4-16)
rows = [
    ("Members onboarded (cumulative)", "='Weekly Projections'!D7", "='Weekly Projections'!D11",
     "='Weekly Projections'!D16", "50 / 150 / 300"),
    ("Handymen active", "='Weekly Projections'!F7", "='Weekly Projections'!F11",
     "='Weekly Projections'!F16", "5 / 12 / 20"),
    ("Visits completed (cumulative)", "=SUM('Weekly Projections'!E4:E7)",
     "=SUM('Weekly Projections'!E4:E11)", "=SUM('Weekly Projections'!E4:E16)", "~80 / ~360 / ~1,040"),
    ("Visit completion %", "='Weekly Projections'!G7", "='Weekly Projections'!G11",
     "='Weekly Projections'!G16", "≥ 90% / ≥ 95% / ≥ 98%"),
    ("On-time %", "='Weekly Projections'!H7", "='Weekly Projections'!H11",
     "='Weekly Projections'!H16", "≥ 85% / ≥ 92% / ≥ 96%"),
    ("Avg member rating", "='Weekly Projections'!I7", "='Weekly Projections'!I11",
     "='Weekly Projections'!I16", "≥ 4.7 / ≥ 4.8 / ≥ 4.9"),
    ("Weekly revenue (sample $)", "='Weekly Projections'!J7", "='Weekly Projections'!J11",
     "='Weekly Projections'!J16", "—"),
    ("Weekly margin (sample $)", "='Weekly Projections'!L7", "='Weekly Projections'!L11",
     "='Weekly Projections'!L16", "Positive from Week 7"),
]
for i, (label, d30, d60, d90, target) in enumerate(rows):
    r = 6 + i
    db.cell(row=r, column=1, value=label)
    db.cell(row=r, column=2, value=d30)
    db.cell(row=r, column=3, value=d60)
    db.cell(row=r, column=4, value=d90)
    db.cell(row=r, column=5, value=target)
style_range(db, 6, 13, 5)
for r in range(6, 14):
    db.cell(row=r, column=1).alignment = Alignment(horizontal="left")
    for c in (2, 3, 4):
        db.cell(row=r, column=c).alignment = Alignment(horizontal="center")
    db.cell(row=r, column=5).alignment = Alignment(horizontal="center")
    if r in (9, 10):  # completion / on-time rows
        for c in (2, 3, 4):
            db.cell(row=r, column=c).number_format = '0%'
    if r == 11:  # rating
        for c in (2, 3, 4):
            db.cell(row=r, column=c).number_format = '0.0'
    if r in (12, 13):  # revenue / margin
        for c in (2, 3, 4):
            db.cell(row=r, column=c).number_format = '"$"#,##0'
    if r in (6, 7, 8):  # counts
        for c in (2, 3, 4):
            db.cell(row=r, column=c).number_format = '#,##0'

# 90-day totals
r0 = 15
db.merge_cells(f"A{r0}:E{r0}")
db[f"A{r0}"] = "90-day totals (sample, Weeks 1–13)"
db[f"A{r0}"].font = Font(name="Calibri", size=12, bold=True, color=NAVY)
totals = [
    ("Total revenue (sample $)", "='Weekly Projections'!J17"),
    ("Total cost (sample $)", "='Weekly Projections'!K17"),
    ("Total margin (sample $)", "='Weekly Projections'!L17"),
    ("Overall margin %", "='Weekly Projections'!M17"),
    ("Total visits completed", "='Weekly Projections'!E17"),
    ("Break-even week", "7  (first week with positive weekly margin)"),
]
for i, (label, formula) in enumerate(totals):
    r = r0 + 1 + i
    db.cell(row=r, column=1, value=label).font = BOLD
    db.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    c = db.cell(row=r, column=2, value=formula)
    c.font = BOLD
    c.alignment = Alignment(horizontal="center")
    if i in (0, 1, 2):
        c.number_format = '"$"#,##0'
    if i == 3:
        c.number_format = '0.0%'
    if i == 4:
        c.number_format = '#,##0'
    for col in range(1, 6):
        db.cell(row=r, column=col).border = BORDER
        if i % 2 == 0:
            db.cell(row=r, column=col).fill = PatternFill("solid", fgColor=GREY)

# Assumptions box
ar = r0 + 1 + len(totals) + 1
db.merge_cells(f"A{ar}:E{ar}")
db[f"A{ar}"] = "Assumptions (sample — change them and the projections update)"
db[f"A{ar}"].font = Font(name="Calibri", size=12, bold=True, color=NAVY)
assumptions = [
    "Average revenue per visit: $85 (sample) — subscription + per-visit fees.",
    "Variable cost per visit: $55 (sample) — handyman pay, parts, fuel.",
    "Fixed launch cost: $2,000/week (sample) — marketing, tools, launcher overhead.",
    "Members grow 8 → 300 over 13 weeks; handymen 2 → 20; visits scale with members.",
    "Quality targets: completion 90% → 98%, on-time 85% → 96%, rating 4.7 → 4.9.",
]
for i, text in enumerate(assumptions):
    r = ar + 1 + i
    db.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    c = db.cell(row=r, column=1, value="•  " + text)
    c.font = SMALL
    c.alignment = Alignment(wrap_text=True, vertical="center")
    db.row_dimensions[r].height = 26

for col, wd in zip("ABCDE", [32, 18, 18, 18, 30]):
    db.column_dimensions[col].width = wd
db.freeze_panes = "A6"

# ================= 3. Hiring Plan =================
hp = wb.create_sheet("Hiring Plan")
hp.sheet_properties.pageSetUpPr.fitToPage = True
hp.page_setup.fitToWidth = 1
hp.page_setup.fitToHeight = 1
hp.page_setup.orientation = "landscape"
hp.merge_cells("A1:H1")
hp["A1"] = "Haven Home Services — San Antonio Launch: Hiring Plan (Sample)"
hp["A1"].font = TITLE_FONT
hp.merge_cells("A2:H2")
hp["A2"] = ("SAMPLE — fictional company. Costs are illustrative. Recruiting funnel per wave: "
            "~20 applicants → 10 interviews → 5 hires.")
hp["A2"].font = SUB_FONT
hp["A2"].alignment = Alignment(wrap_text=True, vertical="center")
hp.row_dimensions[2].height = 28

hp_headers = ["Role", "Phase 1\nDays 1–30", "Phase 2\nDays 31–60", "Phase 3\nDays 61–90",
              "Total", "Timing", "Sample cost", "Vetting / notes"]
for c, h in enumerate(hp_headers, start=1):
    hp.cell(row=3, column=c, value=h)
style_header_row(hp, 3, len(hp_headers))
hp.row_dimensions[3].height = 32

hiring = [
    ("Market Launcher", 1, 0, 0, "Day 1", "—",
     "Owns the launch: recruiting, zones, members, KPIs."),
    ("Handyman (contractor)", 5, 7, 8, "Waves in Weeks 1, 5, 9", "~$55 per completed visit (sample)",
     "Background check, proof of insurance, skills test (2 standard jobs), paid ride-along, 2 references. Haven is a policyholder (general liability insurance)."),
    ("Inventory Specialist", 1, 0, 0, "Hired by Day 15", "~$3,200 / month (sample)",
     "Manages van kits, par levels, supplier orders."),
    ("Package Pickup Driver", 2, 2, 2, "Waves in Weeks 3, 6, 10", "~$18 / hr, ~30 hrs / week (sample)",
     "Valid license, clean driving record, fixed routes by zone."),
    ("Field Lead", 0, 1, 0, "Hired by Day 45", "~$4,800 / month (sample)",
     "Owns daily dispatch, morning huddles, first-pass quality checks."),
]
for i, (role, p1, p2, p3, timing, cost, notes) in enumerate(hiring):
    r = 4 + i
    hp.cell(row=r, column=1, value=role)
    hp.cell(row=r, column=2, value=p1)
    hp.cell(row=r, column=3, value=p2)
    hp.cell(row=r, column=4, value=p3)
    hp.cell(row=r, column=5, value=f"=SUM(B{r}:D{r})")
    hp.cell(row=r, column=6, value=timing)
    hp.cell(row=r, column=7, value=cost)
    hp.cell(row=r, column=8, value=notes)
style_range(hp, 4, 8, len(hp_headers))
for r in range(4, 9):
    hp.cell(row=r, column=1).font = BOLD
    for c in (2, 3, 4, 5):
        hp.cell(row=r, column=c).alignment = Alignment(horizontal="center")
        hp.cell(row=r, column=c).number_format = '#,##0'
    hp.cell(row=r, column=8).alignment = Alignment(wrap_text=True, vertical="center")
    hp.row_dimensions[r].height = 30

# Field team total row
r = 9
hp.cell(row=r, column=1, value="Field team total (excl. Launcher)").font = BOLD
for c, col in [(2, "B"), (3, "C"), (4, "D"), (5, "E")]:
    cell = hp.cell(row=r, column=c, value=f"=SUM({col}5:{col}8)")
    cell.font = BOLD
    cell.alignment = Alignment(horizontal="center")
    cell.number_format = '#,##0'
for c in range(1, len(hp_headers) + 1):
    cell = hp.cell(row=r, column=c)
    cell.border = BORDER
    cell.fill = PatternFill("solid", fgColor="D9E2F3")

fr = 11
hp.merge_cells(f"A{fr}:H{fr}")
hp[f"A{fr}"] = "Recruiting funnel — every wave, no exceptions"
hp[f"A{fr}"].font = Font(name="Calibri", size=12, bold=True, color=NAVY)
funnel = [
    "1. Application screen — trade experience, service area, availability.",
    "2. Phone screen — 15 minutes: motivation, tools owned, past field work.",
    "3. Background check — required before any member visit.",
    "4. Proof of insurance — verified coverage; Haven is a policyholder (general liability insurance). No job without it.",
    "5. Skills test — two standard jobs (faucet swap, drywall patch), timed and inspected.",
    "6. Paid ride-along — one day with an experienced handyman; attitude is the test.",
    "7. References — two, checked by phone. Then the offer.",
]
for i, text in enumerate(funnel):
    rr = fr + 1 + i
    hp.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=8)
    c = hp.cell(row=rr, column=1, value=text)
    c.font = SMALL
    c.alignment = Alignment(wrap_text=True, vertical="center")
    hp.row_dimensions[rr].height = 22

widths = [26, 11, 11, 11, 8, 20, 24, 52]
for i, wd in enumerate(widths, start=1):
    hp.column_dimensions[get_column_letter(i)].width = wd
hp.freeze_panes = "A4"

# ================= 4. KPI Tracker (blank template) =================
kt = wb.create_sheet("KPI Tracker")
kt.sheet_properties.pageSetUpPr.fitToPage = True
kt.page_setup.fitToWidth = 1
kt.page_setup.fitToHeight = 0
kt.page_setup.orientation = "landscape"
kt.merge_cells("A1:N1")
kt["A1"] = "Haven Home Services — Weekly KPI Tracker (Template)"
kt["A1"].font = TITLE_FONT
kt.merge_cells("A2:N2")
kt["A2"] = ("Fill in ACTUALS each Monday from the dispatch board. Targets are pre-filled from the launch "
            "projections — adjust them if the plan changes. Sample template for a fictional launch.")
kt["A2"].font = SUB_FONT
kt["A2"].alignment = Alignment(wrap_text=True, vertical="center")
kt.row_dimensions[2].height = 30

kt_headers = ["Week", "Day range", "Members\nTarget", "Members\nActual", "Visits\nTarget",
              "Visits\nActual", "Completion %\nTarget", "Completion %\nActual",
              "On-time %\nTarget", "On-time %\nActual", "Rating\nTarget", "Rating\nActual",
              "Response time\nTarget", "Notes"]
for c, h in enumerate(kt_headers, start=1):
    kt.cell(row=3, column=c, value=h)
style_header_row(kt, 3, len(kt_headers))
kt.row_dimensions[3].height = 36

day_ranges = ["Days 1–7", "Days 8–14", "Days 15–21", "Days 22–30", "Days 31–37",
              "Days 38–44", "Days 45–51", "Days 52–60", "Days 61–67", "Days 68–74",
              "Days 75–81", "Days 82–88", "Days 89–90"]
cum_members = []
s = 0
for n in NEW_MEMBERS:
    s += n
    cum_members.append(s)
for i, w in enumerate(WEEKS):
    r = 4 + i
    kt.cell(row=r, column=1, value=w)
    kt.cell(row=r, column=2, value=day_ranges[i])
    kt.cell(row=r, column=3, value=cum_members[i])
    kt.cell(row=r, column=4, value=None)  # actual — blank
    kt.cell(row=r, column=5, value=VISITS[i])
    kt.cell(row=r, column=6, value=None)
    kt.cell(row=r, column=7, value=COMPLETION[i])
    kt.cell(row=r, column=8, value=None)
    kt.cell(row=r, column=9, value=ONTIME[i])
    kt.cell(row=r, column=10, value=None)
    kt.cell(row=r, column=11, value=RATING[i])
    kt.cell(row=r, column=12, value=None)
    kt.cell(row=r, column=13, value=RESPONSE_TARGET[i])
    kt.cell(row=r, column=14, value=None)
style_range(kt, 4, 16, len(kt_headers))
for r in range(4, 17):
    kt.cell(row=r, column=1).alignment = Alignment(horizontal="center")
    for c in (3, 4, 5, 6):
        kt.cell(row=r, column=c).alignment = Alignment(horizontal="center")
        kt.cell(row=r, column=c).number_format = '#,##0'
    for c in (7, 8, 9, 10):
        kt.cell(row=r, column=c).alignment = Alignment(horizontal="center")
        kt.cell(row=r, column=c).number_format = '0%'
    for c in (11, 12):
        kt.cell(row=r, column=c).alignment = Alignment(horizontal="center")
        kt.cell(row=r, column=c).number_format = '0.0'
    kt.cell(row=r, column=13).alignment = Alignment(horizontal="center")
    # Actuals columns: light yellow tint to signal "fill me in"
    for c in (4, 6, 8, 10, 12):
        kt.cell(row=r, column=c).fill = PatternFill("solid", fgColor="FFF2CC")

widths = [7, 12, 10, 10, 9, 9, 11, 11, 10, 10, 9, 9, 12, 26]
for i, wd in enumerate(widths, start=1):
    kt.column_dimensions[get_column_letter(i)].width = wd
kt.freeze_panes = "A4"

# Order sheets: Dashboard first
wb.move_sheet("Launch Dashboard", offset=-1)
wb.active = wb["Launch Dashboard"]

wb.save(OUT)
print("Saved:", OUT)
