#!/usr/bin/env python3
"""Build launch-presentation.pdf — 7-slide summary of the Haven Home Services
90-day market launch plan (fictional sample). Uses reportlab + matplotlib."""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from reportlab.lib.pagesizes import landscape, LETTER
from reportlab.lib.units import inch
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Table,
                                TableStyle, Image, PageBreak, KeepTogether)

OUT = "/home/hatch/workspace/github/market-launch-playbook/launch-presentation.pdf"
CHART = "/home/hatch/workspace/github/market-launch-playbook/chart.png"

NAVY = colors.HexColor("#1F3864")
BLUE = colors.HexColor("#2E5A88")
LIGHT = colors.HexColor("#D9E2F3")
GREY = colors.HexColor("#595959")
WHITE = colors.white

# ---------------- Chart ----------------
weeks = list(range(1, 14))
cum_members = [8, 18, 32, 50, 70, 95, 120, 150, 175, 203, 233, 265, 300]
visits = [8, 15, 24, 35, 48, 62, 76, 92, 108, 122, 136, 150, 165]
margin = [v * 85 - (2000 + v * 55) for v in visits]

fig, ax1 = plt.subplots(figsize=(9.2, 3.6))
ax1.bar(weeks, margin, color=["#C0392B" if m < 0 else "#2E5A88" for m in margin],
        alpha=0.9, label="Weekly margin ($, sample)")
ax1.axhline(0, color="#1F3864", linewidth=1)
ax1.set_xlabel("Week", fontsize=10)
ax1.set_ylabel("Weekly margin — sample $", fontsize=10, color="#2E5A88")
ax1.tick_params(axis="y", labelcolor="#2E5A88")
ax1.set_xticks(weeks)
ax2 = ax1.twinx()
ax2.plot(weeks, cum_members, color="#1F3864", marker="o", linewidth=2.5,
         label="Members (cumulative)")
ax2.set_ylabel("Members (cumulative)", fontsize=10, color="#1F3864")
ax2.tick_params(axis="y", labelcolor="#1F3864")
ax2.set_ylim(0, 340)
ax1.set_title("90-day launch (sample projections): members grow, weekly margin turns positive in Week 7",
              fontsize=11, color="#1F3864", pad=12)
fig.tight_layout()
fig.savefig(CHART, dpi=200)
plt.close(fig)
print("Chart saved:", CHART)

# ---------------- PDF ----------------
PAGE_W, PAGE_H = landscape(LETTER)

styles = {
    "title": ParagraphStyle("title", fontName="Helvetica-Bold", fontSize=34,
                            leading=38, textColor=NAVY, alignment=TA_LEFT),
    "subtitle": ParagraphStyle("subtitle", fontName="Helvetica", fontSize=18,
                               leading=24, textColor=BLUE, alignment=TA_LEFT),
    "h1": ParagraphStyle("h1", fontName="Helvetica-Bold", fontSize=24,
                         leading=28, textColor=NAVY),
    "h2": ParagraphStyle("h2", fontName="Helvetica-Bold", fontSize=15,
                         leading=19, textColor=NAVY),
    "body": ParagraphStyle("body", fontName="Helvetica", fontSize=13,
                           leading=18, textColor=colors.HexColor("#222222")),
    "bullet": ParagraphStyle("bullet", parent=ParagraphStyle("b", fontName="Helvetica",
                             fontSize=13, leading=19, textColor=colors.HexColor("#222222")),
                             leftIndent=18, bulletIndent=6, spaceBefore=4),
    "small": ParagraphStyle("small", fontName="Helvetica-Oblique", fontSize=10,
                            leading=13, textColor=GREY),
    "cell": ParagraphStyle("cell", fontName="Helvetica", fontSize=11,
                           leading=14, textColor=colors.HexColor("#222222")),
    "cellH": ParagraphStyle("cellH", fontName="Helvetica-Bold", fontSize=11,
                            leading=14, textColor=WHITE, alignment=TA_CENTER),
    "cellB": ParagraphStyle("cellB", fontName="Helvetica-Bold", fontSize=11,
                            leading=14, textColor=colors.HexColor("#222222")),
    "kpi_num": ParagraphStyle("kpi_num", fontName="Helvetica-Bold", fontSize=22,
                              leading=24, textColor=NAVY, alignment=TA_CENTER),
    "kpi_lab": ParagraphStyle("kpi_lab", fontName="Helvetica", fontSize=10,
                              leading=12, textColor=GREY, alignment=TA_CENTER),
}


def footer(canvas, doc):
    canvas.saveState()
    canvas.setFont("Helvetica", 9)
    canvas.setFillColor(GREY)
    canvas.drawString(0.6 * inch, 0.45 * inch,
                      "Haven Home Services — 90-Day Market Launch Plan  |  Sample project: fictional company, all figures are projections")
    canvas.drawRightString(PAGE_W - 0.6 * inch, 0.45 * inch, f"Slide {doc.page}")
    canvas.setStrokeColor(LIGHT)
    canvas.setLineWidth(1)
    canvas.line(0.6 * inch, 0.62 * inch, PAGE_W - 0.6 * inch, 0.62 * inch)
    canvas.restoreState()


def bullet(text):
    return Paragraph(text, styles["bullet"], bulletText="•")


def table(data, widths, header=True):
    t = Table(data, colWidths=widths, repeatRows=1 if header else 0)
    cmds = [
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#BFBFBF")),
    ]
    if header:
        cmds += [("BACKGROUND", (0, 0), (-1, 0), NAVY),
                 ("ROWBACKGROUNDS", (0, 1), (-1, -1), [WHITE, colors.HexColor("#F2F2F2")])]
    t.setStyle(TableStyle(cmds))
    return t


def P(text, style="body"):
    return Paragraph(text, styles[style])


story = []

# ---- Slide 1: Title ----
story.append(Spacer(1, 1.1 * inch))
story.append(P("Haven Home Services", "title"))
story.append(Spacer(1, 0.15 * inch))
story.append(P("90-Day Market Launch Plan", "subtitle"))
story.append(Spacer(1, 0.1 * inch))
story.append(P("San Antonio, Texas &nbsp;·&nbsp; Market Launcher", "subtitle"))
story.append(Spacer(1, 0.45 * inch))
story.append(P("Roberto Infante — Operations Manager &amp; Business Analyst", "body"))
story.append(Spacer(1, 0.5 * inch))
story.append(P("A portfolio sample: how a Market Launcher opens a new market — recruiting, "
               "operations, KPIs, and the weekly cadence that gets a city from zero to "
               "self-sustaining in 90 days.", "body"))
story.append(Spacer(1, 0.3 * inch))
story.append(P("Haven Home Services is a fictional company created for this sample. "
               "All figures are sample projections, not real results.", "small"))
story.append(PageBreak())

# ---- Slide 2: The opportunity ----
story.append(P("The opportunity", "h1"))
story.append(Spacer(1, 0.18 * inch))
story.append(P("What Haven is", "h2"))
story.append(bullet("A subscription home services company: members pay monthly and get scheduled "
                    "handyman visits, seasonal home checkups, small repairs, and package pickup."))
story.append(bullet("Tagline: <i>“Home care, handled.”</i> One number to call for the small stuff — "
                    "instead of finding a new contractor every time."))
story.append(Spacer(1, 0.15 * inch))
story.append(P("Why San Antonio", "h2"))
story.append(bullet("<b>Scale:</b> ~1.5M people in the city, ~2.6M in the metro — big enough for a "
                    "20-person field team, small enough to launch from one hub."))
story.append(bullet("<b>Housing stock:</b> older homes in central neighborhoods plus fast-growing "
                    "suburbs (Stone Oak, Alamo Ranch) — steady small-repair demand."))
story.append(bullet("<b>Geography rewards zones:</b> the metro sprawls. Mapping 4 service zones early "
                    "keeps drive time down and on-time rates up. That is the whole game."))
story.append(Spacer(1, 0.15 * inch))
story.append(P("What launching means: by Day 90, a hired and vetted field team, a working dispatch "
               "and supply routine, 300 founding members, and a weekly cadence that runs without "
               "the launcher standing over it.", "body"))
story.append(PageBreak())

# ---- Slide 3: 30-60-90 at a glance ----
story.append(P("The 30-60-90 at a glance", "h1"))
story.append(Spacer(1, 0.18 * inch))
data = [
    [P("Phase 1 — Days 1–30<br/>Foundation", "cellH"),
     P("Phase 2 — Days 31–60<br/>Scale", "cellH"),
     P("Phase 3 — Days 61–90<br/>Optimize", "cellH")],
    [P("Hire &amp; vet 5 handymen, 1 inventory specialist, 2 drivers. Map 4 zones. Stock van kits. Onboard first 50 members.", "cell"),
     P("Second hiring wave to 12 handymen. Field lead hired Day 45. Weekly KPI reviews. Service-recovery protocol proven on real cases.", "cell"),
     P("Third wave to 20 handymen. Cost-per-visit optimization. Retention analysis. Launch playbook documented for the next city.", "cell")],
    [P("<b>50</b> members<br/><b>~80</b> visits<br/>Completion ≥ 90%<br/>On-time ≥ 85%<br/>Rating ≥ 4.7", "cell"),
     P("<b>150</b> members<br/><b>~360</b> visits<br/>Completion ≥ 95%<br/>On-time ≥ 92%<br/>Rating ≥ 4.8", "cell"),
     P("<b>300</b> members<br/><b>~1,040</b> visits<br/>Completion ≥ 98%<br/>On-time ≥ 96%<br/>Rating ≥ 4.9", "cell")],
]
story.append(table(data, [3.1 * inch, 3.1 * inch, 3.1 * inch]))
story.append(Spacer(1, 0.2 * inch))
story.append(P("Operating cadence throughout: daily 15-minute huddle (field lead) · weekly KPI review "
               "(Monday) · monthly P&amp;L review (with leadership).", "body"))
story.append(PageBreak())

# ---- Slide 4: Phase 1 detail ----
story.append(P("Phase 1 — Days 1–30: Foundation", "h1"))
story.append(Spacer(1, 0.18 * inch))
story.append(P("The work", "h2"))
story.append(bullet("<b>Recruiting funnel:</b> 20 applicants → 10 interviews → 5 hires. Vetting: application "
                    "screen, phone screen, background check, proof of insurance, skills test (faucet swap, drywall patch), "
                    "paid ride-along, 2 references. Haven is a policyholder (general liability insurance). No hire skips a step."))
story.append(bullet("<b>Supply:</b> trade account with a local hardware supplier; one van kit per handyman "
                    "(40 most common parts); par levels owned by the inventory specialist."))
story.append(bullet("<b>Zones:</b> North (Stone Oak / Alamo Heights), Central, South, West (Alamo Ranch). "
                    "Handymen work home zones; max 2 cross-zone jobs per day."))
story.append(bullet("<b>First-100-visits checklist:</b> every one of the first 100 visits gets a same-day "
                    "quality call, a photo of completed work, and a rating request."))
story.append(Spacer(1, 0.15 * inch))
story.append(P("Day 30 targets", "h2"))
data = [[P("Members", "cellH"), P("Handymen", "cellH"), P("Visits", "cellH"),
         P("Completion", "cellH"), P("On-time", "cellH"), P("Rating", "cellH")],
        [P("50", "cell"), P("5", "cell"), P("~80", "cell"),
         P("≥ 90%", "cell"), P("≥ 85%", "cell"), P("≥ 4.7", "cell")]]
story.append(table(data, [1.55 * inch] * 6))
story.append(PageBreak())

# ---- Slide 5: Phases 2 & 3 ----
story.append(P("Phase 2 — Scale &nbsp;·&nbsp; Phase 3 — Optimize", "h1"))
story.append(Spacer(1, 0.18 * inch))
story.append(P("Days 31–60: Scale", "h2"))
story.append(bullet("Second hiring wave to <b>12 handymen</b> and 4 drivers — same funnel, same bar. "
                    "Quality dilution in week 6 is how a launch dies."))
story.append(bullet("<b>Field lead hired Day 45</b> — owns dispatch, huddles, first-pass quality. "
                    "The launcher shifts to growth and KPI reviews."))
story.append(bullet("<b>Service recovery, for real:</b> acknowledge in 1 hour, fix or rebook in 24, "
                    "follow up by phone, log it, review the cause weekly."))
story.append(bullet("Referral program: a member who refers a neighbor gets a free checkup visit."))
story.append(Spacer(1, 0.15 * inch))
story.append(P("Days 61–90: Optimize", "h2"))
story.append(bullet("Third wave to <b>20 handymen</b> and 6 drivers. Standardize the top 10 jobs, "
                    "pre-kit the top 5, renegotiate supplier rates at volume."))
story.append(bullet("<b>Retention analysis</b> on the founding cohort — the KPI the model stands on."))
story.append(bullet("<b>Playbook documented</b> — recruiting, vetting, zones, supply, onboarding, KPIs, "
                    "service recovery — ready for the next market."))
story.append(PageBreak())

# ---- Slide 6: Projections ----
story.append(P("Projections — the 90-day picture (sample)", "h1"))
story.append(Spacer(1, 0.15 * inch))
story.append(Image(CHART, width=9.3 * inch, height=3.64 * inch))
story.append(Spacer(1, 0.15 * inch))
kpi = Table([
    [P("300", "kpi_num"), P("1,041", "kpi_num"), P("Week 7", "kpi_num"), P("$2,950", "kpi_num")],
    [P("members by Day 90", "kpi_lab"), P("visits completed", "kpi_lab"),
     P("break-even week", "kpi_lab"), P("weekly margin, Week 13 (~21%)", "kpi_lab")],
], colWidths=[2.32 * inch] * 4)
kpi.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                         ("TOPPADDING", (0, 0), (-1, -1), 2),
                         ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]))
story.append(kpi)
story.append(Spacer(1, 0.1 * inch))
story.append(P("Assumptions (sample): $85 avg revenue per visit · $55 variable cost per visit · "
               "$2,000/week fixed launch cost. 90-day totals: ~$88,500 revenue, ~$83,300 cost, "
               "~$5,200 margin.", "small"))
story.append(PageBreak())

# ---- Slide 7: KPIs & success ----
story.append(P("KPIs — and what success looks like at Day 90", "h1"))
story.append(Spacer(1, 0.18 * inch))
data = [
    [P("KPI", "cellH"), P("What it measures", "cellH"), P("Day 90 target", "cellH")],
    [P("Visit completion", "cellB"), P("Completed ÷ scheduled visits", "cell"),
     P("≥ 98%", "cell")],
    [P("On-time execution", "cellB"), P("Visits started inside the promised window", "cell"),
     P("≥ 96%", "cell")],
    [P("Quality / CSAT", "cellB"), P("Average member rating after each visit", "cell"),
     P("≥ 4.9 / 5", "cell")],
    [P("Cost per visit", "cellB"), P("Total field cost ÷ completed visits", "cell"),
     P("Tracked weekly", "cell")],
    [P("Handyman productivity", "cellB"), P("Visits per handyman per week", "cell"),
     P("~8 / week", "cell")],
    [P("Member retention", "cellB"), P("Active members ÷ onboarded, by cohort", "cell"),
     P("Cohort 1 reviewed", "cell")],
]
story.append(table(data, [2.2 * inch, 4.7 * inch, 2.4 * inch]))
story.append(Spacer(1, 0.18 * inch))
story.append(P("Success at Day 90: 300 members · a team that runs the day without the launcher on "
               "every job · profitable weekly run-rate · a written playbook for the next city · an "
               "honest list of what didn’t work.", "body"))
story.append(Spacer(1, 0.15 * inch))
story.append(P("The operating judgment in this plan comes from building and running a service business "
               "from zero. The numbers are sample projections.", "small"))

doc = SimpleDocTemplate(OUT, pagesize=landscape(LETTER),
                        leftMargin=0.6 * inch, rightMargin=0.6 * inch,
                        topMargin=0.6 * inch, bottomMargin=0.75 * inch,
                        title="Haven Home Services — 90-Day Market Launch Plan",
                        author="Roberto Infante")
doc.build(story, onFirstPage=footer, onLaterPages=footer)
print("Saved:", OUT)
