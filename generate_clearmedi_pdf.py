"""
ClearMedi AI Voice Agent — Formal 2-page Business Proposal
Structured: Context → Pending Opportunity → Challenge → Approach → Process → Scope
"""

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    HRFlowable, PageBreak
)
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_JUSTIFY, TA_RIGHT

OUTPUT_PATH = r"C:\Users\Aryan\OneDrive\Desktop\ClearMedi_AI_Voice_Agent_Action_Plan.pdf"

NAVY      = colors.HexColor("#0d2b45")
TEAL      = colors.HexColor("#028090")
DARK_TEAL = colors.HexColor("#01636f")
LT_TEAL   = colors.HexColor("#e4f4f6")
MID_TEAL  = colors.HexColor("#b2dfe4")
WHITE     = colors.white
GRAY_BG   = colors.HexColor("#f4f7f9")
GRAY_LINE = colors.HexColor("#dce1e7")
GRAY_TXT  = colors.HexColor("#6b7a8d")
GOLD      = colors.HexColor("#d4860a")
GOLD_BG   = colors.HexColor("#fff9ee")
GOLD_LINE = colors.HexColor("#e8a020")


def header_footer(c, doc):
    W, H = A4
    c.saveState()
    c.setFillColor(NAVY)
    c.rect(0, H - 9*mm, W, 9*mm, fill=1, stroke=0)
    c.setFillColor(WHITE)
    c.setFont("Helvetica-Bold", 7)
    c.drawString(18*mm, H - 6*mm, "CLEARMEDI HEALTHCARE")
    c.setFont("Helvetica", 7)
    c.drawRightString(W - 18*mm, H - 6*mm,
                      "AI Voice Agent  ·  Patient Engagement Strategy  ·  Confidential")
    c.setStrokeColor(GRAY_LINE)
    c.setLineWidth(0.5)
    c.line(18*mm, 10*mm, W - 18*mm, 10*mm)
    c.setFillColor(GRAY_TXT)
    c.setFont("Helvetica", 6.5)
    c.drawString(18*mm, 6.5*mm, "Docstribe AI  ·  ClearMedi Healthcare  ·  June 2026")
    c.drawRightString(W - 18*mm, 6.5*mm, f"Page {doc.page} of 2")
    c.restoreState()


def T(text, size=9, color=colors.HexColor("#1e2d3d"), bold=False,
      align=TA_LEFT, leading=14, italic=False, **kw):
    fn = ("Helvetica-BoldOblique" if (bold and italic) else
          "Helvetica-Bold" if bold else
          "Helvetica-Oblique" if italic else "Helvetica")
    return Paragraph(text, ParagraphStyle("_",
        fontName=fn, fontSize=size, leading=leading,
        textColor=color, alignment=align, **kw))


def hr(w, c=GRAY_LINE, t=0.5):
    return HRFlowable(width=w, thickness=t, color=c, spaceAfter=5, spaceBefore=3)


def section(num, title, pw):
    """Numbered formal section heading."""
    return [
        Table([[
            T(num, 9, TEAL, bold=True, align=TA_CENTER, leading=13),
            Table([
                [T(title, 11.5, NAVY, bold=True, leading=15)],
                [hr(pw - 18*mm, TEAL, 1.2)],
            ], colWidths=[pw - 12*mm],
            style=TableStyle([("TOPPADDING",(0,0),(-1,-1),0),
                               ("BOTTOMPADDING",(0,0),(-1,-1),0),
                               ("LEFTPADDING",(0,0),(-1,-1),0),
                               ("RIGHTPADDING",(0,0),(-1,-1),0)]))
        ]], colWidths=[12*mm, pw - 12*mm],
        style=TableStyle([("VALIGN",(0,0),(-1,-1),"BOTTOM"),
                           ("LEFTPADDING",(0,0),(-1,-1),0),
                           ("RIGHTPADDING",(0,0),(-1,-1),0),
                           ("TOPPADDING",(0,0),(-1,-1),0),
                           ("BOTTOMPADDING",(0,0),(-1,-1),0)])),
        Spacer(1, 5),
    ]


def bullets(pts, pw, indent=12*mm):
    rows = [[
        T("—", 8.5, TEAL, bold=True, align=TA_CENTER, leading=14),
        T(pt, 8.5, colors.HexColor("#1e2d3d"), leading=14),
    ] for pt in pts]
    t = Table(rows, colWidths=[6*mm, pw - 6*mm])
    t.setStyle(TableStyle([
        ("VALIGN",(0,0),(-1,-1),"TOP"),
        ("TOPPADDING",(0,0),(-1,-1),3), ("BOTTOMPADDING",(0,0),(-1,-1),3),
        ("LEFTPADDING",(0,0),(-1,-1),0), ("RIGHTPADDING",(0,0),(-1,-1),0),
    ]))
    return t


def opp_table(pw):
    col = [pw*0.38, pw*0.18, pw*0.20, pw*0.24]
    rows = [
        ["Patient Cohort", "Pending Cases", "Revenue at Stake", "Current Status"],
        ["Camp Outreach — OPD Conversion",      "2,822", "Rs. 56.44 Lakhs", "Unconverted"],
        ["Post Discharge — Follow-up",           "1,745", "Rs. 34.90 Lakhs", "Unconverted"],
        ["Radiology — Prescribed, Not Booked",   "TBD",   "Untracked",       "Data Pending"],
        ["Laboratory — Prescribed, Not Completed","TBD",  "Untracked",       "Data Pending"],
        ["Total Identified Pipeline",            "4,567+","Rs. 91.34 Lakhs+","—"],
    ]

    def hdr(t): return T(t, 7.5, WHITE, bold=True, align=TA_CENTER, leading=10)
    def cel(t, bold=False, color=NAVY, align=TA_LEFT):
        return T(t, 8, color, bold=bold, align=align, leading=12)

    trows = [[hdr(h) for h in rows[0]]]
    for i, row in enumerate(rows[1:]):
        is_total = i == 4
        is_pending = row[3] == "Data Pending"
        trows.append([
            cel(row[0], bold=is_total),
            cel(row[1], align=TA_CENTER, color=TEAL if not is_total else NAVY, bold=is_total),
            cel(row[2], align=TA_CENTER, bold=is_total),
            cel(row[3], align=TA_CENTER,
                color=(GOLD if is_pending else DARK_TEAL if not is_total else GRAY_TXT),
                bold=(not is_total)),
        ])

    t = Table(trows, colWidths=col, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,0), NAVY),
        ("ROWBACKGROUNDS",(0,1),(-1,4), [LT_TEAL, WHITE, GOLD_BG, GOLD_BG]),
        ("BACKGROUND",(0,5),(-1,5), GRAY_BG),
        ("GRID",(0,0),(-1,-1), 0.3, GRAY_LINE),
        ("TOPPADDING",(0,0),(-1,-1),5),("BOTTOMPADDING",(0,0),(-1,-1),5),
        ("LEFTPADDING",(0,0),(-1,-1),7),("RIGHTPADDING",(0,0),(-1,-1),7),
        ("VALIGN",(0,0),(-1,-1),"MIDDLE"),
        ("LINEABOVE",(0,5),(-1,5), 1, GRAY_LINE),
        ("FONTNAME",(0,5),(-1,5),"Helvetica-Bold"),
    ]))
    return t


def process_strip(pw):
    steps = [
        ("01", "Data Ingestion",     "Patient data from camp\nregistration or discharge\nsystem flows in automatically"),
        ("02", "AI Voice Outreach",  "Every patient in the pipeline\nis called — no patient\nis skipped or delayed"),
        ("03", "Intent Qualification","AI understands patient\nreadiness through\nnatural conversation"),
        ("04", "Counsellor Handoff", "Only interested, qualified\npatients are connected\nto the counselling team"),
        ("05", "Conversion & Track", "Appointment booked, outcome\nlogged, pipeline visible\nto leadership in real time"),
    ]
    n = len(steps)
    cw = pw / n

    cells = [
        Table([
            [T(num,   14, TEAL, bold=True, align=TA_CENTER, leading=18)],
            [T(title,  8, NAVY, bold=True, align=TA_CENTER, leading=11)],
            [Spacer(1,2)],
            [T(desc, 7.5, GRAY_TXT, align=TA_CENTER, leading=10)],
        ], colWidths=[cw - 8],
        style=TableStyle([("ALIGN",(0,0),(-1,-1),"CENTER"),
                          ("TOPPADDING",(0,0),(-1,-1),2),
                          ("BOTTOMPADDING",(0,0),(-1,-1),2)]))
        for num, title, desc in steps
    ]

    t = Table([cells], colWidths=[cw]*n)
    t.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,-1), GRAY_BG),
        ("LINEAFTER",(0,0),(-2,-1), 0.5, GRAY_LINE),
        ("LINEABOVE",(0,0),(-1,0), 2, TEAL),
        ("TOPPADDING",(0,0),(-1,-1),10),("BOTTOMPADDING",(0,0),(-1,-1),10),
        ("LEFTPADDING",(0,0),(-1,-1),2),("RIGHTPADDING",(0,0),(-1,-1),2),
    ]))
    return t


def scope_table(pw):
    col = [pw*0.23, pw*0.14, pw*0.14, pw*0.49]

    def hdr(t): return T(t, 7.5, WHITE, bold=True, align=TA_CENTER, leading=10)
    def cel(t, bold=False, color=NAVY, align=TA_LEFT):
        return T(t, 8, color, bold=bold, align=align, leading=12)

    rows_data = [
        ["Camp Outreach",
         "Immediate",
         "Active",
         "Integration with camp registration system required — enables real-time, automatic patient data availability"],
        ["Post Discharge",
         "Immediate",
         "Active",
         "Integration with discharge system required — enables automatic ingestion of patient data at point of discharge"],
        ["Radiology",
         "Future Scope",
         "Discussion Pending",
         "Data availability and source identification to be discussed and aligned before initiating outreach"],
        ["Laboratory Tests",
         "Future Scope",
         "Discussion Pending",
         "Data availability and source identification to be discussed and aligned before initiating outreach"],
    ]

    trows = [[hdr("Patient Cohort"), hdr("Phase"), hdr("Status"), hdr("Data & Integration Requirement")]]
    for i, row in enumerate(rows_data):
        is_future = row[1] == "Future Scope"
        trows.append([
            cel(row[0], bold=True),
            cel(row[1], bold=True,
                color=GOLD if is_future else TEAL,
                align=TA_CENTER),
            cel(row[2], color=GOLD if is_future else DARK_TEAL, align=TA_CENTER),
            cel(row[3]),
        ])

    t = Table(trows, colWidths=col, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,0), NAVY),
        ("BACKGROUND",(0,1),(-1,2), LT_TEAL),
        ("BACKGROUND",(0,3),(-1,4), GOLD_BG),
        ("GRID",(0,0),(-1,-1), 0.3, GRAY_LINE),
        ("TOPPADDING",(0,0),(-1,-1),5),("BOTTOMPADDING",(0,0),(-1,-1),5),
        ("LEFTPADDING",(0,0),(-1,-1),7),("RIGHTPADDING",(0,0),(-1,-1),7),
        ("VALIGN",(0,0),(-1,-1),"MIDDLE"),
        ("LINEBELOW",(0,2),(-1,2), 1.2, MID_TEAL),
    ]))
    return t


def build(W):
    PW = W - 36*mm
    story = []

    # ════════════════════════════════════════════════════════
    # PAGE 1
    # ════════════════════════════════════════════════════════

    # Cover
    cov = Table([[Table([
        [T("DOCSTRIBE AI  ·  CLEARMEDI HEALTHCARE", 8,
           colors.HexColor("#7fb8c4"), leading=11)],
        [Spacer(1,6)],
        [T("AI Voice Agent", 27, WHITE, bold=True, leading=32)],
        [T("Patient Engagement & Conversion Strategy", 10.5,
           colors.HexColor("#b0d8e0"), leading=14)],
        [Spacer(1,14)],
        [Table([[
            T("June 2026", 8, colors.HexColor("#5a8fa0"), leading=11),
            T("Executive Briefing", 8, colors.HexColor("#5a8fa0"),
              align=TA_CENTER, leading=11),
            T("Confidential", 8, colors.HexColor("#5a8fa0"),
              align=TA_RIGHT, leading=11),
        ]], colWidths=[(PW - 16)/3]*3,
        style=TableStyle([("LEFTPADDING",(0,0),(-1,-1),0),
                          ("RIGHTPADDING",(0,0),(-1,-1),0),
                          ("TOPPADDING",(0,0),(-1,-1),0),
                          ("BOTTOMPADDING",(0,0),(-1,-1),0)]))],
    ], colWidths=[PW - 18],
    style=TableStyle([("LEFTPADDING",(0,0),(-1,-1),0),
                      ("RIGHTPADDING",(0,0),(-1,-1),0),
                      ("TOPPADDING",(0,0),(-1,-1),0),
                      ("BOTTOMPADDING",(0,0),(-1,-1),0)]))
    ]], colWidths=[PW])
    cov.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,-1), NAVY),
        ("TOPPADDING",(0,0),(-1,-1),20),("BOTTOMPADDING",(0,0),(-1,-1),20),
        ("LEFTPADDING",(0,0),(-1,-1),18),("RIGHTPADDING",(0,0),(-1,-1),18),
    ]))
    story += [Spacer(1, 3*mm), cov, Spacer(1, 6*mm)]

    # Section 1 — Context
    story += section("01", "Background & Context", PW)
    story.append(T(
        "ClearMedi runs structured patient engagement programs across Camp Outreach and Post Discharge cohorts. "
        "These programs generate a significant volume of patient opportunities — yet a large share of identified "
        "patients remain unconverted due to the limitations of manual follow-up at scale. "
        "This proposal outlines the deployment of an <b>AI Voice Agent</b> to automate first-level patient "
        "engagement, qualify intent, and drive conversions across all active and planned cohorts.",
        8.5, colors.HexColor("#1e2d3d"), leading=14, align=TA_JUSTIFY))
    story.append(Spacer(1, 5*mm))

    # Section 2 — Pending Opportunity
    story += section("02", "Pending Opportunity", PW)
    story.append(opp_table(PW))
    story.append(Spacer(1, 3))
    story.append(T(
        "Camp Outreach and Post Discharge represent immediate, actionable pipeline with data currently available. "
        "Radiology and Laboratory cohorts will be taken up as a subsequent phase following data availability discussions.",
        7.5, GRAY_TXT, leading=11, italic=True))
    story.append(Spacer(1, 5*mm))

    # Section 3 — The Challenge
    story += section("03", "The Challenge", PW)
    story.append(bullets([
        "Patient intent fades rapidly — delayed or inconsistent follow-up results in permanent drop-off from the conversion pipeline.",
        "Counsellors are engaged in manual, undifferentiated outreach with no mechanism to prioritise high-intent patients over low-intent ones.",
        "There is no structured post-discharge or post-camp follow-up cadence — patients fall through the gap between hospital visit and next appointment.",
        "Radiology and Laboratory prescriptions generate zero trackable follow-up today — this revenue segment is entirely unaddressed.",
    ], PW))

    story.append(PageBreak())

    # ════════════════════════════════════════════════════════
    # PAGE 2
    # ════════════════════════════════════════════════════════
    story.append(Spacer(1, 3*mm))

    # Section 4 — Our Approach
    story += section("04", "Our Approach", PW)
    story.append(bullets([
        "<b>Automate first-level outreach</b> — the AI Voice Agent reaches every patient in the pipeline immediately, ensuring no opportunity is lost to capacity or timing constraints.",
        "<b>Qualify intent before human involvement</b> — patients are engaged in a natural conversation; only those who express interest are connected to the counselling team.",
        "<b>Enable the counselling team to focus on conversion</b> — by removing unqualified contacts from their queue, counsellors spend their time exclusively on patients ready to act.",
        "<b>Establish data integration</b> — for Camp and Post Discharge, integrating with the registration and discharge systems ensures patient data flows automatically, removing manual ingestion effort.",
    ], PW))
    story.append(Spacer(1, 5*mm))

    # Section 5 — Conversion Process
    story += section("05", "Conversion Process", PW)
    story.append(process_strip(PW))
    story.append(Spacer(1, 5*mm))

    # Section 6 — Data & Integration Requirements
    story += section("06", "Data & Integration Requirements", PW)

    # Intro line
    story.append(T(
        "Seamless data availability is foundational to this initiative. "
        "The following outlines the integration requirement and current status for each cohort.",
        8.5, colors.HexColor("#1e2d3d"), leading=14, align=TA_JUSTIFY))
    story.append(Spacer(1, 5))

    # 4-card grid (2 immediate + 2 future scope)
    hw = (PW - 6) / 2

    def data_card(cohort, phase, status_label, status_color, bg,
                  border_color, req_lines):
        header = Table([[
            T(cohort, 9.5, NAVY, bold=True, leading=13),
            T(phase,  7.5, status_color, bold=True,
              align=TA_RIGHT, leading=13),
        ]], colWidths=[(hw - 20)*0.60, (hw - 20)*0.40],
        style=TableStyle([("LEFTPADDING",(0,0),(-1,-1),0),
                          ("RIGHTPADDING",(0,0),(-1,-1),0),
                          ("TOPPADDING",(0,0),(-1,-1),0),
                          ("BOTTOMPADDING",(0,0),(-1,-1),0),
                          ("VALIGN",(0,0),(-1,-1),"BOTTOM")]))

        rows = [
            [header],
            [T(status_label, 7, status_color, bold=True, leading=9, spaceAfter=4)],
        ]
        for line in req_lines:
            rows.append([T(line, 8, colors.HexColor("#1e2d3d"), leading=12)])

        t = Table(rows, colWidths=[hw - 20])
        t.setStyle(TableStyle([
            ("BACKGROUND",(0,0),(-1,-1), bg),
            ("LINEABOVE",(0,0),(-1,0), 2.5, border_color),
            ("LEFTPADDING",(0,0),(-1,-1),10),
            ("RIGHTPADDING",(0,0),(-1,-1),10),
            ("TOPPADDING",(0,0),(-1,-1),5),
            ("BOTTOMPADDING",(0,0),(-1,-1),5),
        ]))
        return t

    c1 = data_card(
        "Camp Outreach", "Immediate", "Integration Required",
        TEAL, LT_TEAL, TEAL,
        ["Integration with the camp registration system is required to enable "
         "real-time, automatic availability of patient data.",
         "Once integrated, newly registered camp patients will flow into the "
         "outreach pipeline without any manual intervention."])

    c2 = data_card(
        "Post Discharge", "Immediate", "Integration Required",
        TEAL, LT_TEAL, TEAL,
        ["Integration with the discharge system is required to enable automatic "
         "ingestion of patient data at the point of discharge.",
         "This ensures every discharged patient enters the follow-up pipeline "
         "immediately, with no delay or manual data entry."])

    c3 = data_card(
        "Radiology", "Future Scope", "Data Availability — Under Discussion",
        GOLD, GOLD_BG, GOLD_LINE,
        ["Data source identification and availability to be aligned in a "
         "dedicated discussion before outreach can be initiated.",
         "Scope, volume, and integration pathway to be confirmed "
         "post-discussion."])

    c4 = data_card(
        "Laboratory Tests", "Future Scope", "Data Availability — Under Discussion",
        GOLD, GOLD_BG, GOLD_LINE,
        ["Data source identification and availability to be aligned in a "
         "dedicated discussion before outreach can be initiated.",
         "Scope, volume, and integration pathway to be confirmed "
         "post-discussion."])

    grid = Table([
        [c1, c2],
        [Spacer(1, 5), Spacer(1, 5)],
        [c3, c4],
    ], colWidths=[hw, hw])
    grid.setStyle(TableStyle([
        ("VALIGN",(0,0),(-1,-1),"TOP"),
        ("LEFTPADDING",(0,0),(-1,-1),0),
        ("RIGHTPADDING",(0,0),(-1,-1),4),
        ("TOPPADDING",(0,0),(-1,-1),0),
        ("BOTTOMPADDING",(0,0),(-1,-1),0),
    ]))
    story.append(grid)
    story.append(Spacer(1, 5*mm))

    # Closing
    closing = Table([
        [T("This initiative addresses a conversion gap that exists not from lack of patient interest,",
           9.5, DARK_TEAL, bold=True, align=TA_CENTER, leading=14)],
        [T("but from the absence of a system capable of following up at the speed and scale the pipeline demands.",
           9.5, DARK_TEAL, align=TA_CENTER, leading=14)],
    ], colWidths=[PW])
    closing.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,-1), LT_TEAL),
        ("TOPPADDING",(0,0),(-1,-1),13),("BOTTOMPADDING",(0,0),(-1,-1),13),
        ("LEFTPADDING",(0,0),(-1,-1),18),("RIGHTPADDING",(0,0),(-1,-1),18),
        ("LINEABOVE",(0,0),(-1,0), 2, TEAL),
    ]))
    story.append(closing)

    return story


def main():
    doc = SimpleDocTemplate(
        OUTPUT_PATH, pagesize=A4,
        leftMargin=18*mm, rightMargin=18*mm,
        topMargin=17*mm, bottomMargin=16*mm,
        title="ClearMedi AI Voice Agent — Patient Engagement Strategy",
        author="Docstribe AI",
    )
    W, _ = A4
    doc.build(build(W), onFirstPage=header_footer, onLaterPages=header_footer)
    print(f"Done: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
