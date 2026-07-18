"""
Generate BlueBiz email draft Word documents — concise, well-formatted.
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os

OUTPUT_DIR = r"c:\projects\AI Research\Deepmind\Email_Drafts"
os.makedirs(OUTPUT_DIR, exist_ok=True)
TODAY = "23rd June 2026"


# ── Helpers ────────────────────────────────────────────────────────────────

def txt(doc, text, bold=False, italic=False, size=11, space_after=6):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    return p


def field(doc, label, value="[Insert]"):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    r1 = p.add_run(f"{label}:  ")
    r1.font.bold = True
    r1.font.size = Pt(11)
    r2 = p.add_run(value)
    r2.font.size = Pt(11)


def bullet(doc, items, size=11):
    for item in items:
        p = doc.add_paragraph(style="List Number")
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.left_indent = Inches(0.4)
        r = p.add_run(item)
        r.font.size = Pt(size)


def divider(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.add_run("─" * 68).font.color.rgb = RGBColor(0xBB, 0xBB, 0xBB)


def section_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text.upper())
    r.font.bold = True
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)


def build_email(doc, org, report_file, subject, salutation, opener, self_eval):
    divider(doc)
    # Title
    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.LEFT
    t.paragraph_format.space_after = Pt(8)
    tr = t.add_run(f"EMAIL DRAFT — {org.upper()}")
    tr.font.bold = True
    tr.font.size = Pt(13)
    tr.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)

    # Header fields
    field(doc, "To", "[Insert recipient]")
    field(doc, "CC", "[Insert CC]")
    field(doc, "Date", TODAY)
    field(doc, "Subject", subject)
    field(doc, "Attachment", report_file)

    doc.add_paragraph().paragraph_format.space_after = Pt(2)

    # Salutation
    txt(doc, salutation, bold=True, space_after=8)

    # ── Opening ──
    txt(doc, opener, space_after=6)

    # ── TalentLMS note ──
    txt(doc,
        "This report was extracted from the TalentLMS system, where your participants are "
        "currently undertaking their courses. The data reflects actual platform activity — "
        "enrolments, completions, assessment scores, and learning progress.",
        italic=True, space_after=6)

    # ── Self-evaluation ──
    txt(doc, self_eval, space_after=8)

    # ── Advisory section ──
    section_heading(doc, "Advisory: Driving Digital Training Success")

    txt(doc,
        "As your programme advisor, I urge you to take the following actions to push for "
        "the success of the Digital Training component:",
        space_after=4)

    bullet(doc, [
        "Follow up on inactive learners — identify participants with low login frequency or "
        "stalled progress on TalentLMS and reach out individually to understand and remove barriers.",

        "Appoint a Digital Training Champion — designate one staff member to monitor TalentLMS "
        "activity weekly, support participants with access issues, and report progress to leadership.",

        "Embed digital learning in your programme schedule — allocate specific, recurring time "
        "for TalentLMS course work rather than treating it as a standalone or optional activity.",

        "Set internal completion milestones — break the journey into short-term targets "
        "(e.g., one module per week) to maintain momentum and make progress visible.",

        "Recognise and incentivise progress — publicly acknowledge completions within your cohort; "
        "peer recognition is a proven motivator in group learning environments.",

        "Address device and connectivity gaps — if participants cannot access the platform due to "
        "device or internet limitations, escalate to the BlueBiz team immediately for support.",

        "Connect course content to real business challenges — help participants see the direct "
        "relevance of each module to their enterprise; this significantly improves completion rates.",
    ])

    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # ── Call to action ──
    section_heading(doc, "Next Steps")
    txt(doc,
        "Please review the attached report with your team and submit a brief action plan "
        "addressing the digital training gaps within two (2) weeks. We are available for a "
        "dedicated review session at your convenience.",
        space_after=8)

    # ── Sign-off ──
    txt(doc, "Warm regards,", italic=True, space_after=2)
    txt(doc, "[Your Name]", space_after=1)
    txt(doc, "[Your Title]", space_after=1)
    txt(doc, "BlueBiz Programme", space_after=1)
    txt(doc, TODAY, space_after=12)


# ── Organisation data ───────────────────────────────────────────────────────

organizations = [
    {
        "name": "Dayo",
        "report_file": "BlueBiz_Dayo_Comprehensive_Report.docx",
        "subject": "BlueBiz Digital Training Report — Advisory & Action Required",
        "salutation": "Dear Dayo Team,",
        "opener": (
            "Please find attached the BlueBiz Comprehensive Performance Report for Dayo. "
            "The report provides a clear, data-informed view of your participants' progress "
            "and highlights areas requiring immediate attention."
        ),
        "self_eval": (
            "We encourage Dayo's leadership to honestly assess: Where are we now, and where "
            "should we be at this stage? Use the report to identify gaps and commit to "
            "specific, time-bound actions to close them."
        ),
    },
    {
        "name": "KRC",
        "report_file": "BlueBiz_KRC_Comprehensive_Report.docx",
        "subject": "BlueBiz Digital Training Report — Advisory & Action Required",
        "salutation": "Dear KRC Team,",
        "opener": (
            "Please find attached the BlueBiz Comprehensive Performance Report for KRC. "
            "This report offers a transparent, evidence-based picture of your cohort's "
            "digital learning engagement and overall programme progress."
        ),
        "self_eval": (
            "We invite KRC's leadership to critically review this data against your agreed "
            "programme milestones. Where are the gaps, what is causing them, and what will "
            "KRC do — concretely — to get back on track?"
        ),
    },
    {
        "name": "KWFI",
        "report_file": "BlueBiz_KWFI_Comprehensive_Report.docx",
        "subject": "BlueBiz Digital Training Report — Advisory & Action Required",
        "salutation": "Dear KWFI Team,",
        "opener": (
            "Please find attached the BlueBiz Comprehensive Performance Report for KWFI. "
            "The report captures your participants' current status across the programme's "
            "key result areas, with a particular focus on digital training outcomes."
        ),
        "self_eval": (
            "We ask the KWFI team to conduct an honest self-evaluation: Are your current "
            "outcomes aligned with programme targets? Which areas need urgent attention, "
            "and what strategic adjustments will you make going forward?"
        ),
    },
    {
        "name": "Nature Kenya",
        "report_file": "BlueBiz_Nature_Kenya_Comprehensive_Report.docx",
        "subject": "BlueBiz Digital Training Report — Advisory & Action Required",
        "salutation": "Dear Nature Kenya Team,",
        "opener": (
            "Please find attached the BlueBiz Comprehensive Performance Report for Nature Kenya. "
            "The report reflects real-time data on your participants' digital learning activity "
            "and highlights both progress achieved and gaps that require your attention."
        ),
        "self_eval": (
            "We encourage Nature Kenya's team to compare your current position to the programme "
            "benchmarks and ask: Are our participants fully utilising TalentLMS? Are we doing "
            "enough to ensure no one is left behind in the digital learning journey?"
        ),
    },
    {
        "name": "Sote Hub",
        "report_file": "BlueBiz_Sote_Hub_Comprehensive_Report.docx",
        "subject": "BlueBiz Digital Training Report — Advisory & Action Required",
        "salutation": "Dear Sote Hub Team,",
        "opener": (
            "Please find attached the BlueBiz Comprehensive Performance Report for Sote Hub. "
            "This report presents a data-driven review of your cohort's engagement with the "
            "programme's digital curriculum and overall performance to date."
        ),
        "self_eval": (
            "We challenge Sote Hub's team to critically examine this data: Are participants "
            "engaging consistently with their TalentLMS courses? Where are the bottlenecks, "
            "and what is your plan to clear them before the next reporting period?"
        ),
    },
    {
        "name": "COMRED",
        "report_file": "BlueBiz_COMRED_Comprehensive_Report.docx",
        "subject": "BlueBiz Digital Training Report — Advisory & Action Required",
        "salutation": "Dear COMRED Team,",
        "opener": (
            "Please find attached the BlueBiz Comprehensive Performance Report for COMRED. "
            "This evidence-based report assesses your participants' engagement with the "
            "digital training curriculum and their overall programme performance."
        ),
        "self_eval": (
            "We urge COMRED's leadership to engage thoroughly with this report and ask: "
            "Where do we stand against our agreed milestones? Where the data shows shortfalls, "
            "what specific, urgent interventions will we commit to?"
        ),
    },
]


# ── Generate documents ──────────────────────────────────────────────────────

for org in organizations:
    doc = Document()
    sec = doc.sections[0]
    sec.left_margin = Inches(1.2)
    sec.right_margin = Inches(1.2)
    sec.top_margin = Inches(1.0)
    sec.bottom_margin = Inches(1.0)

    # Page title
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(4)
    tr = title.add_run(f"BlueBiz Programme  |  Email Draft — {org['name']}")
    tr.font.bold = True
    tr.font.size = Pt(15)
    tr.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)

    note = doc.add_paragraph()
    note.alignment = WD_ALIGN_PARAGRAPH.CENTER
    note.paragraph_format.space_after = Pt(10)
    nr = note.add_run("Insert recipient(s) in To / CC fields before sending.")
    nr.font.italic = True
    nr.font.size = Pt(9)
    nr.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)

    build_email(
        doc,
        org=org["name"],
        report_file=org["report_file"],
        subject=org["subject"],
        salutation=org["salutation"],
        opener=org["opener"],
        self_eval=org["self_eval"],
    )

    out = os.path.join(OUTPUT_DIR, f"Email_Draft_{org['name'].replace(' ', '_')}.docx")
    doc.save(out)
    print(f"Saved: {out}")

print("\nDone.")
