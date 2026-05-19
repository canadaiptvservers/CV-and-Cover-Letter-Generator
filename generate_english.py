"""Generate English versions of Executive CV and Cover Letter for Jane Doe."""

from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml
import os
import json

# ── Color palette (matching French versions) ──
DARK = RGBColor(0x1A, 0x1A, 0x2E)
ACCENT = RGBColor(0x2D, 0x5F, 0x8A)
LIGHT_ACCENT = RGBColor(0x5B, 0x8C, 0xB5)
TEXT_DARK = RGBColor(0x2C, 0x2C, 0x2C)
TEXT_MED = RGBColor(0x55, 0x55, 0x55)
DIVIDER_COLOR = "2D5F8A"
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_BG = "F0F4F8"


# ── Shared helpers ──

def set_cell_shading(cell, color_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def rps(paragraph, before=0, after=0):
    pf = paragraph.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)

def set_narrow_margins(doc):
    for s in doc.sections:
        s.top_margin = Cm(1.5); s.bottom_margin = Cm(1.5)
        s.left_margin = Cm(2.0); s.right_margin = Cm(2.0)

def set_letter_margins(doc):
    for s in doc.sections:
        s.top_margin = Cm(2.5); s.bottom_margin = Cm(2.5)
        s.left_margin = Cm(2.5); s.right_margin = Cm(2.5)

def add_thin_line(doc, color=DIVIDER_COLOR):
    p = doc.add_paragraph()
    rps(p, before=4, after=4)
    pPr = p._p.get_or_add_pPr()
    pPr.append(parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="6" w:space="1" w:color="{color}"/>'
        f'</w:pBdr>'))

def add_section_heading(doc, text):
    p = doc.add_paragraph()
    rps(p, before=16, after=2)
    run = p.add_run(text.upper())
    run.bold = True; run.font.size = Pt(11)
    run.font.color.rgb = ACCENT; run.font.name = "Calibri"
    rPr = run._r.get_or_add_rPr()
    rPr.append(parse_xml(f'<w:spacing {nsdecls("w")} w:val="60"/>'))
    pPr = p._p.get_or_add_pPr()
    pPr.append(parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="3" w:color="{DIVIDER_COLOR}"/>'
        f'</w:pBdr>'))
    return p

def add_body(doc, text, bold=False, color=TEXT_DARK, size=10, italic=False,
             space_before=0, space_after=2, alignment=WD_ALIGN_PARAGRAPH.LEFT):
    p = doc.add_paragraph(); p.alignment = alignment
    rps(p, before=space_before, after=space_after)
    run = p.add_run(text)
    run.bold = bold; run.italic = italic
    run.font.size = Pt(size); run.font.color.rgb = color; run.font.name = "Calibri"
    return p

def add_bullet(doc, text):
    p = doc.add_paragraph(style="List Bullet")
    rps(p, before=1, after=1)
    run = p.add_run(text)
    run.font.size = Pt(9.5); run.font.color.rgb = TEXT_DARK; run.font.name = "Calibri"
    p.paragraph_format.left_indent = Cm(0.8)
    return p

def add_bold_bullet(doc, text):
    p = add_bullet(doc, text)
    for run in p.runs:
        run.bold = True
    return p

def add_job_header(doc, title, company, location_dates):
    p = doc.add_paragraph(); rps(p, before=10, after=0)
    r1 = p.add_run(title); r1.bold = True; r1.font.size = Pt(10.5); r1.font.color.rgb = DARK; r1.font.name = "Calibri"
    rs = p.add_run("  —  "); rs.font.size = Pt(10.5); rs.font.color.rgb = TEXT_MED; rs.font.name = "Calibri"
    rc = p.add_run(company); rc.bold = True; rc.font.size = Pt(10.5); rc.font.color.rgb = ACCENT; rc.font.name = "Calibri"
    p2 = doc.add_paragraph(); rps(p2, before=0, after=4)
    rl = p2.add_run(location_dates); rl.font.size = Pt(9); rl.font.color.rgb = TEXT_MED; rl.font.name = "Calibri"; rl.italic = True

def add_education_entry(doc, degree, school, location_dates, detail=None):
    p = doc.add_paragraph(); rps(p, before=6, after=0)
    rd = p.add_run(degree); rd.bold = True; rd.font.size = Pt(10); rd.font.color.rgb = DARK; rd.font.name = "Calibri"
    rs = p.add_run("  —  "); rs.font.color.rgb = TEXT_MED; rs.font.name = "Calibri"
    rsc = p.add_run(school); rsc.font.size = Pt(10); rsc.font.color.rgb = ACCENT; rsc.font.name = "Calibri"
    p2 = doc.add_paragraph(); rps(p2, before=0, after=2)
    rl = p2.add_run(location_dates); rl.font.size = Pt(9); rl.font.color.rgb = TEXT_MED; rl.font.name = "Calibri"; rl.italic = True
    if detail:
        p3 = doc.add_paragraph(); rps(p3, before=0, after=4)
        rdet = p3.add_run(detail); rdet.font.size = Pt(9); rdet.font.color.rgb = TEXT_MED; rdet.font.name = "Calibri"; rdet.italic = True

def add_text(doc, text, bold=False, color=TEXT_DARK, size=10.5, italic=False,
             align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=6, line_spacing=1.3):
    p = doc.add_paragraph(); p.alignment = align
    rps(p, before=before, after=after)
    p.paragraph_format.line_spacing = line_spacing
    run = p.add_run(text)
    run.bold = bold; run.italic = italic
    run.font.size = Pt(size); run.font.color.rgb = color; run.font.name = "Calibri"
    return p

def init_doc_styles(doc):
    style = doc.styles["Normal"]
    style.font.name = "Calibri"; style.font.size = Pt(10); style.font.color.rgb = TEXT_DARK
    if "List Bullet" in doc.styles:
        bs = doc.styles["List Bullet"]
        bs.font.name = "Calibri"; bs.font.size = Pt(9.5); bs.font.color.rgb = TEXT_DARK


# ══════════════════════════════════════════════════════════════
#  ENGLISH EXECUTIVE CV
# ══════════════════════════════════════════════════════════════

def create_cv_english():
    with open("cv_data.json", "r", encoding="utf-8") as f:
        cv_data = json.load(f)
    personal = cv_data["personal"]
    en = cv_data["en"]

    doc = Document()
    set_narrow_margins(doc)
    init_doc_styles(doc)

    # ── Header ──
    p_name = doc.add_paragraph(); p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rps(p_name, before=0, after=0)
    run_name = p_name.add_run(personal["name_caps"])
    run_name.bold = True; run_name.font.size = Pt(26); run_name.font.color.rgb = DARK; run_name.font.name = "Calibri"
    rPr = run_name._r.get_or_add_rPr()
    rPr.append(parse_xml(f'<w:spacing {nsdecls("w")} w:val="120"/>'))

    # Headline
    add_body(doc, en["title_main"],
             bold=True, color=ACCENT, size=12, alignment=WD_ALIGN_PARAGRAPH.CENTER,
             space_before=6, space_after=0)
    add_body(doc, en["title_sub"],
             color=LIGHT_ACCENT, size=10, alignment=WD_ALIGN_PARAGRAPH.CENTER,
             space_before=0, space_after=4)

    # Contact
    add_body(doc, f"{personal['location']}   ·   {personal['phone']}   ·   {personal['email']}",
             color=TEXT_MED, size=9, alignment=WD_ALIGN_PARAGRAPH.CENTER,
             space_before=0, space_after=2)

    add_thin_line(doc)

    # ── Executive Summary ──
    add_section_heading(doc, "Executive Profile")
    add_body(doc,
             "Operational leader in residential real estate project management with over 7 years of "
             "experience steering complex developments — from land acquisition through post-delivery. "
             "Expert in budget control, contract negotiation, and regulatory compliance, with a proven "
             "track record of on-time, on-budget project delivery. Multiple award winner for performance "
             "excellence (Financial Bank C, Insurance Firm D). Executive education in Entrepreneurship (Paris).",
             size=9.5, space_before=4, space_after=6)

    # ── Strategic Expertise (3-column table) ──
    add_section_heading(doc, "Strategic Expertise")

    headers = ["Project Management", "Operations & Delivery", "Leadership & Business"]
    col_data = [
        ["Residential portfolio management",
         "Multi-residential developments",
         "Scope management & repositioning",
         "Project closeout & post-delivery optimization",
         "Condo handover & key delivery"],
        ["Cost & schedule control",
         "RBQ, LEED, CNESST compliance",
         "Subcontractor coordination",
         "After-sales & warranty management",
         "Construction site insurance"],
        ["Major contract negotiation",
         "Investor & municipal relations",
         "Business development",
         "Field team leadership",
         "Sales administration (notary)"],
    ]
    table = doc.add_table(rows=1 + len(col_data[0]), cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else parse_xml(f'<w:tblPr {nsdecls("w")}/>')
    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="none" w:sz="0" w:space="0"/><w:left w:val="none" w:sz="0" w:space="0"/>'
        f'  <w:bottom w:val="none" w:sz="0" w:space="0"/><w:right w:val="none" w:sz="0" w:space="0"/>'
        f'  <w:insideH w:val="none" w:sz="0" w:space="0"/><w:insideV w:val="none" w:sz="0" w:space="0"/>'
        f'</w:tblBorders>'))

    for i, h in enumerate(headers):
        cell = table.cell(0, i); set_cell_shading(cell, DIVIDER_COLOR)
        cell.text = ""; p = cell.paragraphs[0]; rps(p, before=4, after=4)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(h); run.bold = True; run.font.size = Pt(8.5); run.font.color.rgb = WHITE; run.font.name = "Calibri"

    for row_idx in range(len(col_data[0])):
        for col_idx in range(3):
            cell = table.cell(row_idx + 1, col_idx)
            if row_idx % 2 == 0: set_cell_shading(cell, LIGHT_BG)
            cell.text = ""; p = cell.paragraphs[0]; rps(p, before=2, after=2)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(col_data[col_idx][row_idx])
            run.font.size = Pt(8.5); run.font.color.rgb = TEXT_DARK; run.font.name = "Calibri"

    # ── Experience ──
    add_section_heading(doc, "Professional Experience")

    # -- Omnia --
    add_job_header(doc, "Client Relations, Delivery & After-Sales Manager", "Tech Company A",
                   "Laval, QC, Canada  |  2021 – Present")
    add_body(doc,
             "Leading delivery operations and post-sale service across multi-site residential programs, "
             "interfacing with all internal and external stakeholders.",
             italic=True, color=TEXT_MED, size=9, space_before=0, space_after=4)

    for b in [
        "Orchestrate residential project deliveries ensuring adherence to timelines, budget envelopes, and quality standards across the full portfolio",
        "Monitor overall expenditures, identify budget variances, and recalibrate financial projections to safeguard profitability",
        "Develop and track the master schedule for multi-residential programs in collaboration with architects, contractors, and developers",
        "Select and engage subcontractors and suppliers through competitive negotiation, maximizing margins on rental buildings and senior residences",
        "Ensure compliance with residential regulations (RBQ, LEED, senior housing codes) and all contractual obligations",
        "Manage scope changes (acquisitions, repositioning) and assess their impact on costs, timelines, and portfolio value",
        "Oversee after-sales operations: deficiency identification, subcontractor mobilization, and expedited resolution",
        "Chair progress meetings, site inspections, and strategic reviews with senior management",
        "Close out projects with rigor: warranty tracking, rental transitions, and continuous post-delivery improvement",
        "Plan and coordinate condo handovers to buyers, including pre-delivery walkthroughs and key delivery",
        "Manage the 1-year contractor warranty: intake and resolution of complaints, deficiency tracking in private units and common areas through to full file closure",
        "Serve as the primary point of contact for tenants and owners, resolving sensitive or contentious situations with diplomacy",
        "Handle the administrative side of sales transactions: document verification, notary coordination, and follow-through to deal completion",
        "Manage construction site insurance: policy setup, coverage compliance verification, and insurer coordination throughout the project",
    ]:
        add_bullet(doc, b)

    # -- Construction Corp B --
    add_job_header(doc, "Project Manager", "Construction Corp B",
                   "Laval, QC, Canada  |  2018 – 2021")
    add_body(doc,
             "End-to-end management of a 100+ single-family home construction program and a street development project.",
             italic=True, color=TEXT_MED, size=9, space_before=0, space_after=4)

    for b in [
        "Managed a portfolio of 100+ single-family homes from land acquisition to delivery, on time and on budget",
        "Oversaw the full project lifecycle: land acquisition, permit procurement, construction launch, and financial closeout",
        "Supervised the sales process: contract validation, financing confirmation, construction plans, and bid management",
        "Coordinated architects, surveyors, and site managers to optimize cross-disciplinary alignment",
        "Led field superintendents, resolved operational conflicts, and deployed proactive corrective solutions",
        "Established execution schedules, defined critical milestones, and tracked performance against objectives",
    ]:
        add_bullet(doc, b)

    # -- Financial Bank C --
    add_job_header(doc, "Financial Security Advisor", "Financial Bank C",
                   "Montreal, QC, Canada  |  2012 – 2018")
    for b in [
        "Advised members on tailored insurance solutions (life, health, disability, critical illness) aligned with their risk profile",
        "Grew a business portfolio through strategic prospect targeting and in-depth file analysis",
        "Drove cross-selling initiatives in partnership with multi-sector teams",
    ]:
        add_bullet(doc, b)
    add_bold_bullet(doc, "Financial Bank C Excellence Award — 4 consecutive years (2012–2016)")

    # -- IA --
    add_job_header(doc, "Financial Security Advisor", "Insurance Firm D",
                   "Laval, QC, Canada  |  2008 – 2010")
    add_bullet(doc, "Managed a personal insurance client portfolio with a focus on advisory quality and business growth")
    add_bold_bullet(doc, "President's Contest Winner (2008–2010) — national distinction for performance excellence")

    # ── Education ──
    add_section_heading(doc, "Education")
    add_education_entry(doc, "Master's in Entrepreneurship",
                        "Advancia, School of Management & Entrepreneurship",
                        "Paris, France  |  2004 – 2006",
                        "Specialization: Business creation, acquisition, and development")
    add_education_entry(doc, "Bachelor's in Economics & Management",
                        "Université Paris 13",
                        "Paris, France  |  2002 – 2003")

    # ── Certifications ──
    add_section_heading(doc, "Certifications & Accreditations")
    add_bullet(doc, "Personal Insurance Certificate — AMF, Quebec (2010–2020)")
    add_bullet(doc, "Registered Lobbyist (2017–2021)")

    # ── Tools ──
    add_section_heading(doc, "Technical Environment")
    add_bullet(doc, "Office Suite: Microsoft Office (Word, Excel, PowerPoint, Access)")
    add_bullet(doc, "Accounting: Sage 50 (formerly Simple Comptable)")
    add_bullet(doc, "Project Management: Scheduling, budget tracking, document coordination")

    # ── Languages ──
    add_section_heading(doc, "Languages")
    p = doc.add_paragraph(); rps(p, before=4, after=2)
    r1 = p.add_run("French "); r1.bold = True; r1.font.size = Pt(9.5); r1.font.color.rgb = TEXT_DARK; r1.font.name = "Calibri"
    r1b = p.add_run("— Native     "); r1b.font.size = Pt(9.5); r1b.font.color.rgb = TEXT_MED; r1b.font.name = "Calibri"
    r2 = p.add_run("English "); r2.bold = True; r2.font.size = Pt(9.5); r2.font.color.rgb = TEXT_DARK; r2.font.name = "Calibri"
    r2b = p.add_run("— Professional"); r2b.font.size = Pt(9.5); r2b.font.color.rgb = TEXT_MED; r2b.font.name = "Calibri"

    return doc


# ══════════════════════════════════════════════════════════════
#  ENGLISH COVER LETTER
# ══════════════════════════════════════════════════════════════

def create_letter_english():
    doc = Document()
    set_letter_margins(doc)
    style = doc.styles["Normal"]
    style.font.name = "Calibri"; style.font.size = Pt(10.5); style.font.color.rgb = TEXT_DARK

    # ── Header ──
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.LEFT; rps(p, before=0, after=0)
    run = p.add_run("JANE DOE")
    run.bold = True; run.font.size = Pt(20); run.font.color.rgb = DARK; run.font.name = "Calibri"
    rPr = run._r.get_or_add_rPr()
    rPr.append(parse_xml(f'<w:spacing {nsdecls("w")} w:val="80"/>'))

    add_text(doc, en["title_main"],
             bold=False, color=ACCENT, size=11, before=2, after=0)
    add_text(doc, "Laval, QC, Canada  ·  555-123-4567  ·  jane.doe@example.com",
             color=TEXT_MED, size=9, before=2, after=2)

    # Line
    p_line = doc.add_paragraph(); rps(p_line, before=2, after=2)
    pPr = p_line._p.get_or_add_pPr()
    pPr.append(parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="1" w:color="{DIVIDER_COLOR}"/>'
        f'</w:pBdr>'))

    # ── Date & Recipient ──
    add_text(doc, "April 2, 2026", color=TEXT_MED, size=9.5, before=16, after=16, italic=True)

    add_text(doc, "[Recipient Name]", bold=True, size=10.5, before=0, after=0)
    add_text(doc, "[Title]", size=10.5, before=0, after=0)
    add_text(doc, "[Company Name]", size=10.5, before=0, after=0)
    add_text(doc, "[Address]", size=10.5, before=0, after=12)

    # ── Subject ──
    p_sub = doc.add_paragraph(); rps(p_sub, before=4, after=12)
    r_re = p_sub.add_run("Re: "); r_re.bold = True; r_re.font.size = Pt(10.5); r_re.font.color.rgb = DARK; r_re.font.name = "Calibri"
    r_sub = p_sub.add_run("Application for the position of [Job Title]")
    r_sub.font.size = Pt(10.5); r_sub.font.color.rgb = TEXT_DARK; r_sub.font.name = "Calibri"

    # ── Salutation ──
    add_text(doc, "Dear Hiring Committee,", size=10.5, before=4, after=10)

    # ── Paragraph 1: The Hook ──
    add_text(doc,
             "With over seven years of experience steering complex residential real estate projects, "
             "from land acquisition through post-delivery optimization, and a prior career in financial "
             "services where I was recognized multiple times for outstanding performance, I am writing to "
             "express my strong interest in this opportunity. I am confident that my blend of strategic "
             "vision, operational rigor, and hands-on leadership can contribute decisively to your "
             "organization's growth.",
             size=10.5, before=0, after=10)

    # ── Paragraph 2: Value Proposition ──
    add_text(doc,
             "At Tech Company A, I manage client relations, condo delivery, and after-sales service "
             "across multi-site residential programs. I coordinate unit handovers to buyers, administer "
             "the 1-year contractor warranty (private units and common areas), and serve as the primary "
             "point of contact for tenants and owners, including dispute resolution. I also handle the "
             "administrative side of sales transactions in coordination with notaries, manage construction "
             "site insurance policies, and maintain full accountability for budget control and regulatory "
             "compliance (RBQ, LEED, senior housing codes). I coordinate all stakeholders (investors, "
             "municipalities, architects, contractors) and chair strategic reviews with senior management. "
             "Previously at Construction Corp B, I managed end-to-end a portfolio of over one hundred single-family "
             "homes, from permit acquisition to financial closeout.",
             size=10.5, before=0, after=10)

    # ── Paragraph 3: Differentiator ──
    add_text(doc,
             "What sets me apart is the rare combination of hands-on real estate expertise and a strong "
             "financial services background. At Financial Bank C, I earned the Excellence Award four consecutive "
             "years; at Insurance Firm D, I won the President's Contest for commercial performance. "
             "This dual competency gives me a cross-functional understanding of profitability, risk "
             "management, and business development, three pillars essential to any executive leadership "
             "role.",
             size=10.5, before=0, after=10)

    # ── Paragraph 4: Strategic Fit ──
    add_text(doc,
             "Holding a Master's in Entrepreneurship from Advancia in Paris, specializing in business "
             "creation and development, I have built my career on an entrepreneurial approach to "
             "management: agile decision-making, margin optimization, team mobilization, and a relentless "
             "results orientation. I am convinced that this mindset, combined with my deep knowledge of "
             "Quebec's residential market dynamics, represents a powerful lever for accelerating your "
             "organization's growth and operational performance objectives.",
             size=10.5, before=0, after=10)

    # ── Paragraph 5: Closing Power ──
    add_text(doc,
             "I would welcome the opportunity to discuss, in a personal meeting, how my experience and "
             "vision could serve the mission of [Company Name]. I remain at your full disposal to arrange "
             "a conversation at your earliest convenience.",
             size=10.5, before=0, after=10)

    # ── Closing ──
    add_text(doc, "Yours sincerely,", size=10.5, before=4, after=20)

    # Signature
    p_sig = doc.add_paragraph(); rps(p_sig, before=0, after=0)
    r_sig = p_sig.add_run("Jane Doe")
    r_sig.bold = True; r_sig.font.size = Pt(12); r_sig.font.color.rgb = DARK; r_sig.font.name = "Calibri"

    add_text(doc, "555-123-4567  ·  jane.doe@example.com",
             color=TEXT_MED, size=9, before=2, after=0)

    return doc


# ══════════════════════════════════════════════════════════════
#  Generate
# ══════════════════════════════════════════════════════════════

if __name__ == "__main__":
    out = os.path.dirname(os.path.abspath(__file__))

    cv = create_cv_english()
    cv_path = os.path.join(out, "CV_Jane_Doe_Executive_EN.docx")
    try:
        cv.save(cv_path)
    except PermissionError:
        cv_path = os.path.join(out, "CV_Jane_Doe_Executive_EN_v2.docx")
        cv.save(cv_path)
    print(f"✓ CV saved: {cv_path}")

    letter = create_letter_english()
    letter_path = os.path.join(out, "Cover_Letter_Jane_Doe_EN.docx")
    try:
        letter.save(letter_path)
    except PermissionError:
        letter_path = os.path.join(out, "Cover_Letter_Jane_Doe_EN_v2.docx")
        letter.save(letter_path)
    print(f"✓ Letter saved: {letter_path}")
