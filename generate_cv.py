"""Generate modern, sleek Word CVs for Jane Doe."""

from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import os
import json

# ── Color palette ──────────────────────────────────────────────
DARK = RGBColor(0x1A, 0x1A, 0x2E)       # Deep navy-black
ACCENT = RGBColor(0x2D, 0x5F, 0x8A)     # Slate blue
LIGHT_ACCENT = RGBColor(0x5B, 0x8C, 0xB5)
TEXT_DARK = RGBColor(0x2C, 0x2C, 0x2C)  # Near black for body
TEXT_MED = RGBColor(0x55, 0x55, 0x55)   # Medium gray
DIVIDER_COLOR = "2D5F8A"
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_BG = "F0F4F8"


def set_cell_shading(cell, color_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def remove_paragraph_spacing(paragraph, before=0, after=0):
    pf = paragraph.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)


def set_narrow_margins(doc):
    for section in doc.sections:
        section.top_margin = Cm(1.5)
        section.bottom_margin = Cm(1.5)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)


def add_thin_line(doc, color=DIVIDER_COLOR):
    """Add a thin colored horizontal rule."""
    p = doc.add_paragraph()
    remove_paragraph_spacing(p, before=4, after=4)
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="6" w:space="1" w:color="{color}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


def add_section_heading(doc, text):
    """Add a modern section heading with accent color and bottom border."""
    p = doc.add_paragraph()
    remove_paragraph_spacing(p, before=16, after=2)
    run = p.add_run(text.upper())
    run.bold = True
    run.font.size = Pt(11)
    run.font.color.rgb = ACCENT
    run.font.name = "Calibri"
    # Letter spacing
    rPr = run._r.get_or_add_rPr()
    spacing = parse_xml(f'<w:spacing {nsdecls("w")} w:val="60"/>')
    rPr.append(spacing)
    # Bottom border
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="3" w:color="{DIVIDER_COLOR}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)
    return p


def add_body(doc, text, bold=False, color=TEXT_DARK, size=10, italic=False,
             space_before=0, space_after=2, alignment=WD_ALIGN_PARAGRAPH.LEFT):
    p = doc.add_paragraph()
    p.alignment = alignment
    remove_paragraph_spacing(p, before=space_before, after=space_after)
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.name = "Calibri"
    return p


def add_bullet(doc, text, bold_prefix="", indent_level=0):
    p = doc.add_paragraph(style="List Bullet")
    remove_paragraph_spacing(p, before=1, after=1)
    if bold_prefix:
        run_b = p.add_run(bold_prefix)
        run_b.bold = True
        run_b.font.size = Pt(9.5)
        run_b.font.color.rgb = TEXT_DARK
        run_b.font.name = "Calibri"
    # Clear default text and add our own
    for run in p.runs:
        if run.text == "" or run == p.runs[-1]:
            pass
    run = p.add_run(text)
    run.font.size = Pt(9.5)
    run.font.color.rgb = TEXT_DARK
    run.font.name = "Calibri"
    pf = p.paragraph_format
    pf.left_indent = Cm(0.8 + indent_level * 0.5)
    return p


def add_job_header(doc, title, company, location_dates):
    """Add a styled job title + company + location/dates block."""
    # Title — Company
    p = doc.add_paragraph()
    remove_paragraph_spacing(p, before=10, after=0)
    run_title = p.add_run(title)
    run_title.bold = True
    run_title.font.size = Pt(10.5)
    run_title.font.color.rgb = DARK
    run_title.font.name = "Calibri"
    run_sep = p.add_run("  —  ")
    run_sep.font.size = Pt(10.5)
    run_sep.font.color.rgb = TEXT_MED
    run_sep.font.name = "Calibri"
    run_co = p.add_run(company)
    run_co.bold = True
    run_co.font.size = Pt(10.5)
    run_co.font.color.rgb = ACCENT
    run_co.font.name = "Calibri"
    # Location | Dates
    p2 = doc.add_paragraph()
    remove_paragraph_spacing(p2, before=0, after=4)
    run_loc = p2.add_run(location_dates)
    run_loc.font.size = Pt(9)
    run_loc.font.color.rgb = TEXT_MED
    run_loc.font.name = "Calibri"
    run_loc.italic = True


def add_education_entry(doc, degree, school, location_dates, detail=None):
    p = doc.add_paragraph()
    remove_paragraph_spacing(p, before=6, after=0)
    run_d = p.add_run(degree)
    run_d.bold = True
    run_d.font.size = Pt(10)
    run_d.font.color.rgb = DARK
    run_d.font.name = "Calibri"
    run_sep = p.add_run("  —  ")
    run_sep.font.color.rgb = TEXT_MED
    run_sep.font.name = "Calibri"
    run_s = p.add_run(school)
    run_s.font.size = Pt(10)
    run_s.font.color.rgb = ACCENT
    run_s.font.name = "Calibri"
    p2 = doc.add_paragraph()
    remove_paragraph_spacing(p2, before=0, after=2)
    run_l = p2.add_run(location_dates)
    run_l.font.size = Pt(9)
    run_l.font.color.rgb = TEXT_MED
    run_l.font.name = "Calibri"
    run_l.italic = True
    if detail:
        p3 = doc.add_paragraph()
        remove_paragraph_spacing(p3, before=0, after=4)
        run_det = p3.add_run(detail)
        run_det.font.size = Pt(9)
        run_det.font.color.rgb = TEXT_MED
        run_det.font.name = "Calibri"
        run_det.italic = True


def build_skills_table(doc, skills_data):
    """Build a clean 2-column skills grid."""
    cols = 2
    rows_needed = (len(skills_data) + cols - 1) // cols
    table = doc.add_table(rows=rows_needed, cols=cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Remove borders
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else parse_xml(f'<w:tblPr {nsdecls("w")}/>')
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="none" w:sz="0" w:space="0"/>'
        f'  <w:left w:val="none" w:sz="0" w:space="0"/>'
        f'  <w:bottom w:val="none" w:sz="0" w:space="0"/>'
        f'  <w:right w:val="none" w:sz="0" w:space="0"/>'
        f'  <w:insideH w:val="none" w:sz="0" w:space="0"/>'
        f'  <w:insideV w:val="none" w:sz="0" w:space="0"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

    for i, skill in enumerate(skills_data):
        row_idx = i // cols
        col_idx = i % cols
        cell = table.cell(row_idx, col_idx)
        cell.text = ""
        p = cell.paragraphs[0]
        remove_paragraph_spacing(p, before=2, after=2)
        # Bullet marker
        run_dot = p.add_run("●  ")
        run_dot.font.size = Pt(7)
        run_dot.font.color.rgb = ACCENT
        run_dot.font.name = "Calibri"
        run_text = p.add_run(skill)
        run_text.font.size = Pt(9.5)
        run_text.font.color.rgb = TEXT_DARK
        run_text.font.name = "Calibri"

    # Set column widths
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            cell.width = Inches(3.2)

    return table


# ══════════════════════════════════════════════════════════════
#  VERSION 1  —  Modern Professional
# ══════════════════════════════════════════════════════════════

def create_v1():
    with open("cv_data.json", "r", encoding="utf-8") as f:
        cv_data = json.load(f)
    personal = cv_data["personal"]
    fr = cv_data["fr"]

    doc = Document()
    set_narrow_margins(doc)

    # -- Default font --
    style = doc.styles["Normal"]
    font = style.font
    font.name = "Calibri"
    font.size = Pt(10)
    font.color.rgb = TEXT_DARK

    # Bullet style
    if "List Bullet" in doc.styles:
        bs = doc.styles["List Bullet"]
        bs.font.name = "Calibri"
        bs.font.size = Pt(9.5)
        bs.font.color.rgb = TEXT_DARK

    # ── Header: Name ──
    p_name = doc.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    remove_paragraph_spacing(p_name, before=0, after=0)
    run_name = p_name.add_run(personal["name_caps"])
    run_name.bold = True
    run_name.font.size = Pt(24)
    run_name.font.color.rgb = DARK
    run_name.font.name = "Calibri"
    # Letter spacing
    rPr = run_name._r.get_or_add_rPr()
    spacing = parse_xml(f'<w:spacing {nsdecls("w")} w:val="100"/>')
    rPr.append(spacing)

    # ── Headline ──
    add_body(doc,
             fr["title"],
             color=ACCENT, size=11, alignment=WD_ALIGN_PARAGRAPH.CENTER,
             space_before=4, space_after=4)

    # ── Contact line ──
    add_body(doc,
             f"{personal['location']}   ·   {personal['phone']}   ·   {personal['email']}",
             color=TEXT_MED, size=9, alignment=WD_ALIGN_PARAGRAPH.CENTER,
             space_before=0, space_after=2)

    add_thin_line(doc)

    # ── Summary ──
    add_section_heading(doc, "Sommaire")
    add_body(doc,
             "Gestionnaire de projets immobiliers cumulant plus de 7 ans d'expérience en construction "
             "résidentielle, coordination de livraison et gestion de portefeuilles multi-résidentiels. "
             "Reconnue pour sa rigueur budgétaire, son leadership terrain et sa capacité à piloter des "
             "projets complexes de l'acquisition à la post-livraison. Lauréate multi-primée en développement "
             "des affaires (Financial Bank C, Insurance Firm D).",
             size=9.5, space_before=4, space_after=6)

    # ── Core Skills ──
    add_section_heading(doc, "Compétences clés")
    skills = [
        "Gestion de projets résidentiels",
        "Coordination de livraison & SAV",
        "Contrôle des coûts et échéanciers",
        "Négociation de contrats",
        "Conformité (RBQ, LEED, CNESST)",
        "Relations investisseurs & municipalités",
        "Gestion d'équipes terrain",
        "Développement des affaires",
    ]
    build_skills_table(doc, skills)

    # ── Experience ──
    add_section_heading(doc, "Expérience professionnelle")

    # -- Omnia --
    add_job_header(doc, "Gestionnaire, Relations clients, Livraison & Service après-vente",
                   "Tech Company A", "Laval, Québec  |  2021 – Présent")
    omnia_bullets = [
        "Orchestre la livraison de projets résidentiels en assurant le respect des échéances, enveloppes budgétaires et exigences qualité à l'échelle du portefeuille",
        "Surveille les dépenses globales, identifie les déviations budgétaires et ajuste les projections financières afin de préserver la profitabilité",
        "Élabore et suit le calendrier directeur des programmes multi-résidentiels en concertation avec architectes, entrepreneurs et promoteurs",
        "Sélectionne et mandate les sous-traitants et fournisseurs par voie de négociation, maximisant les marges sur les immeubles locatifs et les RPA",
        "Assure le respect des réglementations résidentielles (RBQ, LEED, normes pour aînés) ainsi que des obligations contractuelles",
        "Administre les changements de portée (acquisitions, repositionnements) et en évalue les répercussions sur les coûts, délais et valeur du portefeuille",
        "Supervise le volet après-vente : repérage des anomalies, déploiement des sous-traitants et correction dans les meilleurs délais",
        "Conduit les rencontres d'avancement, inspections de chantier et revues stratégiques avec la haute direction",
        "Finalise les projets de façon rigoureuse : suivi des garanties, transitions locatives et amélioration continue post-livraison",        "Planifie et coordonne la livraison des condos aux acheteurs, incluant l'organisation des visites pré-livraison et la remise des clés",
        "Gère la garantie entrepreneur (1 an) : réception et traitement des plaintes, suivi des déficiences en unités privatives et parties communes jusqu'à clôture complète",
        "Agit comme point de contact principal pour locataires et propriétaires, résolvant les situations sensibles ou litigieuses avec diplomatie",
        "Prend en charge le volet administratif des actes de vente : vérification documentaire, coordination notariale et suivi jusqu'à finalisation des transactions",
        "Gère les assurances de chantier : mise en place des polices, vérification de conformité des couvertures et coordination avec les assureurs en cours de projet",    ]
    for b in omnia_bullets:
        add_bullet(doc, b)

    # -- Construction Corp B --
    add_job_header(doc, "Gestionnaire de projet",
                   "Construction Corp B", "Laval, Québec  |  2018 – 2021")
    bh_bullets = [
        "Piloté la construction de 100+ maisons unifamiliales et un projet de rue, du début à la livraison",
        "Géré le cycle complet : acquisition de terrain, permis (démolition, lotissement, construction), mise en chantier",
        "Supervisé le processus de vente : validation des contrats, financement, plans et soumissions",
        "Préparé la documentation intégrale (ouverture de chantier, Hydro-Québec, CNESST, actes notariés, déboursés)",
        "Coordonné architectes, arpenteurs et gérants de chantier pour l'alignement inter-disciplinaire",
        "Dirigé les surintendants, résolu les conflits opérationnels et déployé des solutions proactives",
        "Planifié les calendriers d'exécution, défini les jalons critiques et mesuré la progression en temps réel",
    ]
    for b in bh_bullets:
        add_bullet(doc, b)

    # -- Financial Bank C --
    add_job_header(doc, "Conseillère en sécurité financière",
                   "Financial Bank C", "Montréal, Québec  |  2012 – 2018")
    desj_bullets = [
        "Conseillé les membres sur des solutions d'assurance vie, santé, invalidité et maladie grave",
        "Développé un portefeuille d'affaires croissant par le ciblage stratégique et l'analyse des dossiers clients",
        "Stimulé la vente croisée en collaboration avec les équipes multi-secteurs",
        "Maintenu un taux de fidélisation élevé en priorisant les intérêts des membres",
        "Carrefour de l'excellence Financial Bank C — 4 années consécutives (2012–2016)",
    ]
    for i, b in enumerate(desj_bullets):
        if i == len(desj_bullets) - 1:
            p = add_bullet(doc, b)
            for run in p.runs:
                run.bold = True
        else:
            add_bullet(doc, b)

    # -- IA --
    add_job_header(doc, "Conseillère en sécurité financière",
                   "Insurance Firm D", "Laval, Québec  |  2008 – 2010")
    ia_bullets = [
        "Géré un portefeuille de clients en assurance de personnes avec focus sur la qualité du conseil",
        "Bâti un réseau de collaboration inter-agences pour maximiser les référencements",
        "Lauréate du Concours du président IA (2008–2010) — distinction pour excellence en performance",
    ]
    for i, b in enumerate(ia_bullets):
        if i == len(ia_bullets) - 1:
            p = add_bullet(doc, b)
            for run in p.runs:
                run.bold = True
        else:
            add_bullet(doc, b)

    # ── Education ──
    add_section_heading(doc, "Formation")
    add_education_entry(doc,
                        "Maîtrise en Entrepreneuriat",
                        "Advancia, École de management et d'entrepreneuriat",
                        "Paris, France  |  2004 – 2006",
                        "Création, reprise et développement d'entreprise")
    add_education_entry(doc,
                        "Baccalauréat en Économie et Gestion",
                        "Université Paris 13",
                        "Paris, France  |  2002 – 2003")

    # ── Certifications ──
    add_section_heading(doc, "Certifications")
    add_bullet(doc, "Certificat en Assurance de Personnes — AMF, Québec (2010–2020)")
    add_bullet(doc, "Inscription aux registres des lobbyistes (2017–2021)")

    # ── Tools ──
    add_section_heading(doc, "Outils et plateformes")
    tools = [
        "Microsoft Office (Word, Excel, PowerPoint, Access)",
        "Sage 50 (Simple Comptable)",
        "Outils de gestion de projet (échéanciers, suivi budgétaire)",
    ]
    for t in tools:
        add_bullet(doc, t)

    # ── Languages ──
    add_section_heading(doc, "Langues")
    p = doc.add_paragraph()
    remove_paragraph_spacing(p, before=4, after=2)
    run1 = p.add_run("Français ")
    run1.bold = True
    run1.font.size = Pt(9.5)
    run1.font.color.rgb = TEXT_DARK
    run1.font.name = "Calibri"
    run1b = p.add_run("— Langue maternelle     ")
    run1b.font.size = Pt(9.5)
    run1b.font.color.rgb = TEXT_MED
    run1b.font.name = "Calibri"
    run2 = p.add_run("Anglais ")
    run2.bold = True
    run2.font.size = Pt(9.5)
    run2.font.color.rgb = TEXT_DARK
    run2.font.name = "Calibri"
    run2b = p.add_run("— Professionnel")
    run2b.font.size = Pt(9.5)
    run2b.font.color.rgb = TEXT_MED
    run2b.font.name = "Calibri"

    return doc


# ══════════════════════════════════════════════════════════════
#  VERSION 2  —  Executive Tone
# ══════════════════════════════════════════════════════════════

def create_v2():
    doc = Document()
    set_narrow_margins(doc)

    style = doc.styles["Normal"]
    font = style.font
    font.name = "Calibri"
    font.size = Pt(10)
    font.color.rgb = TEXT_DARK

    if "List Bullet" in doc.styles:
        bs = doc.styles["List Bullet"]
        bs.font.name = "Calibri"
        bs.font.size = Pt(9.5)
        bs.font.color.rgb = TEXT_DARK

    # ── Header ──
    p_name = doc.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    remove_paragraph_spacing(p_name, before=0, after=0)
    run_name = p_name.add_run(personal["name_caps"])
    run_name.bold = True
    run_name.font.size = Pt(26)
    run_name.font.color.rgb = DARK
    run_name.font.name = "Calibri"
    rPr = run_name._r.get_or_add_rPr()
    spacing = parse_xml(f'<w:spacing {nsdecls("w")} w:val="120"/>')
    rPr.append(spacing)

    # ── Headline (multi-line for executive weight) ──
    add_body(doc,
             "Directrice de projets immobiliers résidentiels",
             bold=True, color=ACCENT, size=12, alignment=WD_ALIGN_PARAGRAPH.CENTER,
             space_before=6, space_after=0)
    add_body(doc,
             "Pilotage de portefeuilles multi-résidentiels  ·  Livraison & Performance opérationnelle",
             color=LIGHT_ACCENT, size=10, alignment=WD_ALIGN_PARAGRAPH.CENTER,
             space_before=0, space_after=4)

    # ── Contact ──
    add_body(doc,
             f"{personal['location']}   ·   {personal['phone']}   ·   {personal['email']}",
             color=TEXT_MED, size=9, alignment=WD_ALIGN_PARAGRAPH.CENTER,
             space_before=0, space_after=2)

    add_thin_line(doc)

    # ── Executive Summary ──
    add_section_heading(doc, "Profil exécutif")
    add_body(doc,
             "Leader opérationnelle en gestion de projets immobiliers résidentiels avec plus de 7 ans "
             "d'expérience dans le pilotage de développements complexes — de l'acquisition foncière à la "
             "post-livraison. Experte en contrôle budgétaire, négociation de contrats et conformité "
             "réglementaire, avec un historique démontré de livraisons dans les délais et le respect des "
             "marges. Multi-primée pour l'excellence en performance (Financial Bank C, Insurance Firm D). "
             "Formation exécutive en entrepreneuriat (Paris).",
             size=9.5, space_before=4, space_after=6)

    # ── Strategic Expertise (3-column table) ──
    add_section_heading(doc, "Expertise stratégique")

    headers = ["Gestion de projets", "Opérations & Livraison", "Leadership & Affaires"]
    col_data = [
        ["Pilotage de portefeuilles résidentiels",
         "Développements multi-résidentiels",
         "Gestion de scope et repositionnement",
         "Clôture et optimisation post-livraison",
         "Livraison de condos & remise de clés"],
        ["Contrôle des coûts et échéanciers",
         "Conformité RBQ, LEED, CNESST",
         "Coordination sous-traitants",
         "Service après-vente & garantie",
         "Assurances de chantier"],
        ["Négociation de contrats majeurs",
         "Relations investisseurs & municipalités",
         "Développement des affaires",
         "Direction d'équipes terrain",
         "Administration des ventes (notaires)"],
    ]
    table = doc.add_table(rows=1 + len(col_data[0]), cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Remove table borders
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else parse_xml(f'<w:tblPr {nsdecls("w")}/>')
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="none" w:sz="0" w:space="0"/>'
        f'  <w:left w:val="none" w:sz="0" w:space="0"/>'
        f'  <w:bottom w:val="none" w:sz="0" w:space="0"/>'
        f'  <w:right w:val="none" w:sz="0" w:space="0"/>'
        f'  <w:insideH w:val="none" w:sz="0" w:space="0"/>'
        f'  <w:insideV w:val="none" w:sz="0" w:space="0"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

    # Header row
    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        set_cell_shading(cell, DIVIDER_COLOR)
        cell.text = ""
        p = cell.paragraphs[0]
        remove_paragraph_spacing(p, before=4, after=4)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(h)
        run.bold = True
        run.font.size = Pt(8.5)
        run.font.color.rgb = WHITE
        run.font.name = "Calibri"

    # Data rows
    for row_idx in range(len(col_data[0])):
        for col_idx in range(3):
            cell = table.cell(row_idx + 1, col_idx)
            if row_idx % 2 == 0:
                set_cell_shading(cell, LIGHT_BG)
            cell.text = ""
            p = cell.paragraphs[0]
            remove_paragraph_spacing(p, before=2, after=2)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(col_data[col_idx][row_idx])
            run.font.size = Pt(8.5)
            run.font.color.rgb = TEXT_DARK
            run.font.name = "Calibri"

    # ── Experience ──
    add_section_heading(doc, "Parcours professionnel")

    # -- Omnia --
    add_job_header(doc, "Gestionnaire, Relations clients, Livraison & Service après-vente",
                   "Tech Company A", "Laval, Québec  |  2021 – Présent")
    # Scope line
    add_body(doc,
             "Direction de la livraison et de la gestion post-vente de programmes résidentiels multi-sites, "
             "en interface avec l'ensemble des intervenants internes et externes.",
             italic=True, color=TEXT_MED, size=9, space_before=0, space_after=4)

    omnia_bullets = [
        "Orchestre la livraison de projets résidentiels en assurant le respect des échéances, enveloppes budgétaires et exigences qualité à l'échelle du portefeuille",
        "Surveille les dépenses globales, identifie les déviations budgétaires et ajuste les projections financières afin de préserver la profitabilité",
        "Élabore et suit le calendrier directeur des programmes multi-résidentiels en concertation avec architectes, entrepreneurs et promoteurs",
        "Sélectionne et mandate les sous-traitants et fournisseurs par voie de négociation, maximisant les marges sur les immeubles locatifs et les RPA",
        "Assure le respect des réglementations résidentielles (RBQ, LEED, normes pour aînés) ainsi que des obligations contractuelles",
        "Administre les changements de portée (acquisitions, repositionnements) et en évalue les répercussions sur les coûts, délais et valeur du portefeuille",
        "Supervise le volet après-vente : repérage des anomalies, déploiement des sous-traitants et correction dans les meilleurs délais",
        "Conduit les rencontres d'avancement, inspections de chantier et revues stratégiques avec la haute direction",
        "Finalise les projets de façon rigoureuse : suivi des garanties, transitions locatives et amélioration continue post-livraison",
        "Planifie et coordonne la livraison des condos aux acheteurs, incluant l'organisation des visites pré-livraison et la remise des clés",
        "Gère la garantie entrepreneur (1 an) : réception et traitement des plaintes, suivi des déficiences en unités privatives et parties communes jusqu'à clôture complète",
        "Agit comme point de contact principal pour locataires et propriétaires, résolvant les situations sensibles ou litigieuses avec diplomatie",
        "Prend en charge le volet administratif des actes de vente : vérification documentaire, coordination notariale et suivi jusqu'à finalisation des transactions",
        "Gère les assurances de chantier : mise en place des polices, vérification de conformité des couvertures et coordination avec les assureurs en cours de projet",
    ]
    for b in omnia_bullets:
        add_bullet(doc, b)

    # -- Construction Corp B --
    add_job_header(doc, "Gestionnaire de projet",
                   "Construction Corp B", "Laval, Québec  |  2018 – 2021")
    add_body(doc,
             "Gestion complète d'un programme de construction de 100+ maisons unifamiliales et d'un projet de développement de rue.",
             italic=True, color=TEXT_MED, size=9, space_before=0, space_after=4)

    bh_bullets = [
        "Piloté un portefeuille de 100+ maisons unifamiliales de l'acquisition foncière à la livraison, dans le respect des budgets et échéanciers",
        "Géré le cycle de vie complet : acquisition, obtention de permis, mise en chantier et clôture",
        "Supervisé le processus de vente : validation des contrats, financement, plans et soumissions",
        "Coordonné architectes, arpenteurs et gérants de chantier pour optimiser l'alignement inter-disciplinaire",
        "Dirigé les surintendants terrain, résolu les conflits opérationnels et déployé des solutions correctives proactives",
        "Établi les calendriers d'exécution, défini les jalons critiques et mesuré la performance par rapport aux objectifs",
    ]
    for b in bh_bullets:
        add_bullet(doc, b)

    # -- Financial Bank C --
    add_job_header(doc, "Conseillère en sécurité financière",
                   "Financial Bank C", "Montréal, Québec  |  2012 – 2018")
    desj_bullets = [
        "Conseillé les membres sur des solutions d'assurance adaptées à leur profil de risque",
        "Développé un portefeuille d'affaires croissant par ciblage stratégique et analyse approfondie des dossiers",
        "Stimulé la vente croisée en collaboration avec les équipes multi-secteurs",
        "Carrefour de l'excellence Financial Bank C — 4 années consécutives (2012–2016)",
    ]
    for i, b in enumerate(desj_bullets):
        if i == len(desj_bullets) - 1:
            p = add_bullet(doc, b)
            for run in p.runs:
                run.bold = True
        else:
            add_bullet(doc, b)

    # -- IA --
    add_job_header(doc, "Conseillère en sécurité financière",
                   "Insurance Firm D", "Laval, Québec  |  2008 – 2010")
    ia_bullets = [
        "Géré un portefeuille clients en assurance de personnes avec focus qualité et croissance",
        "Lauréate du Concours du président IA (2008–2010) — distinction nationale pour excellence",
    ]
    for i, b in enumerate(ia_bullets):
        if i == len(ia_bullets) - 1:
            p = add_bullet(doc, b)
            for run in p.runs:
                run.bold = True
        else:
            add_bullet(doc, b)

    # ── Education ──
    add_section_heading(doc, "Formation")
    add_education_entry(doc,
                        "Maîtrise en Entrepreneuriat",
                        "Advancia, École de management et d'entrepreneuriat",
                        "Paris, France  |  2004 – 2006",
                        "Création, reprise et développement d'entreprise")
    add_education_entry(doc,
                        "Baccalauréat en Économie et Gestion",
                        "Université Paris 13",
                        "Paris, France  |  2002 – 2003")

    # ── Certifications ──
    add_section_heading(doc, "Certifications et accréditations")
    add_bullet(doc, "Certificat en Assurance de Personnes — AMF, Québec (2010–2020)")
    add_bullet(doc, "Inscription aux registres des lobbyistes (2017–2021)")

    # ── Tools ──
    add_section_heading(doc, "Environnement technique")
    tools = [
        "Bureautique : Microsoft Office (Word, Excel, PowerPoint, Access)",
        "Comptabilité : Sage 50 (Simple Comptable)",
        "Gestion de projet : Échéanciers, suivi budgétaire, coordination documentaire",
    ]
    for t in tools:
        add_bullet(doc, t)

    # ── Languages ──
    add_section_heading(doc, "Langues")
    p = doc.add_paragraph()
    remove_paragraph_spacing(p, before=4, after=2)
    run1 = p.add_run("Français ")
    run1.bold = True
    run1.font.size = Pt(9.5)
    run1.font.color.rgb = TEXT_DARK
    run1.font.name = "Calibri"
    run1b = p.add_run("— Langue maternelle     ")
    run1b.font.size = Pt(9.5)
    run1b.font.color.rgb = TEXT_MED
    run1b.font.name = "Calibri"
    run2 = p.add_run("Anglais ")
    run2.bold = True
    run2.font.size = Pt(9.5)
    run2.font.color.rgb = TEXT_DARK
    run2.font.name = "Calibri"
    run2b = p.add_run("— Professionnel")
    run2b.font.size = Pt(9.5)
    run2b.font.color.rgb = TEXT_MED
    run2b.font.name = "Calibri"

    return doc


# ══════════════════════════════════════════════════════════════
#  Generate both files
# ══════════════════════════════════════════════════════════════

if __name__ == "__main__":
    output_dir = os.path.dirname(os.path.abspath(__file__))

    v1 = create_v1()
    v1_path = os.path.join(output_dir, "CV_Jane_Doe_Modern_V1.docx")
    v1.save(v1_path)
    print(f"✓ V1 saved: {v1_path}")

    v2 = create_v2()
    v2_path = os.path.join(output_dir, "CV_Jane_Doe_Executive_V2.docx")
    try:
        v2.save(v2_path)
    except PermissionError:
        v2_path = os.path.join(output_dir, "CV_Jane_Doe_Executive_V2_updated.docx")
        v2.save(v2_path)
    print(f"✓ V2 saved: {v2_path}")
