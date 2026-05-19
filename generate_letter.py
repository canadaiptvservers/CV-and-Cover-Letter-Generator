"""Generate a premium executive cover letter for Jane Doe."""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml
import os
import json

# ── Color palette (matching CV) ──
DARK = RGBColor(0x1A, 0x1A, 0x2E)
ACCENT = RGBColor(0x2D, 0x5F, 0x8A)
TEXT_DARK = RGBColor(0x2C, 0x2C, 0x2C)
TEXT_MED = RGBColor(0x55, 0x55, 0x55)
DIVIDER_COLOR = "2D5F8A"


def set_margins(doc):
    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)


def sp(paragraph, before=0, after=0):
    pf = paragraph.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)


def add_line(doc, color=DIVIDER_COLOR):
    p = doc.add_paragraph()
    sp(p, before=2, after=2)
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="1" w:color="{color}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


def add_text(doc, text, bold=False, color=TEXT_DARK, size=10.5, italic=False,
             align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=6, line_spacing=1.3):
    p = doc.add_paragraph()
    p.alignment = align
    sp(p, before=before, after=after)
    p.paragraph_format.line_spacing = line_spacing
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.name = "Calibri"
    return p


def build_letter():
    with open("cv_data.json", "r", encoding="utf-8") as f:
        cv_data = json.load(f)
    personal = cv_data["personal"]
    letter = cv_data["cover_letter"]

    doc = Document()
    set_margins(doc)

    # Default style
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10.5)
    style.font.color.rgb = TEXT_DARK

    # ══════════════════════════════════════════
    #  HEADER
    # ══════════════════════════════════════════

    # Name
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    sp(p, before=0, after=0)
    run = p.add_run(personal["name_caps"])
    run.bold = True
    run.font.size = Pt(20)
    run.font.color.rgb = DARK
    run.font.name = "Calibri"
    rPr = run._r.get_or_add_rPr()
    spacing = parse_xml(f'<w:spacing {nsdecls("w")} w:val="80"/>')
    rPr.append(spacing)

    # Title
    add_text(doc,
             "Directrice de projets immobiliers résidentiels",
             bold=False, color=ACCENT, size=11, before=2, after=0)

    # Contact
    add_text(doc,
             f"{personal['location']}  ·  {personal['phone']}  ·  {personal['email']}",
             color=TEXT_MED, size=9, before=2, after=2)

    add_line(doc)

    # ══════════════════════════════════════════
    #  DATE & RECIPIENT
    # ══════════════════════════════════════════

    add_text(doc, "Le 2 avril 2026", color=TEXT_MED, size=9.5, before=16, after=16,
             italic=True)

    # Recipient block
    add_text(doc, "[Nom du/de la destinataire]", bold=True, size=10.5, before=0, after=0)
    add_text(doc, "[Titre]", size=10.5, before=0, after=0)
    add_text(doc, "[Nom de l'entreprise]", size=10.5, before=0, after=0)
    add_text(doc, "[Adresse]", size=10.5, before=0, after=12)

    # ══════════════════════════════════════════
    #  SUBJECT LINE
    # ══════════════════════════════════════════

    p = doc.add_paragraph()
    sp(p, before=4, after=12)
    run_obj = p.add_run("Objet : ")
    run_obj.bold = True
    run_obj.font.size = Pt(10.5)
    run_obj.font.color.rgb = DARK
    run_obj.font.name = "Calibri"
    run_sub = p.add_run("Candidature au poste de [Titre du poste]")
    run_sub.font.size = Pt(10.5)
    run_sub.font.color.rgb = TEXT_DARK
    run_sub.font.name = "Calibri"

    # ══════════════════════════════════════════
    #  SALUTATION
    # ══════════════════════════════════════════

    add_text(doc, "Madame, Monsieur,", size=10.5, before=4, after=10)

    # ══════════════════════════════════════════
    #  BODY — PARAGRAPH 1: THE HOOK
    # ══════════════════════════════════════════

    add_text(doc,
             "Forte de plus de sept années à piloter des projets immobiliers résidentiels complexes, "
             "de l'acquisition foncière à la post-livraison, et d'un parcours antérieur en services "
             "financiers où j'ai été distinguée à plusieurs reprises pour l'excellence de ma performance, "
             "je vous soumets ma candidature avec la conviction que mon profil allie la vision stratégique, "
             "la rigueur opérationnelle et le leadership nécessaires pour contribuer de façon décisive à "
             "la croissance de votre organisation.",
             size=10.5, before=0, after=10)

    # ══════════════════════════════════════════
    #  BODY — PARAGRAPH 2: VALUE PROPOSITION
    # ══════════════════════════════════════════

    add_text(doc,
             "Au sein d'Tech Company A, je gère la relation client, la livraison de condos et le "
             "service après-vente de programmes résidentiels multi-sites. Je coordonne la livraison des "
             "unités aux acheteurs, administre la garantie entrepreneur d'un an (déficiences privatives et "
             "parties communes), et agis comme point de contact principal pour locataires et propriétaires. "
             "J'assume également le volet administratif des actes de vente en coordination avec les notaires, "
             "la gestion des assurances de chantier, et le contrôle budgétaire et réglementaire (RBQ, LEED, "
             "normes pour aînés). Je coordonne l'ensemble des parties prenantes (investisseurs, municipalités, "
             "architectes, entrepreneurs) et préside les revues stratégiques avec la direction. "
             "Antérieurement chez Construction Corp B, j'ai piloté de bout en bout un portefeuille de plus de cent "
             "maisons unifamiliales, de l'obtention des permis à la clôture financière.",
             size=10.5, before=0, after=10)

    # ══════════════════════════════════════════
    #  BODY — PARAGRAPH 3: DIFFERENTIATOR
    # ══════════════════════════════════════════

    add_text(doc,
             "Ce qui me distingue, c'est la combinaison atypique d'une expertise immobilière terrain et "
             "d'une solide expérience en services financiers. Chez Financial Bank C, j'ai été reconnue au "
             "Carrefour de l'excellence pendant quatre années consécutives ; chez Insurance Firm D, "
             "j'ai remporté le Concours du président pour ma performance commerciale. Cette double "
             "compétence me confère une compréhension transversale des enjeux de rentabilité, de gestion "
             "du risque et de développement des affaires, trois piliers essentiels à tout rôle de "
             "direction générale.",
             size=10.5, before=0, after=10)

    # ══════════════════════════════════════════
    #  BODY — PARAGRAPH 4: STRATEGIC FIT
    # ══════════════════════════════════════════

    add_text(doc,
             "Titulaire d'une maîtrise en Entrepreneuriat de l'école Advancia à Paris, spécialisée en "
             "création et développement d'entreprise, j'ai bâti ma carrière sur une approche "
             "entrepreneuriale de la gestion : prise de décision agile, optimisation des marges, "
             "mobilisation des équipes et orientation résultats. Je suis convaincue que cette posture, "
             "conjuguée à ma connaissance approfondie des dynamiques du marché résidentiel québécois, "
             "constitue un levier puissant pour accélérer vos objectifs de croissance et de performance "
             "opérationnelle.",
             size=10.5, before=0, after=10)

    # ══════════════════════════════════════════
    #  BODY — PARAGRAPH 5: CLOSING POWER
    # ══════════════════════════════════════════

    add_text(doc,
             "Je serais honorée de vous exposer, lors d'un entretien, la manière concrète dont mon "
             "expérience et ma vision pourraient servir la mission de [Nom de l'entreprise]. Je reste "
             "à votre entière disposition pour convenir d'un échange à votre convenance.",
             size=10.5, before=0, after=10)

    # ══════════════════════════════════════════
    #  CLOSING
    # ══════════════════════════════════════════

    add_text(doc,
             "Veuillez agréer, Madame, Monsieur, l'expression de mes salutations distinguées.",
             size=10.5, before=4, after=20)

    # Signature block
    p_sig = doc.add_paragraph()
    sp(p_sig, before=0, after=0)
    run_sig = p_sig.add_run(personal["name"])
    run_sig.bold = True
    run_sig.font.size = Pt(12)
    run_sig.font.color.rgb = DARK
    run_sig.font.name = "Calibri"

    add_text(doc, f"{personal['phone']}  ·  {personal['email']}",
             color=TEXT_MED, size=9, before=2, after=0)

    return doc


if __name__ == "__main__":
    output_dir = os.path.dirname(os.path.abspath(__file__))
    doc = build_letter()
    path = os.path.join(output_dir, "Lettre_Motivation_Jane_Doe.docx")
    try:
        doc.save(path)
    except PermissionError:
        path = os.path.join(output_dir, "Lettre_Motivation_Jane_Doe_v2.docx")
        doc.save(path)
    print(f"✓ Saved: {path}")
