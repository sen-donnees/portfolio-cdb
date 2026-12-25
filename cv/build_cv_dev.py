#!/usr/bin/env python3
"""CV version A — Développeur Python / Django."""
import docx
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

NAVY = RGBColor(0x1F, 0x38, 0x64)
GREY = RGBColor(0x59, 0x59, 0x59)
DARK = RGBColor(0x11, 0x11, 0x11)
TXT = RGBColor(0x22, 0x22, 0x22)
FONT = "Calibri"

doc = Document()
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.top_margin = Cm(1.0)
sec.bottom_margin = Cm(1.0)
sec.left_margin = Cm(1.2)
sec.right_margin = Cm(1.2)

normal = doc.styles["Normal"]
normal.font.name = FONT
normal.font.size = Pt(10.5)


def set_border(paragraph, color="1F3864", sz=4):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), str(sz))
    bottom.set(qn('w:space'), '4')
    bottom.set(qn('w:color'), color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def add_hyperlink(paragraph, url, text, color="1155CC", underline=True):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)
    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:ascii'), FONT); rFonts.set(qn('w:hAnsi'), FONT)
    rPr.append(rFonts)
    sz = OxmlElement('w:sz'); sz.set(qn('w:val'), '18'); rPr.append(sz)
    c = OxmlElement('w:color'); c.set(qn('w:val'), color); rPr.append(c)
    if underline:
        u = OxmlElement('w:u'); u.set(qn('w:val'), 'single'); rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement('w:t'); t.text = text; new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def section_heading(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    set_border(p)
    r = p.add_run(text.upper())
    r.bold = True
    r.font.color.rgb = NAVY
    r.font.size = Pt(10.5)
    return p


def role_line(role, dates):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(18.5), WD_TAB_ALIGNMENT.RIGHT)
    r1 = p.add_run(role)
    r1.bold = True; r1.font.size = Pt(10.5); r1.font.color.rgb = DARK
    r2 = p.add_run("\t" + dates)
    r2.italic = True; r2.font.size = Pt(9.5); r2.font.color.rgb = GREY
    return p


def org_line(org):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(org)
    r.bold = True; r.font.size = Pt(9.5); r.font.color.rgb = NAVY
    return p


def bullet(text):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Cm(0.55)
    for run in p.runs:
        run.font.size = Pt(9.5)
    r = p.add_run(text)
    r.font.size = Pt(9.5); r.font.color.rgb = TXT; r.font.name = FONT
    return p


def plain(text, after=3, size=9.5, italic=False, bold=False, color=TXT):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    r = p.add_run(text)
    r.font.size = Pt(size); r.font.color.rgb = color; r.italic = italic; r.bold = bold
    return p


def edu_line(degree, dates):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(18.5), WD_TAB_ALIGNMENT.RIGHT)
    r1 = p.add_run(degree)
    r1.bold = True; r1.font.size = Pt(9.5); r1.font.color.rgb = DARK
    r2 = p.add_run("\t" + dates)
    r2.italic = True; r2.font.size = Pt(9); r2.font.color.rgb = GREY
    return p


def edu_org(org):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4.5)
    r = p.add_run(org)
    r.font.size = Pt(9); r.font.color.rgb = GREY
    return p


def skill_line(cat, items):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2.5)
    r1 = p.add_run(cat + " : ")
    r1.bold = True; r1.font.size = Pt(9.5); r1.font.color.rgb = DARK
    r2 = p.add_run(items)
    r2.font.size = Pt(9.5); r2.font.color.rgb = TXT
    return p


# Header
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(1)
r = p.add_run("CHEIKH DAROU BEYE")
r.bold = True; r.font.size = Pt(20); r.font.color.rgb = NAVY

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(6)
r = p.add_run("Développeur Python / Django")
r.font.size = Pt(12); r.font.color.rgb = RGBColor(0x33, 0x33, 0x33)

p = doc.add_paragraph()
set_border(p, color="1F3864", sz=8)
p.paragraph_format.space_after = Pt(7)
r = p.add_run("Avignon — mobile (Lyon, Montpellier, Marseille, Paris) et télétravail  |  +33 6 61 74 78 96  |  cheikhdaroubeye@gmail.com")
r.font.size = Pt(9); r.font.color.rgb = GREY

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(2)
add_hyperlink(p, "https://sen-donnees.github.io/portfolio-cdb/", "Portfolio")
r = p.add_run("   |   ")
r.font.size = Pt(9); r.font.color.rgb = GREY
add_hyperlink(p, "https://www.linkedin.com/in/cheikh-darou-beye-9544991b8/", "LinkedIn")
r = p.add_run("   |   ")
r.font.size = Pt(9); r.font.color.rgb = GREY
add_hyperlink(p, "https://github.com/sen-donnees", "GitHub")

section_heading("Profil")
plain(
    "Développeur Python / Django, formé aux statistiques et à la science des données "
    "(Master 2, Université Grenoble Alpes). Je conçois, développe et mets en production des "
    "applications web complètes — plateforme de recrutement, générateur de documents, "
    "marketplace — de la base de données à l'interface, avec tests automatisés et intégration "
    "continue.",
    after=4
)

section_heading("Expérience professionnelle")

role_line("Cofondateur & Développeur", "2025 – présent")
org_line("Projets indépendants — plateformes web en production")
bullet(
    "YoonuJob (cofondateur, directeur technique) — plateforme de recrutement : candidats, "
    "entreprises, back-office sur mesure (~19 écrans), générateur de CV. 9 entreprises et plus "
    "de 1 600 candidats inscrits à ce jour. 300+ tests automatisés ; Django 5.2, PostgreSQL, "
    "Tailwind CSS, Docker."
)
bullet(
    "DocuSen (fondateur) — génération de documents professionnels (27 types, 5 familles), export "
    "PDF (WeasyPrint). 693 tests automatisés, intégration continue (GitHub Actions). Intégré "
    "depuis à YoonuJob."
)

role_line("Chef de Projet Data Analyst (CDD)", "Mars 2023 – Mai 2024")
org_line("ITSAP – Institut de l'Abeille (INRAE), Avignon")
bullet(
    "Conception d'une plateforme de données pour capteurs connectés (nettoyage, validation, "
    "base PostgreSQL) et d'un tableau de bord interactif (R Shiny) mis en production."
)

section_heading("Formation")
edu_line("Master 1 & 2 Mathématiques et Applications — parcours Statistiques et Science des Données", "2021 – 2023")
edu_org("Université Grenoble Alpes")
edu_line("Licence 3 Mathématiques & Master 1 Mathématiques — parcours Analyse Appliquée et Physique Mathématique", "2018 – 2021")
edu_org("Université de Toulon")
edu_line("Licence Mathématiques, Physique et Informatique", "2017 – 2018")
edu_org("Université Cheikh Anta Diop, Dakar")

section_heading("Compétences techniques")
skill_line("Langages", "Python, JavaScript, SQL, HTML/CSS")
skill_line("Web & Frameworks", "Django, Tailwind CSS, HTMX, Bootstrap")
skill_line("Bases de données", "PostgreSQL, MySQL, SQLite")
skill_line("Tests & Qualité", "pytest, framework de test Django, intégration continue (GitHub Actions)")
skill_line("DevOps & Outils", "Docker, Git/GitHub, Render, WeasyPrint")
skill_line("Sécurité applicative", "django-axes, limitation de débit, nettoyage des entrées utilisateur")
skill_line("Notions data", "R, statistiques appliquées (formation Master 2)")

section_heading("Langues")
plain("Français — langue maternelle   |   Anglais — B2   |   Wolof   |   Espagnol", after=2)

doc.save("/home/cheik/mes_projets/portfolio-cdb/cv/cv_cheikh_beye_dev.docx")
print("saved dev")
