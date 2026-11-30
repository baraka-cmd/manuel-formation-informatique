from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.section import WD_SECTION

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "document-word" / "Introduction-generale-informatique.docx"
IMAGE = ROOT / "Poste informatique avec repères visuels.png"
OUT.parent.mkdir(parents=True, exist_ok=True)

TEAL = "0F766E"
NAVY = "0F172A"
PALE = "E6F4F1"
LIGHT = "F1F5F9"

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.top_margin, sec.bottom_margin = Cm(2.2), Cm(2.2)
sec.left_margin, sec.right_margin = Cm(2.5), Cm(2.5)

styles = doc.styles
normal = styles["Normal"]
normal.font.name = "Poppins"
normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Poppins")
normal.font.size = Pt(11)
normal.font.color.rgb = RGBColor.from_string(NAVY)
normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
normal.paragraph_format.line_spacing = 1.5
normal.paragraph_format.space_after = Pt(7)

for name, size, color in [("Title", 26, TEAL), ("Heading 1", 17, TEAL), ("Heading 2", 13, NAVY)]:
    st = styles[name]
    st.font.name = "Poppins"
    st._element.rPr.rFonts.set(qn("w:eastAsia"), "Poppins")
    st.font.size = Pt(size)
    st.font.bold = True
    st.font.color.rgb = RGBColor.from_string(color)
    st.paragraph_format.space_before = Pt(12)
    st.paragraph_format.space_after = Pt(6)

def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd"); shd.set(qn("w:fill"), fill); tcPr.append(shd)

def set_cell_text(cell, text, bold=False, color=NAVY, size=10):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15
    r = p.add_run(text); r.bold = bold
    r.font.name = "Poppins"; r._element.rPr.rFonts.set(qn("w:eastAsia"), "Poppins")
    r.font.size = Pt(size); r.font.color.rgb = RGBColor.from_string(color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

p=doc.add_paragraph()
p.alignment=WD_ALIGN_PARAGRAPH.LEFT
p.paragraph_format.space_after=Pt(2)
r=p.add_run("MANUEL DE FORMATION INFORMATIQUE")
r.bold=True; r.font.name="Poppins"; r.font.size=Pt(9); r.font.color.rgb=RGBColor.from_string(TEAL)

doc.add_paragraph("Introduction générale à l’informatique", "Title")
p=doc.add_paragraph()
p.alignment=WD_ALIGN_PARAGRAPH.LEFT
r=p.add_run("Les premières notions pour prendre en main un ordinateur")
r.italic=True; r.font.name="Poppins"; r.font.size=Pt(12); r.font.color.rgb=RGBColor.from_string("64748B")

doc.add_heading("1. Pourquoi apprendre l’informatique ?", level=1)
doc.add_paragraph("L’informatique occupe aujourd’hui une place importante dans la vie quotidienne, les études et le travail. Elle permet de traiter des informations, de rédiger des documents, de calculer, de conserver des données, de communiquer et de rechercher des connaissances. Savoir utiliser un ordinateur est donc une compétence utile pour apprendre, travailler avec méthode et participer au monde numérique.")

doc.add_heading("2. Qu’est-ce qu’un ordinateur ?", level=1)
doc.add_paragraph("Un ordinateur est un appareil électronique capable de recevoir des données, de les traiter selon des instructions, de les mémoriser et de présenter un résultat. Il fonctionne grâce à deux éléments complémentaires : le matériel (les composants que l’on peut toucher) et les logiciels (les programmes qui indiquent à l’ordinateur ce qu’il doit faire).")

doc.add_heading("3. Les principales parties d’un ordinateur et leurs rôles", level=1)
doc.add_paragraph("Pour utiliser un ordinateur de bureau, il est important de reconnaître ses principaux éléments et de comprendre leur utilité.")

if IMAGE.exists():
    pic=doc.add_picture(str(IMAGE), width=Cm(15.5))
    doc.paragraphs[-1].alignment=WD_ALIGN_PARAGRAPH.CENTER
    cap=doc.add_paragraph("Illustration — Les principales parties d’un poste informatique.")
    cap.alignment=WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_after=Pt(8)
    for run in cap.runs:
        run.italic=True; run.font.name="Poppins"; run.font.size=Pt(9); run.font.color.rgb=RGBColor.from_string("64748B")

table=doc.add_table(rows=1, cols=2)
table.alignment=WD_TABLE_ALIGNMENT.CENTER
table.style="Table Grid"
headers=table.rows[0].cells
set_cell_text(headers[0],"ÉLÉMENT",True,"FFFFFF",10); shade(headers[0],TEAL)
set_cell_text(headers[1],"UTILITÉ",True,"FFFFFF",10); shade(headers[1],TEAL)
rows=[
("Écran (moniteur)","Affiche les textes, les images, les fenêtres et les résultats des actions."),
("Unité centrale (boîtier)","Contient les composants essentiels qui exécutent les instructions et traitent les données. Le processeur se trouve à l’intérieur : il ne désigne pas tout le boîtier."),
("Clavier","Permet de saisir des lettres, des chiffres, des signes et des commandes."),
("Souris","Permet de déplacer le pointeur, de sélectionner des éléments et de cliquer."),
("Haut-parleurs","Restituent le son, par exemple la voix, la musique ou les alertes."),
("Imprimante","Permet de produire sur papier un document ou une image. Elle est généralement un périphérique complémentaire."),
]
for i,(a,b) in enumerate(rows):
    cells=table.add_row().cells
    set_cell_text(cells[0],a,True,NAVY,9.5); set_cell_text(cells[1],b,False,NAVY,9.5)
    if i%2==0:
        shade(cells[0],LIGHT); shade(cells[1],LIGHT)
doc.add_paragraph("Ces éléments travaillent ensemble. L’utilisateur donne des instructions avec le clavier ou la souris ; l’ordinateur traite les informations et affiche le résultat à l’écran, puis peut le restituer par le son ou l’imprimer.")

doc.add_heading("4. Le programme de notre formation", level=1)
doc.add_paragraph("Cette formation est organisée progressivement. Nous allons apprendre à utiliser les outils suivants :")
for item in [
"Windows : découvrir l’environnement de l’ordinateur, le bureau, les fenêtres et les réglages essentiels.",
"Microsoft Word : saisir, corriger, présenter et enregistrer des documents.",
"Microsoft PowerPoint : préparer des présentations claires et illustrées.",
"Microsoft Excel : organiser des données dans des tableaux et effectuer des calculs de base.",
"Initiation à Internet : comprendre la navigation, rechercher des informations et adopter de bonnes habitudes en ligne."
]:
    p=doc.add_paragraph(style="List Bullet")
    p.paragraph_format.left_indent=Cm(.6)
    p.add_run(item)

doc.add_heading("5. Comment allons-nous apprendre ?", level=1)
doc.add_paragraph("Chaque chapitre associera une explication simple, des illustrations, des manipulations guidées et des exercices. Il faudra lire les consignes, observer les captures, réaliser les étapes sur l’ordinateur et vérifier ce que l’on a compris. L’objectif n’est pas seulement de mémoriser les noms des commandes, mais de savoir les utiliser de manière autonome.")

p=doc.add_paragraph()
p.paragraph_format.space_before=Pt(8)
pPr=p._p.get_or_add_pPr(); shd=OxmlElement("w:shd"); shd.set(qn("w:fill"),PALE); pPr.append(shd)
r=p.add_run("Première étape : Windows"); r.bold=True; r.font.color.rgb=RGBColor.from_string(TEAL)
p.add_run("\nNous commencerons par Windows, car c’est l’environnement dans lequel nous apprendrons à manipuler l’ordinateur, à ouvrir les applications et à organiser nos fichiers. Une bonne maîtrise de ces bases facilitera ensuite l’apprentissage de Word, PowerPoint, Excel et d’Internet.")

# Footer with automatic page numbering
footer=sec.footer.paragraphs[0]
footer.alignment=WD_ALIGN_PARAGRAPH.CENTER
run=footer.add_run("Manuel de formation informatique  •  ")
run.font.name="Poppins"; run.font.size=Pt(9); run.font.color.rgb=RGBColor.from_string("64748B")
fld=OxmlElement("w:fldSimple"); fld.set(qn("w:instr"),"PAGE"); footer._p.append(fld)

doc.core_properties.title="Introduction générale à l’informatique"
doc.core_properties.subject="Manuel pédagogique d’initiation à l’informatique"
doc.core_properties.author="Manuel de formation informatique"
doc.save(OUT)
print(f"Document Word créé : {OUT}")
