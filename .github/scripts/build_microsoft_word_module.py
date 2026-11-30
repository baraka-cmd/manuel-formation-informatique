from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "document-word" / "Formation-Microsoft-Word.docx"
IMAGES = [ROOT / "word" / "1.png", ROOT / "word" / "2.PNG"]
OUT.parent.mkdir(parents=True, exist_ok=True)

TEAL, NAVY, PALE, LIGHT, GREY = "0F766E", "0F172A", "E6F4F1", "F1F5F9", "64748B"
doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.top_margin, sec.bottom_margin = Cm(2.1), Cm(2.1)
sec.left_margin, sec.right_margin = Cm(2.35), Cm(2.35)

styles = doc.styles
normal = styles["Normal"]
normal.font.name = "Poppins"
normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Poppins")
normal.font.size = Pt(10.5)
normal.font.color.rgb = RGBColor.from_string(NAVY)
normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
normal.paragraph_format.line_spacing = 1.35
normal.paragraph_format.space_after = Pt(6)
for name, size, color in [("Title", 27, TEAL), ("Heading 1", 17, TEAL), ("Heading 2", 13, NAVY), ("Heading 3", 11, TEAL)]:
    st = styles[name]
    st.font.name = "Poppins"
    st._element.rPr.rFonts.set(qn("w:eastAsia"), "Poppins")
    st.font.size = Pt(size)
    st.font.bold = True
    st.font.color.rgb = RGBColor.from_string(color)
    st.paragraph_format.space_before = Pt(12)
    st.paragraph_format.space_after = Pt(5)

def p(text="", boldlead=None):
    para = doc.add_paragraph()
    if boldlead and text.startswith(boldlead):
        r = para.add_run(boldlead); r.bold = True
        para.add_run(text[len(boldlead):])
    else:
        para.add_run(text)
    return para

def h(text, level=1):
    doc.add_heading(text, level)

def step(text):
    doc.add_paragraph(text, style="List Number")

def bullet(text):
    doc.add_paragraph(text, style="List Bullet")

def picture(path, caption):
    if not path.exists():
        raise FileNotFoundError(f"Capture manquante : {path}")
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_after = Pt(2)
    para.add_run().add_picture(str(path), width=Cm(15.8))
    cap = doc.add_paragraph(caption)
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_after = Pt(8)
    for r in cap.runs:
        r.italic = True
        r.font.name = "Poppins"
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor.from_string(GREY)

def callout(text):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.cell(0,0)
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd"); shd.set(qn("w:fill"), PALE); tcpr.append(shd)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    cell.text = text
    for para in cell.paragraphs:
        para.paragraph_format.space_after = Pt(4)
        para.paragraph_format.space_before = Pt(4)
        for run in para.runs:
            run.font.name = "Poppins"; run.font.size = Pt(10)
            run.font.color.rgb = RGBColor.from_string(NAVY)

# Cover
p("MANUEL DE FORMATION INFORMATIQUE")
doc.paragraphs[-1].runs[0].bold = True
doc.paragraphs[-1].runs[0].font.color.rgb = RGBColor.from_string(TEAL)
doc.paragraphs[-1].runs[0].font.size = Pt(10)
doc.add_paragraph("Microsoft Word", "Title")
subtitle = doc.add_paragraph("Module pratique — Découvrir Word et commencer un document")
subtitle.paragraph_format.space_after = Pt(18)
for r in subtitle.runs:
    r.italic = True
    r.font.color.rgb = RGBColor.from_string(GREY)
doc.add_paragraph("Cours progressif pour débutants", style="Heading 1")
p("Ce support est conçu pour accompagner l’apprenant devant son ordinateur. Il explique les gestes à réaliser, les éléments à observer et les erreurs à éviter. Les captures originales du dépôt servent de repères visuels.")
callout("Méthode de travail : lire une étape, la réaliser sur l’ordinateur, observer le résultat, puis poursuivre. Ne vous contentez pas de regarder la capture : reproduisez les manipulations.")
doc.add_page_break()

h("MODULE 1 — Découvrir Microsoft Word", 0)
h("Leçon 1 : lancer Word depuis Windows", 1)
h("Objectifs d’apprentissage", 2)
for x in ["Reconnaître Microsoft Word et comprendre son utilité.", "Retrouver Word à partir de la recherche Windows.", "Ouvrir l’application sans confondre recherche et lancement.", "Comprendre l’écran d’accueil de Word.", "Créer un document vierge et savoir ce que signifie un document non encore enregistré."]:
    bullet(x)
h("1. Microsoft Word : à quoi sert ce logiciel ?", 1)
p("Microsoft Word est un logiciel de traitement de texte. Il permet de créer, saisir, corriger, organiser et présenter des documents écrits. On peut l’utiliser pour rédiger une lettre, un rapport, un devoir, un compte rendu, un CV ou un manuel. Word permet aussi d’insérer des tableaux et des images, de mettre en forme les titres et les paragraphes, puis d’enregistrer ou d’imprimer le document.")
p("Word est une application : c’est un programme que l’on lance pour accomplir une tâche. Le fichier que nous créons dans Word est, lui, un document. Il est important de distinguer le logiciel (Word) du travail réalisé avec ce logiciel (le document).")
h("2. Première capture : rechercher et lancer Word", 1)
picture(IMAGES[0], "Capture 1 — La recherche Windows affiche Word 2016 et des documents récents.")
p("Sur cette capture, le menu de recherche de Windows est ouvert. Le mot « word 2016 » a été saisi dans la zone de recherche située en bas de l’écran. Windows affiche Word 2016 comme meilleur résultat. La partie droite présente l’application et la commande « Ouvrir », ainsi que des documents récemment utilisés.")
h("2.1 Ouvrir Word étape par étape", 2)
for x in ["Repérez la barre des tâches, généralement située au bas de l’écran.", "Cliquez dans la zone de recherche Windows. Selon la version, elle peut afficher « Rechercher » ou « Taper ici pour rechercher ».", "Saisissez Word ou Word 2016 au clavier. Il n’est pas nécessaire de taper une phrase complète.", "Attendez que Windows affiche les résultats. Repérez le nom Word 2016 et son icône.", "Cliquez sur le résultat correspondant à l’application Word. Vous pouvez également choisir Ouvrir dans le panneau de résultat.", "Patientez pendant le démarrage. L’écran d’accueil de Word apparaît ensuite."]:
    step(x)
callout("Le résultat « Word 2016 — Application » désigne le programme à lancer. Les éléments placés sous « Documents » sont des fichiers déjà créés : les sélectionner ouvre un document existant, et non une nouvelle application.")
h("2.2 La recherche n’est pas le document", 2)
p("La zone dans laquelle vous tapez « Word » sert à demander à Windows de retrouver un programme ou un fichier. Le texte saisi n’est pas automatiquement placé dans un document Word. Pour commencer à rédiger, il faut d’abord ouvrir l’application, puis créer ou ouvrir un document.")
h("2.3 Retrouver Word plus rapidement", 2)
p("Après avoir utilisé Word, son icône peut rester visible dans la barre des tâches ou dans la liste des applications. Vous pouvez alors cliquer sur cette icône pour le lancer plus rapidement. Si Word n’est pas visible, la recherche Windows reste une méthode simple et fiable.")
h("3. Deuxième capture : comprendre l’écran d’accueil de Word", 1)
picture(IMAGES[1], "Capture 2 — L’écran de démarrage de Word : documents récents, modèles et document vierge.")
p("Lorsque Word démarre, il peut afficher un écran d’accueil avant d’ouvrir la page de rédaction. Cet écran sert à choisir ce que vous voulez faire : créer un nouveau document, reprendre un document récent ou utiliser un modèle préparé.")
h("3.1 La zone « Récent »", 2)
p("À gauche, la liste Récent présente des documents ouverts ou modifiés dernièrement. Chaque ligne affiche généralement le nom du fichier et, en dessous, son emplacement. Cette information est précieuse : elle aide à savoir si le document se trouve dans Documents, sur le Bureau, dans un autre dossier ou sur un lecteur.")
p("Pour reprendre un travail, cliquez sur le nom du document voulu. Word ouvre alors ce fichier. Avant de le modifier, vérifiez son nom et son emplacement afin de ne pas travailler par erreur sur un autre document.")
h("3.2 « Document vierge » : commencer une nouvelle page", 2)
p("La vignette Document vierge permet de créer un nouveau document sans mise en page préétablie. C’est le meilleur choix pour les premières leçons, car l’apprenant découvre progressivement les commandes et construit lui-même son document.")
for x in ["Dans l’écran d’accueil, repérez la vignette Document vierge, généralement située parmi les premiers choix.", "Cliquez une fois sur cette vignette.", "Word ouvre une nouvelle page de travail. Vous êtes maintenant prêt à saisir du texte.", "Cliquez dans la page blanche si le curseur de saisie n’y est pas déjà présent, puis commencez à taper une courte phrase."]:
    step(x)
h("3.3 Les modèles de documents", 2)
p("Les autres vignettes sont des modèles. Un modèle est un document déjà préparé avec une présentation particulière : CV, lettre, calendrier, tableau ou autre. Il peut faire gagner du temps, mais il contient parfois des éléments à remplacer. Pour apprendre les bases, choisissez d’abord Document vierge.")
h("3.4 La recherche de modèles en ligne", 2)
p("La zone « Rechercher des modèles en ligne » permet de chercher des modèles proposés par Word ou par ses services en ligne. Cette fonction peut nécessiter une connexion Internet et dépend de la version de Word, du compte et des services disponibles. Elle n’est pas nécessaire pour créer un document vierge.")
h("4. Première manipulation guidée : créer un document", 1)
p("Nous allons maintenant réaliser une première opération complète. Le but est de vérifier que Word est ouvert et que vous savez commencer un travail.")
for x in ["Lancez Word à partir de la recherche Windows, comme sur la capture 1.", "Sur l’écran d’accueil, cliquez sur Document vierge, comme sur la capture 2.", "Dans la page blanche, saisissez : « Je découvre Microsoft Word. »", "Observez le curseur vertical qui clignote : il indique l’endroit où le prochain caractère sera écrit.", "Ne fermez pas Word tout de suite. La prochaine leçon expliquera comment enregistrer ce document afin de conserver le travail."]:
    step(x)
h("5. Vocabulaire à retenir", 1)
terms = [
("Application / logiciel", "Programme utilisé pour effectuer une tâche, ici Word."),
("Document", "Fichier de travail créé ou ouvert dans Word."),
("Écran d’accueil", "Page de départ qui propose les documents récents et les choix de création."),
("Document vierge", "Nouveau document sans contenu ni modèle particulier."),
("Modèle", "Document préconçu qui sert de base à un travail."),
("Document récent", "Fichier que l’on a ouvert ou utilisé dernièrement ; il peut se trouver dans différents dossiers."),
("Curseur de saisie", "Trait vertical qui indique où le texte sera inséré.")
]
table = doc.add_table(rows=1, cols=2)
table.style = "Table Grid"
table.alignment = WD_TABLE_ALIGNMENT.CENTER
for cell, text in zip(table.rows[0].cells, ["TERME", "EXPLICATION"]):
    cell.text = text
    tcpr=cell._tc.get_or_add_tcPr(); shd=OxmlElement("w:shd"); shd.set(qn("w:fill"),TEAL);tcpr.append(shd)
    for r in cell.paragraphs[0].runs:
        r.bold=True;r.font.color.rgb=RGBColor(255,255,255);r.font.name="Poppins";r.font.size=Pt(9)
for i,(term,desc) in enumerate(terms):
    cells=table.add_row().cells
    cells[0].text=term;cells[1].text=desc
    for cell in cells:
        cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
        for para in cell.paragraphs:
            para.paragraph_format.space_after=Pt(3)
            for r in para.runs:
                r.font.name="Poppins";r.font.size=Pt(9.5)
    if i%2==0:
        for cell in cells:
            tcpr=cell._tc.get_or_add_tcPr();shd=OxmlElement("w:shd");shd.set(qn("w:fill"),LIGHT);tcpr.append(shd)
h("6. Difficultés fréquentes et solutions", 1)
bullet("Word ne s’affiche pas dans les résultats : vérifiez l’orthographe, essayez simplement « Word » et attendez les résultats.")
bullet("Vous avez ouvert un document récent au lieu d’un document vierge : revenez à l’écran d’accueil ou utilisez Fichier > Nouveau, selon votre version.")
bullet("Vous ne savez pas si le document est nouveau : vérifiez son titre et son contenu. Un document vierge commence sans texte.")
bullet("Vous avez tapé dans la recherche Windows : cliquez d’abord sur l’application Word, puis sur Document vierge avant de saisir votre texte.")
bullet("Vous voulez reprendre un ancien travail : choisissez son nom dans Récent et vérifiez son emplacement.")
h("7. Exercice pratique en autonomie", 1)
p("Réalisez les actions suivantes sans vous faire guider immédiatement. Si vous bloquez, relisez la partie correspondante.")
for x in ["Ouvrir Word à partir de la recherche Windows.", "Identifier le résultat qui correspond à l’application.", "Observer la liste des documents récents sans en ouvrir un au hasard.", "Créer un Document vierge.", "Saisir deux phrases sur votre objectif de formation.", "Repérer le curseur de saisie et expliquer son rôle à un camarade."]:
    step(x)
h("8. Questions de vérification", 1)
for x in ["À quoi sert Microsoft Word ?", "Quelle différence existe entre Word et un document Word ?", "Comment lancer Word depuis Windows ?", "À quoi sert la liste Récent ?", "Que permet la vignette Document vierge ?", "Qu’est-ce qu’un modèle ?", "Pourquoi faut-il vérifier le nom et l’emplacement d’un document récent ?"]:
    bullet("☐ " + x)
callout("À retenir : pour commencer un nouveau travail, ouvrez Word, choisissez Document vierge, puis saisissez votre texte. La prochaine leçon portera sur la découverte de l’interface de rédaction et l’enregistrement du document.")

# Footer page numbering
footer = sec.footer.paragraphs[0]
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = footer.add_run("Formation Microsoft Word  •  ")
run.font.name = "Poppins"; run.font.size = Pt(9); run.font.color.rgb = RGBColor.from_string(GREY)
fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE"); footer._p.append(fld)

doc.core_properties.title = "Formation Microsoft Word — Découvrir Word et commencer un document"
doc.core_properties.subject = "Module pédagogique pratique Microsoft Word pour débutants"
doc.core_properties.author = "Manuel de formation informatique"
doc.save(OUT)
print(f"Document Word autonome généré : {OUT}")
