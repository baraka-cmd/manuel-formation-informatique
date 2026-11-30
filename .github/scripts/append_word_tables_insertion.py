from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[2]
FILE = ROOT / "document-word" / "Formation-Microsoft-Word.docx"
doc = Document(FILE)
TEAL, NAVY, PALE, LIGHT, GREY = "0F766E", "0F172A", "E6F4F1", "F1F5F9", "64748B"

def h(text, level=1):
    doc.add_heading(text, level=level)

def p(text):
    return doc.add_paragraph(text)

def step(text):
    doc.add_paragraph(text, style="List Number")

def bullet(text):
    doc.add_paragraph(text, style="List Bullet")

def pic(filename, caption):
    path = ROOT / "word" / filename
    if not path.exists():
        raise FileNotFoundError(f"Capture absente : {path}")
    q = doc.add_paragraph()
    q.alignment = WD_ALIGN_PARAGRAPH.CENTER
    q.paragraph_format.space_after = Pt(2)
    q.add_run().add_picture(str(path), width=Cm(16))
    q = doc.add_paragraph(caption)
    q.alignment = WD_ALIGN_PARAGRAPH.CENTER
    q.paragraph_format.space_after = Pt(8)
    for r in q.runs:
        r.italic = True
        r.font.name = "Poppins"
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor.from_string(GREY)

def make_table(headers, rows, widths=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = 1
    for cell, value in zip(t.rows[0].cells, headers):
        cell.text = value
        sh = OxmlElement("w:shd")
        sh.set(qn("w:fill"), TEAL)
        cell._tc.get_or_add_tcPr().append(sh)
        for r in cell.paragraphs[0].runs:
            r.bold = True
            r.font.name = "Poppins"
            r.font.size = Pt(8.5)
            r.font.color.rgb = RGBColor(255,255,255)
    for i, row in enumerate(rows):
        cells = t.add_row().cells
        for cell, value in zip(cells, row):
            cell.text = value
            cell.vertical_alignment = 1
            for para in cell.paragraphs:
                para.paragraph_format.space_after = Pt(3)
                for r in para.runs:
                    r.font.name = "Poppins"
                    r.font.size = Pt(8.7)
        if i % 2 == 0:
            for cell in cells:
                sh = OxmlElement("w:shd")
                sh.set(qn("w:fill"), LIGHT)
                cell._tc.get_or_add_tcPr().append(sh)
    return t

doc.add_page_break()
h("MODULE 4 — L’onglet Insertion : créer et organiser un tableau", 0)
p("Un tableau est un moyen de présenter des informations en lignes et en colonnes. Il facilite la comparaison, le classement et la lecture de données. Dans Word, un tableau n’est pas une simple image : ses cellules peuvent recevoir du texte, des nombres, des dates et d’autres éléments. On peut ensuite modifier sa structure et sa présentation.")

h("Leçon 8 : comprendre le tableau avant de le créer", 1)
h("1. Les éléments fondamentaux d’un tableau", 2)
p("Un tableau est composé de lignes horizontales et de colonnes verticales. Leur intersection forme une cellule. C’est dans une cellule que l’on saisit une information. La première ligne est souvent utilisée pour les en-têtes, c’est-à-dire les titres qui expliquent le contenu de chaque colonne.")
make_table(["Élément", "Définition simple", "Exemple dans un tableau de classe"], [
("Tableau", "Ensemble organisé de cellules.", "Liste des élèves."),
("Ligne", "Ensemble de cellules disposées horizontalement.", "Une ligne correspond à un élève."),
("Colonne", "Ensemble de cellules disposées verticalement.", "La colonne Nom contient les noms."),
("Cellule", "Case à l’intersection d’une ligne et d’une colonne.", "La cellule contient « Aline »."),
("En-tête", "Ligne ou cellule qui indique la nature des données.", "N° ; Nom ; Sexe ; Observation."),
("Bordure", "Trait qui délimite une cellule ou une partie du tableau.", "Traits séparant les informations.")
])
p("Exemple : pour une liste de présence, on peut créer quatre colonnes : N°, Nom et prénom, Date, Présence. Chaque élève occupe une ligne. Les en-têtes permettent au lecteur de comprendre immédiatement ce que représente chaque colonne.")

h("2. Repérer la commande Tableau dans Insertion", 2)
pic("8.png", "Capture 8 — L’onglet Insertion et le bouton Tableau, dans le groupe Tableaux.")
p("Sur la capture 8, l’onglet Insertion est sélectionné dans le ruban. Le bouton Tableau se trouve dans le groupe Tableaux, à gauche. Il est accompagné d’une petite flèche : celle-ci ouvre les différentes méthodes de création.")
p("L’onglet Insertion sert à ajouter au document des éléments qui ne sont pas seulement du texte courant : tableaux, images, formes, liens, commentaires, en-têtes, numéros de page, équations et symboles. Pour notre leçon, nous nous concentrons sur Tableau.")
h("Créer un tableau : quatre méthodes principales", 1)
h("Méthode 1 — Choisir le tableau dans la grille", 2)
pic("9.png", "Capture 9 — La grille de création : Word indique ici Tableau 7 × 8, soit 7 colonnes et 8 lignes.")
p("Lorsque vous cliquez sur Insertion > Tableau, Word affiche une grille de petits carrés. Chaque carré représente une cellule potentielle. En déplaçant la souris sur la grille, la zone se colore et Word affiche les dimensions sélectionnées.")
for x in ["Placez le curseur à l’endroit du document où le tableau doit apparaître.", "Cliquez sur Insertion, puis sur Tableau.", "Déplacez doucement la souris dans la grille : comptez les colonnes de gauche à droite et les lignes de haut en bas.", "Lisez l’indication au-dessus de la grille. Dans la capture 9, elle affiche Tableau 7 × 8 : cela signifie 7 colonnes et 8 lignes.", "Lorsque les dimensions conviennent, cliquez sur la dernière cellule de la zone colorée.", "Word insère le tableau à l’emplacement du curseur."]:
    step(x)
p("Cette méthode est rapide pour les tableaux de taille modeste. Il faut compter avec attention : le premier nombre correspond aux colonnes, le second aux lignes. Une erreur de comptage peut créer un tableau trop grand ou trop petit.")
h("Méthode 2 — Saisir les dimensions dans la fenêtre", 2)
pic("10.PNG", "Capture 10 — La boîte de dialogue permet de préciser le nombre de colonnes et de lignes.")
p("La commande Insérer un tableau ouvre une boîte de dialogue. Cette méthode est plus précise lorsque vous connaissez déjà la structure nécessaire ou lorsque le tableau doit contenir beaucoup de lignes.")
make_table(["Champ ou option visible", "Signification et effet"], [
("Nombre de colonnes", "Indique combien de colonnes verticales le tableau doit comporter. La capture montre 6."),
("Nombre de lignes", "Indique combien de lignes horizontales sont créées. La capture montre 30."),
("Largeur de colonne fixe", "Conserve une largeur définie pour les colonnes. Le réglage Auto laisse Word répartir la largeur initiale disponible."),
("Ajuster au contenu", "Word adapte la largeur des colonnes selon le contenu saisi. Une colonne peut donc devenir plus large si un mot ou une valeur l’exige."),
("Ajuster à la fenêtre", "Répartit le tableau pour utiliser la largeur disponible entre les marges du document."),
("Mémoriser les dimensions", "Demande à Word de réutiliser ces paramètres pour les prochains tableaux, selon les options de la version.")
])
for x in ["Cliquez dans le document à l’endroit souhaité.", "Ouvrez Insertion > Tableau > Insérer un tableau.", "Dans Nombre de colonnes, entrez le nombre de colonnes souhaité.", "Dans Nombre de lignes, entrez le nombre de lignes souhaité.", "Choisissez le comportement d’ajustement adapté au travail.", "Vérifiez les valeurs avant de cliquer sur OK.", "Word crée le tableau avec les dimensions indiquées."]:
    step(x)
p("Exemple pédagogique : un tableau d’inventaire avec 5 colonnes et 20 lignes. Saisissez 5 dans Nombre de colonnes et 20 dans Nombre de lignes. Vous obtenez 5 colonnes pour les rubriques et 20 lignes disponibles pour les articles. Si vous comptez aussi la ligne des titres, elle fait partie du nombre total de lignes.")
h("Méthode 3 — Dessiner un tableau", 2)
p("Dans le menu Tableau, la commande Dessiner un tableau permet de tracer la structure à la main. Elle est utile lorsqu’on veut des cellules de tailles différentes, des subdivisions particulières ou une organisation qui ne correspond pas à une grille régulière.")
for x in ["Choisissez Insertion > Tableau > Dessiner un tableau.", "Le pointeur prend la forme d’un outil de dessin.", "Tracez d’abord le contour extérieur du tableau en faisant glisser la souris.", "Tracez ensuite les séparations verticales pour créer les colonnes.", "Tracez les séparations horizontales pour créer les lignes.", "Pour ajouter une subdivision, tracez une ligne à l’intérieur de la cellule concernée.", "Terminez le dessin, puis utilisez les outils de tableau pour ajuster les dimensions."]:
    step(x)
p("Attention : le dessin demande plus de précision avec la souris. Si les traits ne sont pas droits ou si une cellule est mal divisée, utilisez les commandes de disposition pour corriger la structure. Pour un tableau classique de présence ou de notes, la grille ou la boîte de dialogue est généralement plus simple.")
h("Méthode 4 — Convertir un texte en tableau", 2)
p("Il est possible de préparer des données sous forme de texte, puis de les convertir en tableau. Cette méthode est intéressante lorsque les informations sont déjà saisies dans le document. Les éléments doivent être séparés de façon régulière : par des tabulations, des virgules ou un autre séparateur choisi lors de la conversion.")
p("Exemple de texte préparé avec des tabulations entre les rubriques :")
q = doc.add_paragraph()
q.paragraph_format.left_indent = Cm(0.7)
q.add_run("N°\tNom\tClasse\n1\tAline\t3e\n2\tDavid\t4e")
p("Pour convertir ce texte, sélectionnez uniquement les lignes préparées, puis choisissez Insertion > Tableau > Convertir le texte en tableau. Dans la fenêtre, vérifiez le nombre de colonnes et le séparateur utilisé. Cliquez sur OK. Word répartit les éléments dans les cellules.")
callout = doc.add_paragraph()
callout.paragraph_format.left_indent = Cm(0.5)
callout.paragraph_format.right_indent = Cm(0.5)
sh = OxmlElement("w:shd"); sh.set(qn("w:fill"), PALE); callout._p.get_or_add_pPr().append(sh)
r = callout.add_run("Le séparateur doit être cohérent. Si une ligne contient un séparateur supplémentaire ou manquant, les données risquent de se retrouver dans la mauvaise colonne. Relisez chaque ligne après la conversion.")
r.bold = True
r.font.color.rgb = RGBColor.from_string(TEAL)
h("Autres possibilités du menu Tableau", 2)
make_table(["Commande du menu", "À quoi elle sert"], [
("Feuille de calcul Excel", "Insère un objet de type feuille Excel dans le document. On peut y utiliser les cellules et certains calculs d’Excel. Cette option est différente d’un tableau Word ordinaire."),
("Tableaux rapides", "Propose des modèles de tableaux déjà mis en forme, par exemple des calendriers ou des structures prédéfinies. Le contenu du modèle doit être adapté à votre besoin."),
("Insérer un tableau", "Ouvre la boîte de dialogue de dimensions précises."),
("Dessiner un tableau", "Permet de tracer manuellement le tableau et ses subdivisions.")
])
h("Leçon 9 : écrire et se déplacer dans les cellules", 1)
pic("11.PNG", "Capture 11 — Tableau de liste avec en-têtes : N°, NOM ET POST - NOM, SEXE, %, OBSERVATION.")
p("La capture 11 présente un tableau déjà créé. La première ligne contient les en-têtes : N°, NOM ET POST - NOM, SEXE, % et OBSERVATION. Les lignes suivantes sont réservées aux données. On remarque également les outils contextuels Création et Disposition : ils apparaissent lorsque le curseur se trouve dans le tableau.")
h("1. Entrer du texte dans une cellule", 2)
for x in ["Cliquez à l’intérieur de la cellule dans laquelle vous souhaitez écrire.", "Vérifiez que le curseur vertical clignote dans cette cellule.", "Saisissez le texte ou le nombre.", "Pour passer à la cellule suivante, appuyez sur la touche Tabulation (Tab).", "Continuez à remplir les cellules dans l’ordre prévu.", "Pour revenir à une cellule précédente, utilisez les flèches du clavier ou cliquez directement dans la cellule."]:
    step(x)
p("Le texte d’une cellule peut occuper plusieurs lignes. Word augmente généralement la hauteur de la ligne pour afficher le contenu. Si la colonne est étroite, un mot long peut se répartir sur plusieurs lignes : il faudra alors ajuster la largeur ou la présentation.")
h("2. Les touches utiles dans un tableau", 2)
make_table(["Touche ou geste", "Résultat habituel dans un tableau Word", "À retenir"], [
("Tab", "Passe à la cellule suivante. Depuis la dernière cellule de la dernière ligne, Tab crée généralement une nouvelle ligne.","Tab ne sert pas seulement à insérer une tabulation dans une cellule : dans un tableau, il permet de naviguer."),
("Maj + Tab", "Revient à la cellule précédente.","Pratique pour corriger une cellule déjà remplie."),
("Flèches du clavier", "Déplacent le point d’insertion ou permettent de se déplacer dans le texte et les cellules selon sa position.","Si le curseur est au milieu d’un texte, les flèches déplacent d’abord le curseur dans ce texte."),
("Entrée", "Crée un nouveau paragraphe à l’intérieur de la cellule.","Pour aller à la cellule suivante, préférez Tab."),
("Ctrl + Z", "Annule la dernière action lorsque Word peut l’annuler.","Utilisez-le immédiatement si une manipulation inattendue se produit.")
])
h("3. Modifier le contenu d’une cellule", 2)
p("Pour corriger un mot, cliquez dans la cellule et placez le curseur à l’endroit du texte à modifier. Utilisez Retour arrière (Backspace) pour effacer le caractère situé avant le curseur, ou Suppr (Delete) pour effacer le caractère situé après lui. Pour remplacer toute la cellule, sélectionnez son contenu puis saisissez la nouvelle information. Veillez à ne pas supprimer la cellule entière lorsque vous souhaitez seulement corriger son texte.")
h("Leçon 10 : arranger et mettre en forme le tableau", 1)
h("1. Les outils contextuels : Création et Disposition", 2)
p("Lorsque le curseur est placé dans un tableau, Word affiche un ensemble d’onglets supplémentaires appelés Outils de tableau. Selon la version de Word, ils comprennent notamment Création et Disposition. Ces onglets ne sont pas toujours visibles : ils apparaissent lorsque Word reconnaît que vous travaillez dans un tableau.")
p("Sur la capture 11, l’onglet Création est actif. À gauche, on voit les options de style du tableau : ligne d’en-tête, première colonne, ligne Total, dernière colonne, lignes à bandes et colonnes à bandes. Au centre se trouve une galerie de styles. À droite, les commandes de bordures et de trame permettent de personnaliser l’apparence.")
h("2. L’onglet Création : améliorer l’apparence", 2)
make_table(["Option visible sur la capture", "Effet", "Conseil d’utilisation"], [
("Ligne d’en-tête", "Met en évidence la première ligne comme ligne de titres dans le style choisi.","À activer pour un tableau avec des rubriques clairement définies."),
("Première colonne", "Applique un traitement particulier à la première colonne.","Utile si cette colonne contient des numéros, catégories ou repères."),
("Ligne Total", "Met en évidence une ligne de total, lorsque le tableau en possède une.","Ne l’activez que si une ligne de synthèse existe."),
("Dernière colonne", "Applique un style distinct à la dernière colonne.","Peut mettre en valeur un résultat ou une observation finale."),
("Lignes à bandes", "Alterner l’apparence de lignes successives pour faciliter la lecture.","Très utile pour les tableaux longs : l’œil suit plus facilement chaque ligne."),
("Colonnes à bandes", "Alterner l’apparence des colonnes.","À utiliser seulement si cela améliore réellement la lecture."),
("Galerie Styles de tableau", "Applique rapidement une combinaison de couleurs, bordures et effets.","Choisir un style sobre, contrasté et adapté à l’impression."),
("Trame de fond", "Colorer la cellule ou les cellules sélectionnées.","Une couleur légère pour les en-têtes suffit souvent."),
("Style, épaisseur et couleur de bordure", "Définir le type de trait, son épaisseur et sa couleur.","Rendre les bordures visibles sans les rendre trop lourdes."),
("Bordures", "Choisir les côtés où appliquer ou retirer les traits.","Sélectionner la zone concernée avant de modifier ses bordures.")
])
h("3. Sélectionner une cellule, une ligne, une colonne ou le tableau", 2)
p("Avant de modifier une partie du tableau, il faut sélectionner la bonne zone. Placez le pointeur près du bord de la cellule ou utilisez les commandes de sélection proposées dans Disposition. La sélection est importante : une couleur ou une suppression peut agir sur la cellule, toute la ligne, toute la colonne ou le tableau complet selon ce qui est sélectionné.")
for x in ["Sélectionner une cellule : cliquez dans la cellule, puis utilisez le menu de sélection si vous devez sélectionner la cellule entière.", "Sélectionner une ligne : placez le pointeur à gauche de la ligne ou utilisez Disposition > Sélectionner > Ligne, selon la version.", "Sélectionner une colonne : placez le pointeur au-dessus de la colonne ou utilisez Disposition > Sélectionner > Colonne.", "Sélectionner le tableau entier : utilisez la poignée de déplacement située près du coin supérieur gauche du tableau ou la commande Sélectionner le tableau."]:
    step(x)
h("4. Ajouter une ligne", 2)
p("Pour ajouter une ligne à un tableau existant, placez le curseur dans une cellule proche de l’endroit où la nouvelle ligne doit apparaître. Ouvrez Outils de tableau > Disposition. Dans le groupe Lignes et colonnes, choisissez Insérer au-dessus ou Insérer en dessous. Word crée une ligne entière, avec une cellule pour chaque colonne.")
for x in ["Cliquez dans une cellule de la ligne de référence.", "Ouvrez l’onglet contextuel Disposition.", "Choisissez Insérer au-dessus pour ajouter une ligne avant la ligne actuelle, ou Insérer en dessous pour l’ajouter après.", "Saisissez les nouvelles informations dans les cellules de la ligne créée."]:
    step(x)
p("Autre méthode : placez le curseur dans la dernière cellule du tableau et appuyez sur Tab. Word ajoute généralement une nouvelle ligne à la fin. Cette méthode est rapide pour continuer une liste.")
h("5. Ajouter une colonne", 2)
p("Pour ajouter une colonne, placez le curseur dans une cellule de la colonne voisine de l’emplacement voulu. Dans Disposition, choisissez Insérer à gauche ou Insérer à droite. La nouvelle colonne s’étend sur les lignes du tableau.")
for x in ["Cliquez dans une cellule de la colonne voisine.", "Ouvrez Outils de tableau > Disposition.", "Cliquez sur Insérer à gauche ou Insérer à droite.", "Ajoutez un en-tête à la nouvelle colonne, puis remplissez ses cellules."]:
    step(x)
h("6. Supprimer une ligne, une colonne ou une cellule", 2)
p("La suppression doit être effectuée avec prudence. Effacer le texte avec Backspace ou Suppr ne supprime pas nécessairement la structure du tableau. Pour retirer une ligne ou une colonne entière, utilisez les commandes de suppression de l’onglet Disposition.")
make_table(["Ce que l’on veut supprimer", "Manipulation"], [
("Une ligne entière", "Sélectionnez la ligne ou placez le curseur dedans, puis Disposition > Supprimer > Supprimer les lignes."),
("Une colonne entière", "Sélectionnez la colonne ou placez le curseur dedans, puis Disposition > Supprimer > Supprimer les colonnes."),
("Une cellule", "Sélectionnez la cellule et choisissez Supprimer les cellules. Word demande comment réorganiser les cellules restantes : décaler vers la gauche ou vers le haut, ou supprimer la ligne/colonne selon les options proposées."),
("Le tableau entier", "Utilisez la commande Supprimer le tableau dans Disposition, après avoir vérifié que c’est bien le tableau voulu.")
])
callout = doc.add_paragraph()
callout.paragraph_format.left_indent = Cm(0.5)
callout.paragraph_format.right_indent = Cm(0.5)
sh = OxmlElement("w:shd"); sh.set(qn("w:fill"), PALE); callout._p.get_or_add_pPr().append(sh)
r = callout.add_run("Attention : supprimer une ligne ou une colonne retire aussi les informations qu’elle contient. Avant de confirmer, vérifiez la sélection et, si le contenu est important, enregistrez le document ou utilisez Ctrl + Z en cas d’erreur.")
r.bold = True
r.font.color.rgb = RGBColor.from_string(TEAL)
h("7. Ajuster la largeur des colonnes et la hauteur des lignes", 2)
p("Les colonnes n’ont pas besoin d’avoir toutes la même largeur. Dans un tableau de présence, la colonne N° peut être étroite, la colonne Nom plus large et la colonne Observation encore plus large. Pour modifier une largeur, placez le pointeur sur la limite entre deux colonnes : lorsqu’il devient une double flèche, faites glisser la bordure.")
p("On peut aussi utiliser Disposition pour définir des dimensions précises, répartir uniformément les colonnes ou les lignes, et ajuster le tableau à son contenu ou à la largeur de la fenêtre. Ces options sont particulièrement utiles pour obtenir un tableau équilibré et éviter que le texte soit coupé.")
h("8. Fusionner et fractionner des cellules", 2)
p("Fusionner consiste à réunir plusieurs cellules voisines en une seule. Cette opération peut servir à créer un titre commun au-dessus de plusieurs colonnes. Sélectionnez les cellules concernées, puis Disposition > Fusionner les cellules.")
p("Fractionner consiste à diviser une cellule en plusieurs cellules. Sélectionnez la cellule, puis Disposition > Fractionner les cellules. Indiquez le nombre de colonnes ou de lignes à créer. Cette fonction est utile pour une structure plus complexe, mais elle doit rester simple pour ne pas rendre le tableau difficile à lire.")
h("9. Aligner le texte dans les cellules", 2)
p("Le texte d’une cellule peut être aligné horizontalement à gauche, au centre ou à droite, et verticalement en haut, au milieu ou en bas. Dans l’onglet Disposition, le groupe Alignement propose plusieurs icônes. Pour une ligne d’en-tête, le centrage horizontal et vertical peut être approprié. Pour des observations longues, l’alignement à gauche est souvent plus confortable.")
h("10. Répéter la ligne d’en-tête sur plusieurs pages", 2)
p("Lorsqu’un tableau s’étend sur plusieurs pages, il est utile que la ligne des titres soit répétée en haut de chaque page. Sélectionnez la ligne d’en-tête, puis utilisez la commande Répéter les lignes d’en-tête dans Disposition, selon la version de Word. Cela aide le lecteur à comprendre les colonnes sans revenir à la première page.")
h("11. Conseils de présentation professionnelle", 2)
for x in [
"Choisissez des en-têtes courts, précis et compréhensibles.",
"Utilisez une police lisible et une taille cohérente dans toutes les cellules.",
"Évitez de colorer chaque cellule différemment : une couleur d’en-tête et, éventuellement, des lignes à bandes suffisent.",
"Adaptez la largeur des colonnes à la nature des données : N° étroit, Nom large, Observation suffisamment large.",
"Alignez les nombres de manière cohérente et le texte long à gauche.",
"Ne multipliez pas les bordures épaisses; elles peuvent rendre le tableau visuellement lourd.",
"Vérifiez que le tableau reste lisible à l’impression et qu’aucune information ne déborde des marges."
]:
    bullet(x)
h("Atelier pratique : créer une liste de participants", 1)
p("Nous allons reproduire le principe du tableau de la capture 11. L’exercice permet de mobiliser les quatre méthodes de création, la saisie, les modifications de structure et la mise en forme.")
for x in [
"Dans un document vierge, écrivez le titre « Liste des participants » puis placez le curseur sur la ligne suivante.",
"Choisissez Insertion > Tableau et créez un tableau de 5 colonnes et 8 lignes, par la grille ou la boîte de dialogue.",
"Dans la première ligne, saisissez les en-têtes : N° ; NOM ET POST-NOM ; SEXE ; % ; OBSERVATION.",
"Remplissez deux ou trois lignes avec des données d’exercice fictives. Utilisez Tab pour passer de cellule en cellule.",
"Ajoutez une ligne sous la dernière ligne remplie. Insérez ensuite une colonne à droite pour « Signature ».",
"Supprimez la colonne ajoutée si elle n’est finalement pas nécessaire, en utilisant Disposition > Supprimer les colonnes.",
"Appliquez un style sobre dans Création. Activez Ligne d’en-tête et, si cela améliore la lecture, Lignes à bandes.",
"Ajustez les largeurs : N° étroit, NOM ET POST-NOM large, OBSERVATION suffisamment large.",
"Centrez les en-têtes, puis vérifiez l’alignement des données.",
"Enregistrez le document et observez le résultat sans sélection active."
]:
    step(x)
h("Exercice de comparaison : quelle méthode choisir ?", 1)
make_table(["Situation", "Méthode conseillée", "Pourquoi"], [
("Petit tableau simple, dimensions visibles", "Grille de sélection", "Rapide et visuelle."),
("Tableau de nombreuses lignes/colonnes", "Boîte Insérer un tableau", "Dimensions exactes et contrôlées."),
("Cellules de formes ou tailles particulières", "Dessiner un tableau", "Permet une structure personnalisée."),
("Données déjà rédigées et séparées", "Convertir le texte en tableau", "Évite de recopier chaque élément.")
])
h("Vérification des acquis", 1)
for x in [
"Quelle différence existe entre une ligne et une colonne ?",
"Que représente une cellule ?",
"Dans la grille de la capture 9, que signifie Tableau 7 × 8 ?",
"Quand est-il préférable d’utiliser la boîte de dialogue de la capture 10 ?",
"Comment insérer une ligne au-dessus de la ligne actuelle ?",
"Comment ajouter une colonne à droite ?",
"Quelle commande supprime une colonne sans effacer seulement son texte ?",
"À quoi servent les onglets contextuels Création et Disposition ?",
"Quelle touche permet de passer à la cellule suivante ?",
"Pourquoi faut-il vérifier la sélection avant de supprimer une ligne ?"
]:
    bullet("☐ " + x)
h("À retenir", 1)
p("Pour créer un tableau dans Word, ouvrez Insertion > Tableau et choisissez la méthode adaptée. Saisissez les informations cellule par cellule, utilisez Tab pour avancer, puis les outils de tableau pour ajouter, supprimer, ajuster, fusionner ou mettre en forme les cellules. Un tableau professionnel doit être clair, régulier et facile à lire.")
doc.save(FILE)
print("Leçon Insertion et tableaux ajoutée au document Word.")
