from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[2]
DOCX = ROOT / "document-word" / "Introduction-generale-informatique.docx"
IMAGES = [ROOT/"windows"/"1.PNG", ROOT/"windows"/"2.png", ROOT/"windows"/"3.png"]
TEAL="0F766E"; NAVY="0F172A"; PALE="E6F4F1"; LIGHT="F1F5F9"; ORANGE="FFF4E5"

doc=Document(DOCX)
doc.add_page_break()
p=doc.add_paragraph()
p.alignment=WD_ALIGN_PARAGRAPH.LEFT
r=p.add_run("MODULE 1  |  WINDOWS"); r.bold=True; r.font.name="Poppins"; r.font.size=Pt(10); r.font.color.rgb=RGBColor.from_string(TEAL)
doc.add_heading("Chapitre 1 — Premiers pas dans Windows",0)
p=doc.add_paragraph("Démarrer l’ordinateur, découvrir le Bureau et utiliser le menu contextuel")
p.alignment=WD_ALIGN_PARAGRAPH.LEFT
for r in p.runs:
    r.italic=True; r.font.name="Poppins"; r.font.size=Pt(12); r.font.color.rgb=RGBColor.from_string("64748B")

def para(text, boldlead=None):
    p=doc.add_paragraph()
    if boldlead and text.startswith(boldlead):
        p.add_run(boldlead).bold=True; p.add_run(text[len(boldlead):])
    else: p.add_run(text)
    return p
def heading(text,level=1): doc.add_heading(text,level)
def bullet(text): doc.add_paragraph(text,style="List Bullet")
def numbered(text): doc.add_paragraph(text,style="List Number")
def caption(text):
    p=doc.add_paragraph(text); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after=Pt(8)
    for r in p.runs:
        r.italic=True; r.font.name="Poppins"; r.font.size=Pt(9); r.font.color.rgb=RGBColor.from_string("64748B")
def callout(title,text,fill=PALE):
    t=doc.add_table(rows=1,cols=1); t.alignment=WD_TABLE_ALIGNMENT.CENTER
    c=t.cell(0,0); c.text=""
    pr=c._tc.get_or_add_tcPr(); sh=OxmlElement("w:shd"); sh.set(qn("w:fill"),fill); pr.append(sh)
    p=c.paragraphs[0]; p.paragraph_format.space_after=Pt(3)
    r=p.add_run(title+" — "); r.bold=True; r.font.color.rgb=RGBColor.from_string(TEAL)
    p.add_run(text)
    doc.add_paragraph().paragraph_format.space_after=Pt(1)
def add_image(index, text, width=15.5):
    path=IMAGES[index]
    if not path.exists(): raise FileNotFoundError(f"Capture manquante : {path}")
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(path),width=Cm(width))
    caption(text)

heading("Objectifs du chapitre",1)
para("À la fin de cette leçon, l’apprenant sera capable de démarrer son ordinateur sans précipitation, de se connecter si un compte le demande, d’arrêter ou de redémarrer Windows correctement, de reconnaître les éléments du Bureau et d’utiliser le clic droit pour organiser cet espace.")
heading("1. Allumer, arrêter et redémarrer l’ordinateur",1)
para("Avant d’utiliser Windows, l’ordinateur doit être mis en marche. Il faut distinguer le bouton d’alimentation de l’ordinateur et les commandes d’arrêt proposées par Windows.")
add_image(0,"Capture 1 — Repérer les éléments et les commandes de démarrage/arrêt présentés dans le dépôt.")
heading("1.1 Démarrer l’ordinateur",2)
for s in [
"Vérifiez que l’ordinateur est correctement branché et que la prise ou la multiprise est alimentée. Sur un ordinateur portable, vérifiez également que la batterie n’est pas complètement déchargée.",
"Repérez le bouton d’alimentation (Power). Il porte souvent le symbole universel : un cercle ouvert en haut traversé par un trait vertical. Sur un ordinateur de bureau, il se trouve généralement sur le boîtier ; sur un portable, il peut être près du clavier ou sur un côté.",
"Appuyez une seule fois, brièvement, sur ce bouton. N’appuyez pas longtemps sans raison : un appui prolongé peut forcer l’arrêt.",
"Patientez pendant le démarrage. L’écran peut afficher le logo du fabricant puis celui de Windows. Cette phase permet à l’ordinateur de charger le système et les composants nécessaires.",
"Si un écran de connexion apparaît, choisissez votre compte, saisissez le mot de passe ou le code PIN si demandé, puis validez. Gardez ces informations confidentielles."
]: numbered(s)
callout("À retenir","Allumer l’ordinateur ne signifie pas encore être prêt à travailler. Attendez que Windows ait terminé son chargement et que le Bureau ou l’écran d’accueil soit disponible.")
heading("1.2 Arrêter Windows correctement",2)
para("Lorsque vous avez terminé, fermez ou enregistrez vos travaux, puis demandez à Windows de s’arrêter. Cette méthode permet au système de fermer les applications et de terminer les opérations en cours.")
for s in [
"Enregistrez les documents ouverts. Si un programme demande si vous voulez sauvegarder les modifications, choisissez la réponse adaptée.",
"Cliquez sur le bouton Démarrer de la barre des tâches (le logo Windows).",
"Dans le menu Démarrer, repérez le bouton Marche/Arrêt (symbole d’alimentation). Selon la version de Windows, il peut se trouver en bas du menu ou à proximité de votre profil.",
"Cliquez sur Marche/Arrêt, puis choisissez Arrêter.",
"Attendez que l’écran s’éteigne et que l’ordinateur cesse son activité avant de couper une multiprise ou de débrancher le câble."
]: numbered(s)
callout("Erreur à éviter","Ne coupez pas directement l’électricité et n’utilisez pas l’appui prolongé sur le bouton comme méthode habituelle. Un arrêt forcé peut entraîner la perte de travaux non enregistrés ou des problèmes de fichiers.",ORANGE)
heading("1.3 Redémarrer Windows",2)
para("Le redémarrage arrête puis relance automatiquement Windows. Il est utile après certaines installations, mises à jour ou lorsqu’un problème simple doit être résolu.")
for s in [
"Enregistrez votre travail et fermez les applications qui le demandent.",
"Ouvrez Démarrer, puis Marche/Arrêt.",
"Choisissez Redémarrer et attendez que Windows se ferme puis se relance.",
"Reconnectez-vous si l’écran de connexion apparaît."
]: numbered(s)
para("Attention : Arrêter et Redémarrer ne sont pas la même commande. Avec Arrêter, l’ordinateur reste éteint. Avec Redémarrer, il se remet en marche automatiquement.")
heading("2. Découvrir le Bureau Windows",1)
para("Après le démarrage et, si nécessaire, la connexion au compte, Windows affiche généralement le Bureau. Le Bureau est l’espace de travail principal : il ressemble à une table sur laquelle on place des raccourcis et des fichiers que l’on souhaite retrouver facilement.")
add_image(1,"Capture 2 — Vue du Bureau Windows à observer avant de manipuler ses éléments.")
heading("2.1 Les éléments que l’on rencontre sur le Bureau",2)
for s in [
"Le fond d’écran : image ou couleur qui occupe l’arrière-plan. Il sert surtout à personnaliser l’apparence.",
"Les icônes : petits symboles représentant un fichier, un dossier, une application ou un raccourci. Une icône aide à reconnaître un élément ; son nom précise généralement ce qu’il contient ou ce qu’il ouvre.",
"La Corbeille : emplacement où sont placés temporairement de nombreux fichiers supprimés. Elle permet souvent de les restaurer avant sa vidange. Les fichiers supprimés d’une clé USB ou par certaines commandes peuvent ne pas y passer.",
"Le bouton Démarrer : ouvre le menu permettant d’accéder aux applications, aux paramètres, à la recherche et aux commandes d’alimentation.",
"La barre des tâches : bande située généralement en bas de l’écran. Elle contient le bouton Démarrer, la recherche selon la configuration, les applications épinglées ou ouvertes et la zone de notification.",
"La zone de notification : partie de la barre des tâches qui présente notamment l’état du réseau, le volume sonore, la batterie sur un portable, la langue du clavier, l’heure et la date.",
"Le pointeur de la souris : flèche que l’on déplace à l’écran. Il indique où l’action de la souris sera effectuée."
]: bullet(s)
heading("2.2 Les gestes essentiels de la souris",2)
para("La souris permet de communiquer avec Windows. Déplacez-la doucement sur la surface de travail et observez le pointeur.")
for s in [
"Cliquer (clic gauche) : appuyer une fois sur le bouton gauche. Cela sert souvent à sélectionner un élément ou à placer le pointeur.",
"Double-cliquer : appuyer deux fois rapidement sur le bouton gauche, sans déplacer beaucoup la souris. Cela ouvre généralement une icône du Bureau.",
"Clic droit : appuyer une fois sur le bouton droit. Il ouvre souvent un menu de commandes liées à l’élément visé.",
"Faire glisser : maintenir le bouton gauche enfoncé, déplacer la souris, puis relâcher. Ce geste peut déplacer une icône ou sélectionner une zone, selon l’endroit et le réglage."
]: bullet(s)
callout("Conseil débutant","Si un double-clic n’ouvre pas l’élément, essayez de cliquer une fois pour le sélectionner, puis appuyez deux fois rapidement. Ne maintenez pas les boutons enfoncés sans nécessité.")
heading("3. Le menu contextuel du Bureau : clic droit",1)
para("Le menu contextuel est une petite liste de commandes qui apparaît lorsque l’on fait un clic droit à un endroit précis. Il est dit « contextuel » parce que les commandes proposées dépendent du contexte : le Bureau, un dossier, un fichier ou une application peuvent afficher des menus différents.")
add_image(2,"Capture 3 — Menu contextuel obtenu par un clic droit sur une zone libre du Bureau.")
para("Pour ouvrir le menu du Bureau, placez le pointeur sur une zone vide (sans icône), puis cliquez avec le bouton droit. Lisez les commandes avant de choisir. Pour fermer le menu sans rien modifier, cliquez dans une zone vide ou appuyez sur Échap (Esc).")
heading("3.1 Affichage : régler la présentation des icônes",2)
para("La commande Affichage (ou View sur un Windows configuré en anglais) permet de modifier la manière dont les icônes du Bureau sont présentées. Elle peut ouvrir un sous-menu : placez le pointeur sur Affichage et attendez que les choix apparaissent.")
bullet("Grandes, moyennes ou petites icônes : modifient la taille des icônes. Choisissez une taille facile à lire et à sélectionner.")
bullet("Réorganisation automatique des icônes : Windows range les icônes selon une organisation automatique. Si cette option est activée, il peut être difficile de garder une icône exactement à l’endroit où vous l’avez déplacée.")
bullet("Aligner les icônes sur la grille : aide à placer les icônes proprement, en lignes et en colonnes.")
bullet("Afficher les icônes du Bureau : permet, selon la version, de masquer ou de réafficher les icônes. Si elles disparaissent, vérifiez cette option avant de penser qu’elles ont été supprimées.")
para("Les noms et la disposition exacte des options peuvent varier légèrement entre Windows 10 et Windows 11. Sur Windows 11, certaines commandes se trouvent dans un menu modernisé ou dans « Afficher plus d’options ».")
heading("3.2 Trier par : classer les icônes",2)
para("La commande Trier par organise les icônes selon un critère, par exemple le nom, le type, la taille ou la date de modification (les critères disponibles dépendent des éléments et de la version). Le tri facilite la recherche, mais il peut changer l’emplacement visuel des icônes.")
heading("3.3 Actualiser : rafraîchir l’affichage",2)
para("Actualiser demande à Windows de rafraîchir l’affichage du Bureau. Cette commande ne crée pas un fichier, ne répare pas l’ordinateur et ne remplace pas le redémarrage. Elle peut être utile lorsque l’affichage semble ne pas s’être mis à jour.")
heading("3.4 Nouveau : créer un dossier ou un raccourci",2)
para("La commande Nouveau ouvre un sous-menu permettant de créer un nouvel élément. Pour les débutants, la création d’un dossier est une manipulation essentielle.")
for s in [
"Faites un clic droit sur une zone vide du Bureau.",
"Placez le pointeur sur Nouveau.",
"Dans le sous-menu, cliquez sur Dossier.",
"Un dossier apparaît avec son nom sélectionné. Tapez un nom clair, par exemple « Mes exercices », puis appuyez sur Entrée.",
"Pour ouvrir le dossier, double-cliquez sur son icône. Vous pourrez ensuite y ranger des documents."
]: numbered(s)
callout("Règle de nommage","Choisissez des noms courts et précis : « Cours Word », « Documents personnels » ou « Exercices Windows ». Évitez les noms confus comme « Nouveau dossier (7) » lorsque vous pouvez les remplacer.")
heading("3.5 Créer un raccourci",2)
para("Un raccourci est un accès rapide vers un fichier, un dossier ou un programme. Il ne constitue pas une deuxième copie du document. L’option Nouveau > Raccourci peut lancer un assistant qui demande l’emplacement de l’élément à ouvrir. Ne créez un raccourci que si vous connaissez la cible.")
heading("3.6 Personnaliser le Bureau",2)
para("Selon la version et les droits du compte, le menu contextuel peut proposer Personnaliser ou permettre d’accéder aux paramètres de personnalisation. On peut alors modifier, par exemple, l’arrière-plan ou certains aspects visuels. Ces changements sont esthétiques : ils ne modifient pas les documents.")
heading("3.7 Comprendre les commandes sans danger",2)
para("Avant de cliquer sur une commande, demandez-vous : « Quel élément est sélectionné ? Que va faire cette commande ? Puis-je annuler ? » Le clic droit sur une zone vide du Bureau n’est pas le même que le clic droit sur une icône : ce dernier affiche des commandes adaptées à l’élément sélectionné, comme ouvrir, renommer ou supprimer.")
heading("4. Manipulation guidée : créer et organiser un dossier",1)
para("Réalisez cet exercice sur votre ordinateur, en suivant les étapes dans l’ordre.")
for s in [
"Sur le Bureau, choisissez une zone vide et faites un clic droit.",
"Dans le menu, ouvrez Nouveau puis choisissez Dossier.",
"Donnez au dossier le nom « Formation informatique » et validez avec Entrée.",
"Repérez le dossier. Faites un clic droit dessus et observez le menu qui apparaît : il est différent du menu obtenu sur une zone vide.",
"Double-cliquez sur le dossier pour l’ouvrir, puis fermez sa fenêtre avec le bouton X en haut à droite."
]: numbered(s)
heading("5. Exercices d’application",1)
heading("Exercice 1 — Comprendre l’alimentation",2)
para("Expliquez avec vos propres mots la différence entre démarrer, arrêter et redémarrer. Montrez où se trouve le bouton d’alimentation de votre ordinateur.")
heading("Exercice 2 — Reconnaître le Bureau",2)
para("Pointez successivement le fond d’écran, une icône, la Corbeille, le bouton Démarrer, la barre des tâches et la zone de notification. Dites à quoi sert chacun de ces éléments.")
heading("Exercice 3 — Utiliser le clic droit",2)
para("Faites un clic droit sur une zone vide du Bureau. Repérez Affichage et Nouveau. Ouvrez les sous-menus sans sélectionner de commande que vous ne comprenez pas.")
heading("Exercice 4 — Créer un dossier",2)
para("Créez un dossier nommé « Mes premiers travaux ». Ouvrez-le, puis revenez au Bureau. Vérifiez que le dossier est toujours présent.")
heading("Vérification des acquis",1)
for s in [
"Je sais allumer l’ordinateur et attendre le chargement de Windows.",
"Je sais arrêter Windows par la commande Arrêter.",
"Je sais redémarrer Windows et expliquer la différence avec l’arrêt.",
"Je reconnais les principaux éléments du Bureau et de la barre des tâches.",
"Je sais faire un clic droit sur une zone vide du Bureau.",
"Je sais régler la taille ou l’organisation des icônes en utilisant Affichage.",
"Je sais créer et nommer un dossier avec Nouveau > Dossier."
]: bullet("☐ "+s)
callout("À retenir","Windows est l’environnement de travail. Le Bureau est son espace principal, les icônes donnent accès aux éléments et le menu contextuel propose des commandes adaptées à l’endroit où l’on clique.")
doc.core_properties.title="Manuel de formation informatique — Introduction et Windows"
doc.core_properties.subject="Initiation à Windows : démarrage, Bureau et menu contextuel"
doc.save(DOCX)
print("Chapitre Windows intégré au document Word :", DOCX)
