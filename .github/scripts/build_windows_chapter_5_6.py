from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

ROOT = Path(__file__).resolve().parents[2]
DOCX = ROOT / "document-word" / "Introduction-generale-informatique.docx"
IMAGES = [ROOT / "windows" / "5.PNG", ROOT / "windows" / "6.png"]
doc = Document(DOCX)

def heading(text, level=1):
    doc.add_heading(text, level)

def para(text):
    doc.add_paragraph(text)

def bullet(text):
    doc.add_paragraph(text, style="List Bullet")

def number(text):
    doc.add_paragraph(text, style="List Number")

def screenshot(index, caption):
    path = IMAGES[index]
    if not path.exists():
        raise FileNotFoundError(path)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(path), width=Cm(15.5))
    cap = doc.add_paragraph(caption)
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in cap.runs:
        run.italic = True
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(100, 116, 139)

def note(text):
    table = doc.add_table(rows=1, cols=1)
    table.cell(0, 0).text = text

doc.add_page_break()
doc.add_heading("Chapitre 4 — Organiser, retrouver et gérer ses fichiers", 0)
para("Leçon pratique à partir de la capture 5 : apprendre à se repérer dans un dossier contenant de nombreux éléments, classer ses documents et retrouver rapidement une donnée.")
heading("Objectifs de la leçon", 1)
para("À la fin de cette séance, vous saurez reconnaître les zones principales de l’Explorateur de fichiers, parcourir les dossiers, créer une organisation simple, rechercher un document, comprendre les commandes de classement et éviter les erreurs courantes.")
screenshot(0, "Capture 5 — Exemple d’un dossier de stockage contenant des dossiers et des fichiers.")

heading("1. Lire correctement la fenêtre de l’Explorateur", 1)
para("La capture présente un dossier ouvert sur le lecteur D:, nommé « Nouveau nom (D:) ». On y voit plusieurs dossiers et quelques fichiers. Cette vue permet de comprendre comment Windows présente le contenu d’un emplacement.")
bullet("La barre de titre indique le dossier ou l’emplacement actuellement ouvert.")
bullet("La barre d’adresse affiche le chemin d’accès. Dans la capture, le chemin indique Ce PC > Nouveau nom (D:).")
bullet("Le volet de navigation, à gauche, permet d’accéder rapidement au Bureau, aux Documents, aux Images, à Ce PC et aux lecteurs disponibles.")
bullet("La zone centrale affiche les éléments du dossier sélectionné : dossiers, documents, images, programmes ou archives.")
bullet("La zone de recherche, en haut à droite, sert à rechercher un élément dans l’emplacement actuel.")
bullet("Le ruban, en haut, regroupe les commandes de gestion. Les commandes visibles peuvent varier selon la version de Windows, l’onglet ouvert et les éléments sélectionnés.")

heading("2. Comprendre l’organisation en dossiers", 1)
para("Un dossier est comme une chemise de classement. Il peut contenir des fichiers et d’autres dossiers. Un dossier placé dans un autre est appelé sous-dossier. Cette organisation forme une arborescence : on part d’un emplacement principal, puis on ouvre progressivement les niveaux.")
para("Exemple d’organisation pour un apprenant :")
for x in ["D:\\Formation informatique", "D:\\Formation informatique\\Cours", "D:\\Formation informatique\\Cours\\Windows", "D:\\Formation informatique\\Exercices", "D:\\Formation informatique\\Images"]:
    bullet(x)
para("L’objectif n’est pas de créer beaucoup de dossiers, mais de choisir des noms clairs et de ranger chaque document à un endroit logique.")
heading("2.1 Créer un dossier de manière organisée", 2)
for x in ["Ouvrez le lecteur ou le dossier dans lequel vous voulez travailler.", "Dans le ruban, choisissez Nouveau dossier (ou faites un clic droit dans une zone vide, puis Nouveau > Dossier, selon Windows).", "Saisissez un nom précis, par exemple « Formation informatique ».", "Appuyez sur Entrée pour valider le nom.", "Ouvrez ce dossier et créez-y des sous-dossiers si cela facilite le classement."]:
    number(x)
note("Bonne habitude : utilisez des noms compréhensibles, par exemple « Cours_Windows », « Exercices_Excel » ou « Documents_administratifs ». Évitez les noms vagues comme « Nouveau dossier (7) » ou « Divers » lorsque vous pouvez préciser le contenu.")

heading("3. Naviguer d’un emplacement à un autre", 1)
heading("3.1 Ouvrir et revenir", 2)
for x in ["Double-cliquez sur un dossier pour l’ouvrir.", "Cliquez sur la flèche Retour pour revenir à l’emplacement précédemment consulté.", "Cliquez sur la flèche Haut pour remonter au dossier parent.", "Dans la barre d’adresse, cliquez sur un niveau du chemin pour revenir directement à ce niveau.", "Utilisez le volet de navigation à gauche pour rejoindre un emplacement connu, comme Documents ou Ce PC."]:
    number(x)
heading("3.2 Comprendre le chemin d’accès", 2)
para("Un chemin d’accès décrit l’emplacement d’un élément. Par exemple, D:\\Formation informatique\\Cours\\Windows indique que le dossier Windows se trouve dans Cours, lui-même dans Formation informatique, sur le lecteur D:. Le chemin est utile pour retrouver un document et expliquer à quelqu’un où il est rangé.")
heading("3.3 Distinguer dossier, fichier et programme", 2)
bullet("Dossier : contenant destiné à classer des éléments.")
bullet("Fichier : document ou donnée enregistrée, comme un texte, une photo, une vidéo ou un tableau.")
bullet("Programme ou application : logiciel que l’on lance pour effectuer une tâche. Certains fichiers visibles dans les dossiers servent à installer ou démarrer des programmes.")
bullet("Extension : partie située généralement après le dernier point du nom, comme .docx, .pdf, .jpg ou .xlsx. Elle donne une indication sur le type de fichier.")
para("Un double-clic ouvre généralement un dossier ou lance le fichier avec l’application associée. Soyez prudent avec les fichiers inconnus, en particulier ceux reçus par Internet ou par message.")

heading("4. Retrouver une donnée sans parcourir tous les dossiers", 1)
heading("4.1 Utiliser la zone de recherche", 2)
for x in ["Ouvrez d’abord le dossier ou le lecteur dans lequel vous pensez que le document se trouve.", "Cliquez dans la zone « Rechercher dans… » située en haut à droite.", "Tapez un mot du nom du fichier, par exemple « cours », « facture » ou « exercice ». Vous pouvez aussi saisir une partie du nom.", "Patientez pendant que Windows affiche les résultats.", "Examinez le nom, le type et l’emplacement du résultat avant de l’ouvrir."]:
    number(x)
para("Si le résultat n’apparaît pas, vérifiez l’orthographe, essayez un mot plus court ou lancez la recherche dans un emplacement plus large, comme Ce PC. Une recherche dans un dossier ne porte normalement que sur cet emplacement et ses sous-dossiers.")
heading("4.2 Classer et afficher les éléments", 2)
para("Les commandes d’affichage permettent de choisir comment les éléments sont présentés. Selon la version de Windows, vous pouvez afficher les fichiers sous forme de grandes icônes, de petites icônes, de liste ou de détails.")
bullet("Le mode Détails aide à comparer les noms, dates de modification, types et tailles.")
bullet("Trier par Nom permet de retrouver plus facilement un élément lorsque son nom est connu.")
bullet("Trier par Date de modification aide à repérer un document récemment travaillé.")
bullet("Trier par Type regroupe ou ordonne les éléments selon leur format.")
bullet("Le champ de recherche sert à retrouver un élément ; le tri sert à ordonner les éléments déjà affichés. Ce sont deux opérations différentes.")
heading("4.3 Renommer un élément", 2)
for x in ["Cliquez une fois sur le fichier ou le dossier pour le sélectionner.", "Choisissez Renommer dans le ruban ou dans le menu contextuel.", "Saisissez le nouveau nom, puis appuyez sur Entrée.", "Conservez généralement l’extension du fichier (par exemple .docx ou .jpg)."]:
    number(x)
note("Ne changez pas au hasard l’extension d’un fichier : modifier « rapport.docx » en « rapport.jpg » ne transforme pas un document Word en image et peut empêcher son ouverture normale.")

heading("5. Les commandes du ruban visibles sur la capture", 1)
para("Dans l’onglet Accueil, Windows regroupe plusieurs actions courantes. Leur disponibilité peut dépendre de l’élément sélectionné.")
bullet("Copier : placer une copie de l’élément dans le Presse-papiers, sans supprimer l’original.")
bullet("Couper : préparer le déplacement de l’élément ; celui-ci sera retiré de son emplacement d’origine lorsque le déplacement est finalisé.")
bullet("Coller : insérer le contenu du Presse-papiers à l’emplacement choisi.")
bullet("Supprimer : envoyer généralement l’élément vers la Corbeille lorsqu’il s’agit d’un fichier local ordinaire.")
bullet("Renommer : changer le nom de l’élément.")
bullet("Nouveau dossier : créer un dossier à l’emplacement actuel.")
bullet("Propriétés : consulter des informations sur l’élément, comme son type, sa taille ou son emplacement.")
bullet("Sélectionner tout, Aucun et Inverser la sélection : choisir rapidement les éléments à traiter. Ces fonctions seront expliquées dans le chapitre suivant à l’aide de la capture 6.")

heading("6. Atelier de classement — préparer son dossier de formation", 1)
for x in ["Ouvrez votre lecteur de travail, en suivant les indications du formateur.", "Créez un dossier nommé « Formation informatique ».", "Dans ce dossier, créez les sous-dossiers « Windows », « Word », « Excel » et « Exercices ».", "Ouvrez le dossier Windows et observez son chemin d’accès.", "Utilisez la recherche pour retrouver un fichier dont vous connaissez une partie du nom.", "Affichez les éléments en mode Détails et triez-les par nom ou par date.", "Renommez un fichier d’exercice avec un nom clair, sans changer son extension."]:
    number(x)
heading("7. Règles de sécurité et bonnes pratiques", 1)
bullet("Vérifiez toujours l’emplacement avant de créer, déplacer ou supprimer un élément.")
bullet("Ne supprimez pas un fichier uniquement parce que son nom vous semble inutile : ouvrez-le ou demandez conseil.")
bullet("Ne déplacez pas les dossiers Windows, Program Files ou les dossiers d’une application installée sans consigne.")
bullet("Conservez une organisation régulière et faites des copies de sauvegarde des documents importants.")
bullet("Lorsque vous utilisez un ordinateur partagé, ne rangez pas vos documents personnels dans le dossier d’un autre utilisateur.")
heading("Auto-évaluation", 1)
for x in ["Je sais lire la barre d’adresse et reconnaître le chemin d’accès.", "Je sais ouvrir un dossier et revenir au dossier parent.", "Je sais créer une organisation de dossiers simple.", "Je sais rechercher un fichier par son nom.", "Je sais trier les éléments par nom ou par date.", "Je sais renommer un fichier sans modifier son extension par erreur."]:
    bullet("☐ " + x)

doc.add_page_break()
doc.add_heading("Chapitre 5 — Sélectionner et transférer des fichiers", 0)
para("Leçon pratique à partir de la capture 6 : sélectionner un ou plusieurs éléments, ouvrir le menu contextuel, puis copier, couper et coller pour reproduire ou déplacer des données.")
heading("Objectifs pratiques", 1)
para("À la fin de cette leçon, vous saurez sélectionner un élément ou un groupe d’éléments, utiliser les commandes de sélection, afficher le menu contextuel avec le clic droit et transférer des fichiers d’un dossier vers un autre sans perdre leur emplacement de destination.")
screenshot(1, "Capture 6 — Plusieurs fichiers sélectionnés et menu contextuel ouvert dans un dossier.")
heading("1. Avant d’agir : qu’est-ce que la sélection ?", 1)
para("Sélectionner signifie indiquer à Windows quel élément ou quels éléments vous souhaitez manipuler. Un élément sélectionné apparaît souvent avec un fond coloré ou une case cochée. Les commandes Copier, Couper, Supprimer ou Renommer s’appliquent généralement à la sélection.")
heading("2. Les différentes façons de sélectionner", 1)
heading("2.1 Sélectionner un seul élément", 2)
for x in ["Placez le pointeur sur le fichier ou le dossier voulu.", "Cliquez une seule fois avec le bouton gauche de la souris.", "L’élément est sélectionné. Il n’est pas ouvert tant que vous ne faites pas un double-clic ou une autre action."]:
    number(x)
heading("2.2 Sélectionner plusieurs éléments séparés", 2)
para("Pour choisir des éléments qui ne se suivent pas dans la fenêtre, utilisez la touche Ctrl.")
for x in ["Cliquez une fois sur le premier fichier.", "Maintenez la touche Ctrl du clavier enfoncée.", "Tout en gardant Ctrl enfoncée, cliquez une fois sur chaque autre élément à ajouter à la sélection.", "Relâchez Ctrl après avoir choisi les éléments."]:
    number(x)
para("Pour retirer un élément d’une sélection multiple, maintenez Ctrl et cliquez sur cet élément déjà sélectionné.")
heading("2.3 Sélectionner une série d’éléments consécutifs", 2)
para("La touche Maj (Shift) permet de sélectionner une plage continue.")
for x in ["Cliquez sur le premier élément de la série.", "Maintenez Maj enfoncée.", "Cliquez sur le dernier élément de la série.", "Windows sélectionne les éléments compris entre les deux, dans l’ordre de la liste."]:
    number(x)
heading("2.4 Sélectionner avec la souris dans une zone vide", 2)
para("Dans une vue qui permet la sélection par rectangle, placez le pointeur dans une zone vide du dossier, maintenez le bouton gauche et faites glisser la souris pour encadrer les éléments. Relâchez le bouton lorsque les éléments souhaités sont inclus. Cette méthode peut varier selon le mode d’affichage.")
heading("2.5 Sélectionner tout, aucun ou inverser", 2)
bullet("Sélectionner tout : choisit tous les éléments visibles dans l’emplacement. Raccourci : Ctrl + A.")
bullet("Aucun : retire la sélection actuelle. Vous pouvez aussi cliquer dans une zone vide, lorsque cela est possible.")
bullet("Inverser la sélection : les éléments sélectionnés deviennent non sélectionnés et les éléments qui ne l’étaient pas deviennent sélectionnés. Vérifiez soigneusement le résultat avant toute suppression ou modification.")
note("Attention : « Sélectionner tout » sélectionne les éléments du dossier affiché, pas automatiquement tous les fichiers de l’ordinateur.")
heading("3. Trouver et ouvrir le menu contextuel", 1)
para("Le menu contextuel est un menu qui propose des commandes adaptées à l’élément sur lequel vous cliquez. Il est appelé « contextuel » parce que ses options dépendent du contexte : fichier, dossier, plusieurs éléments ou zone vide.")
for x in ["Sélectionnez d’abord le fichier ou le groupe de fichiers concerné.", "Placez le pointeur sur l’élément sélectionné (ou sur l’un des éléments de la sélection).", "Cliquez avec le bouton droit de la souris.", "Le menu apparaît à côté du pointeur. Lisez les commandes avant de choisir.", "Pour fermer le menu sans effectuer d’action, cliquez dans une zone vide ou appuyez sur Échap."]:
    number(x)
para("Si vous faites un clic droit sur un élément qui n’était pas sélectionné, Windows peut sélectionner cet élément seul. Pour agir sur plusieurs fichiers, vérifiez que le groupe souhaité reste bien sélectionné avant de choisir une commande.")
heading("4. Comprendre les principales commandes du menu", 1)
bullet("Ouvrir : ouvre le fichier ou le dossier sélectionné.")
bullet("Couper : prépare le déplacement de la sélection vers un autre emplacement.")
bullet("Copier : prépare une copie de la sélection.")
bullet("Créer un raccourci : crée un accès vers l’élément, sans copier son contenu.")
bullet("Supprimer : retire l’élément de son emplacement ; vérifiez avant de confirmer.")
bullet("Renommer : permet de modifier le nom d’un seul élément.")
bullet("Propriétés : affiche des informations sur l’élément.")
para("Le menu peut également proposer des commandes provenant d’autres logiciels installés, comme un outil de compression, de partage ou d’analyse antivirus. Ces options supplémentaires ne sont pas toutes des fonctions de base de Windows.")
heading("5. Copier, couper et coller : la règle essentielle", 1)
heading("5.1 Copier — créer une deuxième copie", 2)
para("Copier sert à reproduire un fichier ou un dossier. L’élément original reste à son emplacement.")
for x in ["Sélectionnez le fichier ou le dossier.", "Faites un clic droit puis choisissez Copier, ou utilisez Ctrl + C.", "Ouvrez le dossier dans lequel vous voulez placer la copie.", "Faites un clic droit dans une zone vide puis choisissez Coller, ou utilisez Ctrl + V.", "Vérifiez que la copie apparaît dans le dossier de destination."]:
    number(x)
heading("5.2 Couper puis coller — déplacer l’élément", 2)
para("Couper sert à déplacer un fichier ou un dossier. Après le collage réussi dans le nouvel emplacement, l’élément n’est normalement plus présent à son emplacement d’origine.")
for x in ["Sélectionnez le fichier ou le dossier à déplacer.", "Faites un clic droit puis choisissez Couper, ou utilisez Ctrl + X.", "Ouvrez le dossier de destination.", "Faites un clic droit dans une zone vide puis choisissez Coller, ou utilisez Ctrl + V.", "Vérifiez la présence du fichier dans le dossier de destination et, si nécessaire, son absence de l’ancien dossier."]:
    number(x)
heading("5.3 Coller : où placer les données ?", 2)
para("Avant de cliquer sur Coller, ouvrez le dossier qui doit recevoir les données. Si vous collez dans le mauvais dossier, vous pouvez généralement recommencer l’opération ou déplacer l’élément vers le bon emplacement. Prenez le temps de lire la barre d’adresse pour vérifier la destination.")
heading("5.4 Le Presse-papiers expliqué simplement", 2)
para("Le Presse-papiers est une zone temporaire de Windows qui garde ce que vous avez copié ou coupé, en attendant que vous le colliez. Copier ou couper ne signifie donc pas que le fichier est déjà arrivé dans le dossier de destination : il faut ensuite effectuer Coller.")
note("À retenir : Copier + Coller = reproduire. Couper + Coller = déplacer. Dans les deux cas, vérifiez le dossier de destination avant de coller.")
heading("6. Déplacer ou copier avec la souris", 1)
para("Il est aussi possible de faire glisser des éléments d’un dossier vers un autre. Toutefois, le comportement peut dépendre du fait que les dossiers se trouvent sur le même lecteur ou sur des lecteurs différents, ainsi que des touches utilisées. Pour les débutants, la méthode Couper/Coller ou Copier/Coller est plus facile à contrôler et à vérifier.")
heading("7. Atelier pratique — envoyer des fichiers d’un dossier vers un autre", 1)
for x in ["Dans votre dossier de formation, créez deux dossiers : « Source » et « Destination ».", "Placez ou choisissez deux fichiers d’exercice dans Source (utilisez des fichiers de test, pas des documents importants).", "Sélectionnez le premier fichier et copiez-le avec Ctrl + C.", "Ouvrez Destination et collez avec Ctrl + V. Vérifiez que l’original existe toujours dans Source.", "Retournez dans Source et sélectionnez le deuxième fichier.", "Coupez-le avec Ctrl + X, ouvrez Destination et collez avec Ctrl + V.", "Vérifiez que le deuxième fichier est maintenant dans Destination.", "Essayez ensuite Ctrl + A dans Source et observez que tous les éléments du dossier sont sélectionnés. Cliquez dans une zone vide pour annuler la sélection."]:
    number(x)
heading("8. Erreurs fréquentes et précautions", 1)
bullet("Si Coller est grisé, vérifiez qu’un élément a bien été copié ou coupé et que vous êtes dans un emplacement où vous avez le droit d’écrire.")
bullet("Si un fichier du même nom existe déjà, Windows peut demander de remplacer, conserver les deux ou ignorer. Lisez attentivement la boîte de dialogue.")
bullet("Ne choisissez pas Supprimer à la place de Couper : Supprimer n’est pas une méthode de déplacement.")
bullet("Après une sélection multiple, vérifiez visuellement tous les éléments choisis avant d’exécuter une commande.")
bullet("Pour des données importantes, réalisez d’abord une copie de sauvegarde.")
heading("Auto-évaluation", 1)
for x in ["Je sais sélectionner un fichier avec un clic gauche.", "Je sais sélectionner plusieurs fichiers avec Ctrl.", "Je sais sélectionner une plage avec Maj.", "Je sais utiliser Ctrl + A et annuler une sélection.", "Je sais ouvrir le menu contextuel avec le clic droit.", "Je sais expliquer la différence entre Copier et Couper.", "Je sais coller dans le bon dossier et vérifier le résultat."]:
    bullet("☐ " + x)

doc.save(DOCX)
print("Chapitres détaillés 4 et 5 ajoutés : organisation/recherche, sélection/menu contextuel et transfert de fichiers.")
