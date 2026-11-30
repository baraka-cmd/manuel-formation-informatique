from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

ROOT = Path(__file__).resolve().parents[2]
FILE = ROOT / "document-word" / "Formation-Microsoft-Word.docx"
doc = Document(FILE)

def title(text, level=1):
    doc.add_heading(text, level=level)

def para(text):
    doc.add_paragraph(text)

def numbered(text):
    doc.add_paragraph(text, style="List Number")

def bullet(text):
    doc.add_paragraph(text, style="List Bullet")

def capture(name, caption):
    path = ROOT / "word" / name
    if not path.exists():
        raise FileNotFoundError(f"Capture manquante : {path}")
    item = doc.add_paragraph()
    item.alignment = WD_ALIGN_PARAGRAPH.CENTER
    item.add_run().add_picture(str(path), width=Cm(16))
    cap = doc.add_paragraph(caption)
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in cap.runs:
        run.italic = True
        run.font.name = "Poppins"
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(100, 116, 139)

doc.add_page_break()
title("MODULE 5 — Images et formes : illustrer et organiser un document", 0)
para("Dans Word, les images et les formes permettent d'expliquer, de présenter ou de mettre en valeur une information. Une image représente généralement une photographie ou une illustration importée. Une forme est un objet graphique que Word permet de créer directement : rectangle, cercle, flèche, ligne, bulle, étoile, organigramme, etc. Ces objets peuvent être redimensionnés, déplacés, colorés, orientés et accompagnés de texte.")
para("Dans ce module, nous apprendrons à insérer une image, à reconnaître les familles de formes, à dessiner une forme correctement, à la modifier et à organiser plusieurs formes dans une composition lisible.")

title("Leçon 11 — Insérer une image depuis l'ordinateur", 1)
capture("12.PNG", "Capture 12 — La boîte de dialogue Insérer une image : dossier Images, fichier sélectionné et bouton Insérer.")
title("1. Comprendre la fenêtre de sélection", 2)
para("La capture 12 montre la fenêtre qui apparaît lorsque l'on demande à Word d'insérer une image depuis l'ordinateur. La partie centrale présente les dossiers et les fichiers disponibles. La barre d'adresse indique le dossier actuellement ouvert. La zone Nom de fichier permet de saisir ou de vérifier le nom de l'image. Le bouton Insérer confirme le choix ; Annuler ferme la fenêtre sans ajouter le fichier.")
bullet("Dossier : emplacement qui contient des fichiers ou d'autres dossiers. Il sert à classer les documents.")
bullet("Fichier image : photographie ou illustration enregistrée sur le disque, par exemple PNG, JPG ou JPEG")
bullet("Aperçu : miniature qui aide à reconnaître le fichier avant de l'insérer")
bullet("Insérer : commande qui place l'image sélectionnée dans le document")
title("2. Procédure complète d'insertion", 2)
for text in [
    "Placez le curseur dans le document à l'endroit où l'image doit apparaître.",
    "Ouvrez l'onglet Insertion du ruban.",
    "Cliquez sur Images, puis choisissez l'emplacement correspondant à votre version de Word : cet appareil, images depuis un fichier ou une option équivalente.",
    "Dans la fenêtre, ouvrez le dossier qui contient la photographie ou l'illustration.",
    "Cliquez une fois sur le fichier souhaité. Vérifiez son nom et, si possible, son aperçu.",
    "Cliquez sur Insérer. Word ajoute l'image à l'emplacement du curseur.",
    "Cliquez ensuite sur l'image pour faire apparaître les poignées de sélection et les outils contextuels de mise en forme."
]:
    numbered(text)
para("Une image insérée peut parfois apparaître très grande ou déplacer le texte. Ce n'est pas nécessairement une erreur : son comportement dépend de sa taille initiale et de son habillage. Nous devons apprendre à régler ces paramètres au lieu de supprimer l'image immédiatement.")
title("3. Taille et sélection d'une image : principes utiles", 2)
para("Quand l'image est sélectionnée, de petites poignées apparaissent sur ses côtés et ses coins. Elles servent à modifier ses dimensions. Pour conserver les proportions, privilégiez les poignées des coins et évitez d'étirer uniquement une poignée latérale : cela peut déformer le visage ou l'objet photographié. Selon la version de Word, maintenir Maj ou utiliser les commandes de taille peut modifier le comportement ; observez toujours le résultat.")
para("Le bouton Options de disposition, souvent visible près de l'image, permet de choisir comment l'image se comporte par rapport au texte : alignée sur le texte, carrée, rapprochée, derrière le texte ou devant le texte, selon les options proposées. Pour un document pédagogique, un habillage simple et stable est préférable à une disposition qui fait se chevaucher les éléments.")
title("Leçon 12 — Découvrir la galerie Formes", 1)
capture("13.png", "Capture 13 — Insertion > Formes : galerie de formes et objet graphique sélectionné dans la page.")
title("1. Où se trouve la commande Formes ?", 2)
para("Dans l'onglet Insertion, le bouton Formes ouvre une galerie. Cette galerie regroupe les objets par familles. La capture 13 montre notamment les lignes, rectangles, formes de base, flèches pleines, formes d'équation, organigrammes, étoiles et bannières, ainsi que les bulles et légendes. Une flèche située près d'une famille ou une barre de défilement permet de parcourir les choix disponibles.")
title("2. Comprendre les principales familles", 2)
bullet("Lignes et connecteurs : tracer une ligne, une flèche ou relier des éléments. Les connecteurs sont particulièrement utiles dans un schéma de processus.")
bullet("Rectangles : encadrer un titre, une étape, une consigne ou une zone d'information. Le rectangle à coins arrondis donne une apparence plus douce")
bullet("Formes de base : cercle, ovale, triangle, losange, pentagone et autres formes géométriques. Elles servent à représenter des objets, des étapes ou des symboles")
bullet("Flèches pleines : montrer une direction, une progression, un transfert ou une relation. Choisissez une flèche dont la forme est simple à comprendre")
bullet("Formes d'équation : signes et symboles mathématiques prêts à insérer")
bullet("Organigrammes : formes conventionnelles pour représenter un processus, une décision, une entrée/sortie ou un stockage. Le symbole doit correspondre à sa signification dans le schéma")
bullet("Étoiles et bannières : mettre en évidence un message, une annonce ou un titre. Elles sont décoratives et doivent rester peu nombreuses")
bullet("Bulles et légendes : associer une remarque à une partie précise d'une illustration")
para("La grande forme visible dans la capture 13 est sélectionnée sur la page : son cadre de sélection, ses poignées blanches, sa poignée de rotation et ses points jaunes d'ajustement sont visibles. Les points jaunes, lorsqu'ils existent, ne sont pas les mêmes que les poignées de taille : ils permettent de modifier certains détails propres à la forme, par exemple la profondeur d'une flèche ou l'arrondi d'un coin.")
title("3. Insérer une forme dans le document", 2)
for text in [
    "Placez le curseur à l'endroit du document où vous souhaitez construire le schéma.",
    "Cliquez sur Insertion, puis sur Formes.",
    "Parcourez la famille appropriée et cliquez sur la forme choisie.",
    "Le pointeur devient un outil de dessin. Placez-le dans la page, à l'endroit où la forme doit commencer.",
    "Maintenez le bouton gauche de la souris enfoncé et faites glisser le pointeur pour définir la largeur et la hauteur.",
    "Relâchez la souris. La forme est créée et reste sélectionnée.",
    "Si la forme est sélectionnée par un simple clic dans la galerie, un clic-glisser dans la page permet de lui donner ses dimensions."
]:
    numbered(text)
para("Pour créer un cercle ou un carré parfaitement régulier, maintenez généralement Maj pendant le dessin. Cette règle peut varier selon la forme et la version ; vérifiez visuellement que la hauteur et la largeur sont égales.")
title("4. Les poignées de sélection : ne pas les confondre", 2)
bullet("Poignées blanches ou rondes autour du cadre : agrandir ou réduire l'objet. Les poignées d'angle modifient normalement les deux dimensions")
bullet("Poignée de rotation : flèche circulaire au-dessus de l'objet. Elle permet de tourner la forme autour de son centre")
bullet("Poignées jaunes : ajuster une caractéristique spécifique de la forme, si Word en propose")
bullet("Cadre de sélection : indique quel objet est actif. Les commandes de Format agiront sur cet objet ou sur la sélection")
para("Avant de modifier une forme, vérifiez qu'elle est bien sélectionnée. Si le cadre n'apparaît pas, cliquez une fois sur le bord de la forme. Si vous cliquez à l'intérieur d'une forme qui contient du texte, Word peut placer le curseur dans le texte au lieu de sélectionner l'objet.")
title("Leçon 13 — Modifier et mettre en forme une forme", 1)
capture("14.png", "Capture 14 — Outils de dessin > Format : galerie de styles, forme personnalisée verte et texte « RAPPORT ».")
title("1. L'onglet contextuel Format", 2)
para("Lorsque vous sélectionnez une forme, Word affiche l'onglet contextuel Format, parfois nommé Format de forme ou Outils de dessin > Format. Il n'est visible que lorsque l'objet graphique est sélectionné. La capture 14 présente plusieurs groupes : insertion de formes, styles, remplissage et contour, effets, commandes de texte et organisation.")
title("2. La galerie Styles de forme", 2)
para("La galerie Styles de forme propose des combinaisons prêtes à l'emploi : couleur de remplissage, contour et parfois effets. Dans la capture 14, la forme a reçu un style vert et le mot RAPPORT apparaît en blanc. Le style permet d'obtenir rapidement un résultat cohérent sans régler chaque propriété séparément.")
para("Pour appliquer un style, sélectionnez la forme, ouvrez Format, puis cliquez sur un aperçu de la galerie. Survolez un style lorsque l'aperçu instantané est disponible : Word peut montrer son effet avant le clic. Choisissez un style lisible et adapté au contenu.")
title("3. Remplissage de forme : intérieur de l'objet", 2)
para("Le Remplissage de forme définit la couleur ou l'aspect de la surface intérieure. Selon la version, les choix comprennent une couleur unie, l'absence de remplissage, des couleurs de thème, des dégradés, des textures ou une image.")
bullet("Couleur unie : une seule couleur remplit la forme. C'est le choix le plus facile à maîtriser")
bullet("Aucun remplissage : l'intérieur devient transparent ; le contour reste visible si un contour est appliqué")
bullet("Dégradé : transition entre plusieurs couleurs. À utiliser avec modération pour ne pas diminuer la lisibilité")
bullet("Texture ou image : peut créer un effet visuel, mais rend parfois le texte difficile à lire")
para("Pour une forme contenant du texte, choisissez une couleur de remplissage suffisamment contrastée avec la couleur des caractères. Un texte blanc se lit généralement mieux sur une couleur sombre ou soutenue qu'avec un fond très clair.")
title("4. Contour de forme : bord extérieur", 2)
para("Le Contour de forme contrôle le trait qui entoure l'objet. On peut modifier sa couleur, son épaisseur, son style de trait et parfois ses pointes de flèche. Le contour sert à délimiter la forme et à la distinguer du fond.")
bullet("Contour discret : utile pour les rectangles de contenu")
bullet("Contour épais : peut attirer l'attention, mais ne doit pas dominer le texte")
bullet("Aucun contour : convient à certaines formes de présentation, si leurs limites restent faciles à voir")
bullet("Ligne pointillée : peut représenter une limite, une zone provisoire ou une relation secondaire, à condition de l'expliquer dans le schéma")
title("5. Effets de forme", 2)
para("Les effets de forme peuvent ajouter une ombre, une réflexion, une lueur, des bords adoucis ou un effet de relief, selon la version. Ils donnent de la profondeur, mais ne sont pas indispensables. Dans un document de cours ou un rapport, une forme simple avec une bonne couleur et un contour propre est souvent plus professionnelle qu'une forme chargée d'effets.")
title("6. Ajouter et formater du texte dans une forme", 2)
for text in [
    "Sélectionnez la forme.",
    "Cliquez avec le bouton droit et choisissez Ajouter du texte, ou commencez à saisir si Word permet directement l'édition dans cette forme.",
    "Écrivez un texte court : titre, étape, mot-clé ou consigne.",
    "Sélectionnez le texte et utilisez Accueil pour régler la police, la taille, le gras, la couleur et l'alignement.",
    "Dans Format, utilisez Aligner le texte ou Orientation du texte si ces commandes sont disponibles.",
    "Ajustez la taille de la forme pour que le texte ne soit ni coupé ni trop serré."
]:
    numbered(text)
para("Le texte doit expliquer la fonction de la forme, et non répéter inutilement le titre du document. Une flèche peut contenir « Étape 2 », un rectangle « Vérifier les données » et une bulle une courte remarque.")
title("7. Déplacer, redimensionner, pivoter et modifier la forme", 2)
bullet("Déplacer : placez le pointeur sur le bord de la forme jusqu'à obtenir le curseur de déplacement, puis faites glisser. Évitez de tirer sur une poignée, car cela redimensionnerait l'objet")
bullet("Redimensionner : tirez une poignée de taille. Utilisez une poignée d'angle pour conserver plus facilement les proportions")
bullet("Pivoter : faites glisser la poignée circulaire au-dessus de la forme. La rotation est utile pour orienter une flèche, mais évitez les angles qui rendent le texte difficile à lire")
bullet("Modifier les points : certaines formes libres permettent de déplacer leurs points de contour afin de changer leur silhouette")
bullet("Changer la forme : Format > Modifier la forme, lorsque cette commande existe, permet de remplacer la forme actuelle par une autre tout en conservant parfois son format")
title("8. Organiser plusieurs formes : position, ordre et alignement", 2)
para("Lorsque plusieurs formes se chevauchent, Word les place sur des couches. Une forme peut être devant une autre ou derrière elle. Les commandes Avancer, Reculer, Mettre au premier plan et Envoyer à l'arrière-plan modifient cet ordre. Elles sont essentielles pour créer un schéma composé d'un fond, de blocs et de flèches.")
bullet("Position : choisir une position prédéfinie sur la page, lorsque l'habillage le permet")
bullet("Habillage : régler la relation entre l'objet et le texte du document")
bullet("Avancer / Reculer : déplacer l'objet d'une couche vers l'avant ou l'arrière")
bullet("Aligner : aligner plusieurs objets à gauche, au centre, à droite, en haut ou en bas")
bullet("Distribuer : répartir plusieurs objets à intervalles égaux, horizontalement ou verticalement")
bullet("Grouper : réunir plusieurs objets sélectionnés pour les déplacer ou les redimensionner ensemble. Le groupement peut être indisponible si certains objets sont alignés sur le texte")
bullet("Dissocier : séparer un groupe afin de modifier un objet individuellement")
para("Pour sélectionner plusieurs formes, maintenez Ctrl et cliquez successivement sur leurs contours, ou utilisez le volet de sélection. Après sélection, utilisez Aligner et Distribuer pour obtenir une composition régulière. L'alignement est plus fiable que le déplacement à l'œil.")
title("9. Connecteurs et schémas", 2)
para("Pour représenter un processus, utilisez des formes simples et des connecteurs. Un connecteur peut rester attaché aux points de connexion des formes : lorsque vous déplacez les blocs, la ligne suit leur relation. Une ligne ordinaire peut, au contraire, ne pas rester attachée. Pour un organigramme, préférez donc les connecteurs proposés dans la galerie.")
para("Exemple de logique : Début → Saisir les informations → Vérifier → Décision ? → Enregistrer ou Corriger. Utilisez un rectangle pour une action, un losange pour une décision et des flèches pour montrer le sens de lecture. Les conventions doivent être cohérentes dans tout le schéma.")
title("10. Erreurs fréquentes et solutions", 2)
bullet("La forme se déforme : utilisez les poignées d'angle ou la commande de taille et vérifiez les proportions")
bullet("La forme se déplace avec le texte : vérifiez l'option d'habillage et l'ancre de l'objet")
bullet("Le texte est invisible : vérifiez la couleur, le contraste, la taille et les marges internes de la forme")
bullet("Une forme passe derrière une autre : sélectionnez-la et utilisez Avancer ou Mettre au premier plan")
bullet("Les formes ne sont pas alignées : sélectionnez-les ensemble, puis utilisez Aligner et Distribuer")
bullet("Impossible de grouper : vérifiez que les objets ne sont pas tous réglés sur Aligné sur le texte")
bullet("Le schéma est trop décoratif : réduisez le nombre de couleurs, d'effets et de types de formes")
title("Atelier guidé — Créer une couverture de rapport avec une forme", 1)
para("Cet atelier reprend le principe de la capture 14. Il vise à vous rendre autonome dans la création et la mise en forme d'une forme.")
for text in [
    "Créez un document Word et placez le curseur sur une page vierge.",
    "Ouvrez Insertion > Formes et choisissez une flèche pleine ou une forme de bannière adaptée à votre titre.",
    "Dessinez une forme assez grande au centre de la page, sans la faire dépasser des marges.",
    "Sélectionnez la forme et ouvrez Format.",
    "Choisissez un style simple dans la galerie, puis réglez le remplissage sur une couleur cohérente avec le document.",
    "Réglez le contour : choisissez une couleur discrète ou aucun contour si la forme reste bien délimitée.",
    "Ajoutez le texte « RAPPORT DE FORMATION » ou un titre de votre choix.",
    "Sélectionnez le texte et appliquez une police lisible, une taille adaptée, un contraste élevé et un alignement équilibré.",
    "Utilisez Position et Habillage pour placer l'objet sans perturber les autres éléments de la page.",
    "Enregistrez le document, puis vérifiez l'aperçu avant impression."
]:
    numbered(text)
title("Atelier avancé — Réaliser un schéma de procédure", 1)
for text in [
    "Insérez trois rectangles : « Ouvrir Word », « Créer le document » et « Enregistrer ».",
    "Insérez un losange entre les étapes pour représenter une vérification : « Le document est-il correct ? ».",
    "Ajoutez des connecteurs avec flèches entre les formes, dans le sens de lecture.",
    "Appliquez un style commun aux rectangles et une couleur distincte au losange, sans multiplier les couleurs.",
    "Sélectionnez les blocs et utilisez Aligner puis Distribuer pour les espacer régulièrement.",
    "Vérifiez que les flèches touchent les formes et que le schéma peut être lu de haut en bas ou de gauche à droite.",
    "Enregistrez le travail et demandez à une autre personne de suivre le schéma sans explication orale."
]:
    numbered(text)
title("Contrôle des compétences", 1)
for text in [
    "À quoi sert la commande Insertion > Formes ?",
    "Quelle différence existe entre une poignée de taille et une poignée jaune d'ajustement ?",
    "Comment conserver les proportions d'un carré ou d'un cercle pendant le dessin ?",
    "À quoi servent Remplissage de forme et Contour de forme ?",
    "Comment ajouter un titre à l'intérieur d'une forme ?",
    "Quelle commande permet de placer une forme devant une autre ?",
    "Pourquoi utilise-t-on Aligner et Distribuer ?",
    "Quelle différence existe entre une ligne simple et un connecteur dans un schéma ?",
    "Pourquoi faut-il limiter les couleurs et les effets dans un rapport professionnel ?"
]:
    bullet("☐ " + text)
title("Synthèse — Ce qu'un utilisateur doit maîtriser", 1)
para("Vous savez maintenant insérer une image depuis un dossier, reconnaître les familles de formes, dessiner un objet, comprendre ses poignées, modifier sa taille et son orientation, régler son remplissage et son contour, ajouter du texte, organiser plusieurs objets et construire un schéma. La règle professionnelle est simple : chaque image ou forme doit aider le lecteur à comprendre une information. La décoration ne doit jamais prendre le dessus sur le message.")
doc.save(FILE)
print("Leçon Images et Formes (captures 12 à 14) ajoutée au module Word.")
