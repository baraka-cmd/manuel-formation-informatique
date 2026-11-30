from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

ROOT = Path(__file__).resolve().parents[2]
FILE = ROOT / "document-word" / "Formation-Microsoft-Word.docx"
doc = Document(FILE)

def heading(text, level=1):
    doc.add_heading(text, level=level)

def paragraph(text):
    doc.add_paragraph(text)

def bullet(text):
    doc.add_paragraph(text, style="List Bullet")

def step(text):
    doc.add_paragraph(text, style="List Number")

def screenshot(filename, caption):
    path = ROOT / "word" / filename
    if not path.exists():
        raise FileNotFoundError(f"Capture manquante : {path}")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(path), width=Cm(16))
    c = doc.add_paragraph(caption)
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in c.runs:
        run.italic = True
        run.font.name = "Poppins"
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(100, 116, 139)

doc.add_page_break()
heading("MODULE 6 — En-têtes, pieds de page et pagination", 0)
paragraph("Un document professionnel ne se limite pas au texte placé au milieu de la page. Il peut aussi comporter des informations répétées en haut et en bas de chaque page : nom de l'établissement, titre du rapport, année académique, nom de l'auteur, numéro de page ou indication de chapitre. Word propose des zones spéciales pour gérer ces éléments de manière cohérente et automatique.")
paragraph("Dans ce module, nous allons apprendre à distinguer l'en-tête, le pied de page et le numéro de page. Nous verrons comment insérer un modèle, le personnaliser, choisir l'emplacement de la pagination et modifier son format sans numéroter les pages manuellement.")

heading("Leçon 12 — Comprendre et insérer un en-tête", 1)
screenshot("15.png", "Capture 15 — Galerie des modèles d'en-tête accessible depuis Insertion > En-tête.")
heading("1. Qu'est-ce qu'un en-tête ?", 2)
paragraph("L'en-tête est une zone réservée dans la partie supérieure de la page, au-dessus de la zone principale du texte. Elle est distincte du corps du document. Lorsqu'un en-tête est inséré dans une section, Word le reproduit automatiquement sur les pages de cette section, selon les réglages choisis.")
paragraph("Imaginez un rapport de stage de 25 pages. Si le titre « Rapport de stage » doit apparaître en haut de chaque page, il serait pénible de le retaper 25 fois. L'en-tête permet de saisir cette information une seule fois et de la faire apparaître de manière régulière.")
heading("2. À quoi sert-il dans un document professionnel ?", 2)
bullet("Identifier le document : titre court, nom du projet ou sujet du rapport.")
bullet("Identifier l'auteur ou l'organisation : établissement, service, entreprise ou nom de l'auteur.")
bullet("Renforcer la présentation : ajouter un logo discret ou une ligne de séparation.")
bullet("Aider le lecteur à se repérer : afficher le chapitre ou une rubrique, si le document le nécessite.")
paragraph("Un en-tête doit rester sobre. Il ne faut pas y placer un long paragraphe, des informations confidentielles inutiles ou une décoration qui prend trop de place. Son rôle est d'orienter le lecteur, pas de remplacer le titre de la page.")
heading("3. Découvrir la galerie des en-têtes", 2)
paragraph("Dans la capture, le bouton En-tête de l'onglet Insertion ouvre une galerie de modèles prédéfinis. On y voit notamment des présentations vides, à plusieurs colonnes ou avec une bande graphique. Les zones portant l'indication « Tapez ici » sont des espaces prévus pour recevoir le contenu.")
paragraph("La galerie est un point de départ : choisir un modèle ne signifie pas que le texte proposé est obligatoire. Il peut être remplacé par les informations adaptées à votre document. Les modèles peuvent aussi différer selon la version de Word et la configuration de l'application.")
heading("4. Procédure : insérer et personnaliser un en-tête", 2)
for text in [
    "Ouvrez le document Word et vérifiez qu'il est enregistré.",
    "Cliquez sur l'onglet Insertion dans le ruban.",
    "Dans le groupe En-tête et pied de page, cliquez sur En-tête.",
    "Parcourez la galerie et choisissez un modèle simple, adapté à votre document. Pour commencer, un modèle vide ou discret est recommandé.",
    "Word ouvre la zone supérieure de la page en mode édition de l'en-tête. Cliquez dans la zone prévue ou dans le texte indicatif.",
    "Remplacez le texte du modèle par une information réelle, par exemple « Rapport de stage — Service informatique ».",
    "Mettez le texte en forme avec modération : police lisible, taille raisonnable, alignement cohérent.",
    "Cliquez sur Fermer l'en-tête et le pied de page, ou double-cliquez dans le corps du document pour revenir à la rédaction."
]:
    step(text)
paragraph("Lorsque l'en-tête est en cours de modification, Word affiche généralement un onglet contextuel de création ou de conception de l'en-tête et du pied de page. Cet onglet n'est visible que pendant cette opération. Il contient des options spécifiques comme la première page différente, les pages paires et impaires différentes, ainsi que la navigation entre l'en-tête et le pied de page.")
heading("5. Comprendre les options de répétition", 2)
paragraph("Par défaut, le même en-tête est répété sur les pages d'une même section. Il existe toutefois des réglages utiles :")
bullet("Première page différente : permet de laisser la page de couverture sans en-tête ou avec un en-tête particulier.")
bullet("Pages paires et impaires différentes : permet par exemple d'afficher un contenu à gauche et un autre à droite dans un livre imprimé recto-verso.")
bullet("Lier au précédent : relie l'en-tête de la section actuelle à celui de la section précédente. Si cette option est active, une modification peut se répercuter dans les deux sections.")
paragraph("Attention : les sections sont différentes des simples pages. Pour commencer, il est préférable de créer un en-tête identique dans tout le document et de découvrir les sections plus tard, lorsque l'on souhaite des mises en page différentes.")
heading("6. Erreurs fréquentes et conseils", 2)
bullet("Ne tapez pas le même titre dans le haut de chaque page : utilisez l'en-tête.")
bullet("Ne confondez pas la marge supérieure avec l'en-tête : la marge est un réglage de mise en page, l'en-tête est une zone de contenu.")
bullet("Ne choisissez pas un modèle trop décoratif si le document est un rapport scolaire ou administratif.")
bullet("Ne supprimez pas le contenu du corps du document en pensant être dans l'en-tête : vérifiez la zone active et l'indication affichée par Word.")
bullet("Si l'en-tête semble absent sur une page, vérifiez les options Première page différente, pages paires/impaires et les paramètres de section.")

heading("Leçon 13 — Comprendre et insérer un pied de page", 1)
screenshot("16.png", "Capture 16 — Galerie des pieds de page : modèles, exemples et commandes de modification ou de suppression.")
heading("1. Qu'est-ce qu'un pied de page ?", 2)
paragraph("Le pied de page est une zone spéciale située dans la partie inférieure de la page, à l'intérieur de la zone de mise en page. Comme l'en-tête, il peut être répété automatiquement sur plusieurs pages. Il est souvent utilisé pour les numéros de page, les références du document, la date, le nom de l'auteur ou le nom de l'établissement.")
paragraph("Retenez cette distinction : l'en-tête se trouve en haut ; le pied de page se trouve en bas. Les deux sont séparés du texte principal et sont conçus pour accueillir des informations régulières.")
heading("2. Lire la galerie de pieds de page", 2)
paragraph("La capture 16 présente la galerie qui s'ouvre lorsque l'on clique sur Pied de page dans l'onglet Insertion. Les aperçus montrent différents styles : texte simple, plusieurs zones, bande décorative ou emplacement de pagination. Certaines zones de modèle indiquent « Tapez ici » : elles sont des champs de remplacement à personnaliser.")
paragraph("En bas de la galerie, Word propose également des commandes telles que Modifier le pied de page et Supprimer le pied de page. Modifier permet d'entrer dans la zone pour travailler sur son contenu. Supprimer retire le pied de page de la configuration concernée. Il faut donc vérifier avant de supprimer, surtout si le pied de page contient déjà une pagination ou une référence importante.")
heading("3. Insérer et modifier un pied de page", 2)
for text in [
    "Placez-vous dans le document et ouvrez l'onglet Insertion.",
    "Cliquez sur Pied de page.",
    "Choisissez un modèle simple dans la galerie, ou sélectionnez Modifier le pied de page pour créer votre propre présentation.",
    "Cliquez dans la zone du pied de page et saisissez le texte voulu, par exemple « Complexe scolaire — Année de formation ».",
    "Si nécessaire, utilisez les tabulations ou les zones du modèle pour placer une information à gauche, au centre ou à droite.",
    "Appliquez une mise en forme discrète et vérifiez que le texte ne gêne pas la lecture.",
    "Fermez le mode d'édition de l'en-tête et du pied de page."
]:
    step(text)
heading("4. Le pied de page et les numéros", 2)
paragraph("Le pied de page est un emplacement fréquent pour la pagination, mais ce n'est pas une obligation. Word peut placer les numéros en haut, en bas, dans les marges ou à la position du curseur. La capture suivante montre précisément la commande dédiée à la numérotation.")
heading("5. Conseil de mise en page", 2)
paragraph("Dans un rapport, un pied de page efficace peut comporter une référence courte à gauche et le numéro de page à droite. Évitez d'y accumuler trop d'éléments. Gardez une taille de texte légèrement inférieure au texte principal, mais suffisamment grande pour être lisible à l'impression.")

heading("Leçon 14 — Insérer automatiquement les numéros de page", 1)
screenshot("17.png", "Capture 17 — Menu Numéro de page : choix de l'emplacement, styles de numérotation, format et suppression.")
heading("1. Pourquoi numéroter les pages ?", 2)
paragraph("La numérotation permet au lecteur de retrouver rapidement une page, de citer une partie du document et de vérifier l'ordre des feuilles après impression. Elle est indispensable dans les rapports longs, les mémoires, les manuels, les dossiers administratifs et les documents qui comportent une table des matières.")
paragraph("Une pagination correcte doit être automatique. Si vous écrivez vous-même « Page 1 », « Page 2 », « Page 3 », le numéro ne se mettra pas à jour lorsque vous ajouterez ou supprimerez du texte. Word utilise des champs qui calculent et affichent les numéros.")
heading("2. Comprendre les choix du menu", 2)
paragraph("Dans la capture 17, le menu Numéro de page présente plusieurs catégories :")
bullet("Haut de page : insère le numéro dans la zone supérieure.")
bullet("Bas de page : insère le numéro dans le pied de page.")
bullet("Marges de la page : place le numéro dans une zone latérale prévue par le modèle.")
bullet("Position actuelle : insère le numéro à l'endroit où se trouve le curseur, dans une zone d'en-tête ou de pied de page déjà ouverte.")
bullet("Format des numéros de page : permet de choisir la forme des numéros et les paramètres de départ.")
bullet("Supprimer les numéros de page : retire la pagination automatique de la configuration concernée.")
paragraph("Les aperçus « Numéro normal 1 », « Numéro normal 2 » et « Numéro normal 3 » représentent généralement des placements différents, par exemple à gauche, au centre ou à droite. Les modèles décoratifs, comme un numéro dans un cercle, changent l'apparence mais conservent le principe du champ automatique.")
heading("3. Procédure : ajouter les numéros de page", 2)
for text in [
    "Cliquez sur Insertion.",
    "Ouvrez Numéro de page dans le groupe En-tête et pied de page.",
    "Choisissez l'emplacement souhaité : pour un document classique, Bas de page est souvent un choix pratique.",
    "Dans la galerie, sélectionnez un style simple et lisible, par exemple un numéro aligné à droite ou au centre.",
    "Word insère le champ de pagination et l'affiche dans la zone sélectionnée.",
    "Parcourez quelques pages du document pour vérifier que le numéro apparaît et progresse correctement.",
    "Fermez le mode d'édition de l'en-tête et du pied de page."
]:
    step(text)
paragraph("Vous n'avez pas besoin de saisir les numéros un par un. Le champ inséré par Word se met à jour automatiquement lors de l'ajout, de la suppression ou du déplacement de pages.")
heading("4. Première page sans numéro visible", 2)
paragraph("Dans certains documents, la couverture ne doit pas afficher de numéro, alors que les pages suivantes doivent être numérotées. Pour cela, ouvrez l'en-tête ou le pied de page, puis activez l'option Première page différente. Le numéro de la première page peut alors être supprimé de cette première page sans effacer la pagination des pages suivantes.")
paragraph("Il faut distinguer deux situations : masquer le numéro sur la couverture et commencer la numérotation à une valeur différente. La première se règle avec Première page différente ; la seconde se règle dans Format des numéros de page.")
heading("5. Modifier le format ou le point de départ", 2)
paragraph("La commande Format des numéros de page ouvre une boîte de dialogue. La capture 18 montre ses principaux réglages. Elle permet de choisir la présentation numérique et de déterminer si la numérotation continue celle de la section précédente ou commence à une valeur précise.")
heading("Leçon 15 — Régler le format de numérotation", 1)
screenshot("18.png", "Capture 18 — Boîte de dialogue Format des numéros de page : format numérique, options de chapitre et continuité ou début de numérotation.")
heading("1. Les formats disponibles", 2)
paragraph("La liste Format de la numérotation permet de choisir la manière d'afficher les numéros. Le format le plus courant est 1, 2, 3… D'autres formats existent, comme les chiffres romains i, ii, iii… ou les lettres a, b, c… et A, B, C…. Le choix dépend du type de document et des consignes de présentation.")
bullet("1, 2, 3… : format courant pour les rapports, dossiers et manuels.")
bullet("i, ii, iii… : parfois utilisé pour les pages préliminaires, selon les règles de l'établissement.")
bullet("A, B, C… ou a, b, c… : utile dans certains documents spécialisés, mais moins courant pour un rapport ordinaire.")
paragraph("Le changement de format modifie l'affichage des champs de pagination. Il ne transforme pas le document en texte ordinaire et ne nécessite pas de retaper les numéros.")
heading("2. Numéro de chapitre : comprendre avant d'activer", 2)
paragraph("La boîte de dialogue propose une option pour inclure le numéro de chapitre. Cette fonction peut afficher une pagination composée, par exemple 2-1, 2-2, 2-3, pour indiquer les pages du chapitre 2. Elle dépend toutefois d'une structure de titres et de styles de chapitre correctement configurée. Il ne suffit pas de taper un titre en gras : les titres de chapitre doivent utiliser les styles appropriés et une numérotation structurée.")
paragraph("Pour un débutant, nous conseillons de ne pas activer cette option tant que les chapitres ne sont pas organisés avec des styles Word et une numérotation cohérente.")
heading("3. Continuer la section précédente ou recommencer", 2)
paragraph("Dans la partie Numérotation des pages, deux choix sont essentiels :")
bullet("À la suite de la section précédente : Word poursuit la numérotation déjà commencée. C'est le réglage habituel lorsque le document doit former une suite continue.")
bullet("À partir de : vous indiquez le numéro de départ, par exemple 1. Ce choix sert lorsque la nouvelle section doit recommencer la pagination ou suivre une règle particulière.")
paragraph("Une section est une partie du document qui peut posséder ses propres paramètres de page, d'en-tête, de pied de page et de numérotation. Elle se crée notamment avec un saut de section. Ne confondez pas le saut de page, qui passe simplement à la page suivante, et le saut de section, qui permet de modifier certaines règles de mise en page.")
heading("4. Exemple pédagogique : rapport de stage", 2)
paragraph("Supposons un rapport comprenant une couverture, une table des matières et trois chapitres. Une organisation possible, selon les consignes de l'établissement, serait :")
bullet("Couverture : aucun numéro visible.")
bullet("Pages préliminaires : numérotation romaine si le règlement le demande.")
bullet("Corps du rapport : numérotation 1, 2, 3… à partir de l'introduction.")
paragraph("Cette organisation nécessite parfois plusieurs sections et des réglages de liaison. Pour un premier exercice, commencez par un document de trois pages numérotées de 1 à 3. Ensuite, entraînez-vous à masquer le numéro sur la première page. La gestion de plusieurs sections sera approfondie après la maîtrise des bases.")
heading("5. Dépannage de la pagination", 2)
bullet("Tous les numéros affichent 1 : vérifiez si chaque page appartient à une section distincte et si la numérotation est réglée sur « À partir de 1 » au lieu de continuer.")
bullet("Le numéro disparaît sur toutes les pages : vous avez peut-être supprimé le champ dans un pied de page lié ou supprimé la pagination de la section.")
bullet("La couverture affiche un numéro : activez Première page différente et vérifiez le pied de page de première page.")
bullet("Les pages suivantes ne continuent pas : vérifiez le réglage « À la suite de la section précédente » et la liaison entre sections.")
bullet("Le numéro est trop près du bord : ajustez la position du pied de page ou les marges dans les paramètres de mise en page, sans déplacer le champ avec des espaces répétées.")
bullet("Les numéros ne s'actualisent pas immédiatement à l'écran : sélectionnez le document et actualisez les champs, ou ouvrez l'aperçu avant impression pour vérifier le résultat.")

heading("Atelier pratique — Préparer un rapport propre et paginé", 1)
paragraph("Objectif : créer une présentation répétée sur les pages d'un petit rapport et ajouter une pagination automatique.")
heading("Étape A — Créer l'en-tête", 2)
for text in [
    "Ouvrez un document vierge et saisissez un titre de rapport sur la première page.",
    "Insérez un en-tête simple.",
    "Écrivez « Rapport de stage — Informatique ».",
    "Vérifiez que le texte apparaît sur les pages suivantes."
]:
    step(text)
heading("Étape B — Créer le pied de page", 2)
for text in [
    "Insérez un pied de page sobre.",
    "Ajoutez une référence courte, par exemple le nom de l'établissement ou l'année de formation.",
    "Vérifiez que le pied de page reste discret et ne touche pas le texte principal."
]:
    step(text)
heading("Étape C — Ajouter la pagination", 2)
for text in [
    "Choisissez Insertion > Numéro de page > Bas de page.",
    "Sélectionnez un style simple.",
    "Ajoutez deux pages supplémentaires avec Ctrl+Entrée ou en poursuivant le texte.",
    "Vérifiez que les numéros se suivent automatiquement.",
    "Activez Première page différente et observez le résultat sur la couverture."
]:
    step(text)
heading("Vérification des acquis", 1)
for q in [
    "Expliquez avec vos propres mots la différence entre l'en-tête et le pied de page.",
    "Pourquoi faut-il utiliser la commande Numéro de page au lieu de taper les numéros manuellement ?",
    "Citez trois emplacements possibles pour une pagination dans Word.",
    "À quoi sert l'option Première page différente ?",
    "Quelle différence existe entre continuer la numérotation et commencer à partir d'un numéro choisi ?",
    "Pourquoi faut-il faire attention aux sections lorsque la pagination change au milieu d'un document ?"
]:
    bullet(q)
heading("À retenir", 1)
paragraph("L'en-tête est la zone supérieure ; le pied de page est la zone inférieure. Ces deux zones permettent de répéter des informations utiles sur les pages d'un document. La pagination doit être insérée avec la commande Numéro de page afin que Word calcule et actualise les numéros automatiquement. Le format, l'emplacement, le point de départ et les options de première page se règlent depuis les commandes de l'onglet Insertion et les outils contextuels de l'en-tête et du pied de page.")
paragraph("Bonne pratique professionnelle : utilisez des éléments courts, lisibles et cohérents. Vérifiez toujours le document dans l'aperçu avant impression, car un en-tête ou un pied de page bien configuré contribue à la qualité finale du rapport.")

doc.save(FILE)
print(f"Leçons 12 à 15 ajoutées à : {FILE}")
