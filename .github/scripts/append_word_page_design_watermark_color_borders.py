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
heading("MODULE 7 — Décorer et personnaliser les pages", 0)
paragraph("Dans cette partie, nous apprenons à donner à une page une identité visuelle grâce aux outils de l'onglet Création : filigrane, couleur de page et bordures. Ces commandes agissent sur l'apparence générale de la page, et non sur la mise en forme d'un seul mot ou paragraphe. Elles doivent être utilisées avec discernement : une page agréable est une page qui reste lisible, équilibrée et adaptée à son objectif.")
paragraph("Les captures 19 à 23 proviennent de l'interface française de Word. Selon la version installée, certains noms ou l'emplacement de commandes peuvent légèrement varier. Dans les versions récentes, les commandes se trouvent généralement dans l'onglet Création, groupe Arrière-plan de la page.")
heading("Leçon 16 — Découvrir les outils de création de page", 1)
screenshot("19.PNG", "Capture 19 — Onglet Création : thèmes, couleurs, polices, filigrane, couleur de page et bordures.")
heading("1. Comprendre l'onglet Création", 2)
paragraph("L'onglet Création regroupe des outils qui harmonisent et personnalisent l'apparence du document. La capture montre plusieurs groupes : Thèmes, mise en forme du document, espacement des paragraphes, effets et Arrière-plan de la page.")
paragraph("Un thème est un ensemble cohérent de choix graphiques — couleurs, polices et effets — qui aide à donner une apparence uniforme à tout le document. Il ne faut pas confondre un thème avec un filigrane ou une couleur de page : le thème organise le style global, tandis que les commandes d'arrière-plan modifient des éléments visuels précis de la page.")
heading("2. Les trois commandes étudiées", 2)
bullet("Filigrane : place un texte ou une image très discrète derrière le contenu, souvent pour indiquer le statut ou l'origine du document.")
bullet("Couleur de page : applique une couleur ou un effet de fond à la page. Cette option peut être utile pour une affiche ou une page de présentation, mais doit être prudente dans un document de travail.")
bullet("Bordures de page : ajoute un cadre autour de la page, simple, ombré, en relief ou décoratif")
paragraph("Ces outils sont accessibles dans le groupe Arrière-plan de la page. Les menus déroulants s'ouvrent en cliquant sur la commande ou sur sa petite flèche. Un clic sur une couleur ou un modèle peut appliquer immédiatement le réglage : prenez le temps d'observer le résultat et d'utiliser Annuler si l'effet ne convient pas.")

heading("Leçon 17 — Le filigrane : signification, modèles et personnalisation", 1)
screenshot("20.png", "Capture 20 — Galerie Filigrane : modèles Brouillon et Exemple, filigrane personnalisé et suppression.")
heading("1. Qu'est-ce qu'un filigrane ?", 2)
paragraph("Un filigrane est un texte ou une image placée en arrière-plan d'une page, de manière à rester visible sans empêcher la lecture du contenu principal. Il est généralement pâle, transparent ou estompé. Dans Word, le filigrane est souvent utilisé pour communiquer une indication qui concerne le document entier.")
paragraph("Exemples professionnels :")
bullet("BROUILLON : le document est encore en préparation et n'est pas une version définitive.")
bullet("CONFIDENTIEL : le contenu doit être traité avec discrétion et selon les règles de l'organisation")
bullet("EXEMPLE : le document sert d'illustration ou de modèle")
bullet("Le nom ou le logo d'une institution : pour identifier visuellement une publication, lorsque les règles d'utilisation du logo l'autorisent")
paragraph("Le filigrane ne constitue pas une protection technique. Écrire « CONFIDENTIEL » en arrière-plan ne chiffre pas le fichier, ne bloque pas la copie et ne remplace pas les autorisations d'accès. Il s'agit d'une indication visuelle, pas d'un mécanisme de sécurité.")
heading("2. Lire la galerie de la capture 20", 2)
paragraph("La galerie présente des modèles préétablis, comme BROUILLON et EXEMPLE, avec plusieurs orientations. Le modèle diagonal traverse la page en biais ; le modèle horizontal place le texte parallèlement au bord supérieur. La galerie propose également Filigrane personnalisé et Supprimer le filigrane.")
paragraph("Un modèle prêt à l'emploi est rapide, mais il peut ne pas correspondre à votre besoin. Le filigrane personnalisé permet de choisir le texte ou l'image, la police, la taille, la couleur, la transparence et l'orientation.")
heading("3. Insérer un filigrane prédéfini", 2)
for text in [
    "Ouvrez le document et vérifiez que vous travaillez dans le bon fichier.",
    "Cliquez sur l'onglet Création.",
    "Dans le groupe Arrière-plan de la page, cliquez sur Filigrane.",
    "Observez les modèles proposés et lisez leur libellé.",
    "Cliquez sur un modèle adapté, par exemple BROUILLON, si le document est réellement un brouillon.",
    "Examinez plusieurs pages : le filigrane est normalement répété dans la zone de page concernée.",
    "Si l'effet est trop marqué ou inapproprié, utilisez Annuler (Ctrl+Z) ou ouvrez de nouveau Filigrane pour le remplacer ou le supprimer."
]:
    step(text)
heading("4. Quand faut-il employer un filigrane ?", 2)
paragraph("Le filigrane est pertinent lorsqu'il apporte une information utile au lecteur et qu'il ne perturbe pas le contenu. Dans un document destiné à être remis officiellement, évitez de conserver « BROUILLON » ou « EXEMPLE » par erreur. Pour un rapport final, un filigrane décoratif n'est pas toujours nécessaire.")
heading("Leçon 18 — Créer un filigrane personnalisé", 1)
screenshot("21.PNG", "Capture 21 — Boîte de dialogue Filigrane imprimé : options d'image ou de texte, transparence et disposition.")
heading("1. Comprendre la boîte de dialogue", 2)
paragraph("La capture 21 montre la fenêtre Filigrane imprimé. Elle permet de choisir entre Pas de filigrane, Image en filigrane et Texte en filigrane. Ces options sont exclusives : on choisit le type de filigrane que l'on souhaite configurer.")
heading("2. Filigrane de type texte", 2)
paragraph("Lorsque Texte en filigrane est sélectionné, plusieurs paramètres deviennent disponibles :")
bullet("Langue : définit la langue associée au texte ou à certains paramètres de saisie")
bullet("Texte : permet de choisir une mention ou de saisir un message personnel, par exemple « DOCUMENT DE TRAVAIL »")
bullet("Police : détermine la forme des caractères. Une police simple et claire est préférable")
bullet("Taille : règle la dimension du texte. Auto adapte généralement la taille au modèle ; une taille précise permet un contrôle plus direct")
bullet("Couleur : définit la teinte du texte. Une couleur claire est souvent préférable pour ne pas concurrencer le texte principal")
bullet("Translucide : rend le filigrane plus discret. Il est recommandé de conserver cette option lorsque le document doit rester facile à lire")
bullet("Disposition : Diagonale ou Horizontale. La diagonale est visible sur la page ; l'horizontale est plus discrète et structurée")
heading("3. Créer un filigrane texte étape par étape", 2)
for text in [
    "Ouvrez Création > Filigrane > Filigrane personnalisé.",
    "Dans la fenêtre, sélectionnez Texte en filigrane.",
    "Choisissez la langue si nécessaire.",
    "Dans la liste Texte, sélectionnez une mention proposée ou saisissez votre propre texte.",
    "Choisissez une police lisible ; évitez une typographie trop fantaisiste.",
    "Réglez la taille sur Auto pour commencer, puis ajustez si le texte est trop petit ou trop grand.",
    "Choisissez une couleur claire et laissez Translucide activé pour préserver la lecture.",
    "Sélectionnez Diagonale ou Horizontale selon l'objectif.",
    "Cliquez sur Appliquer pour observer le résultat sans fermer la fenêtre, si ce bouton est disponible, puis sur OK pour valider."
]:
    step(text)
heading("4. Filigrane de type image", 2)
paragraph("L'option Image en filigrane permet d'utiliser une image, par exemple un logo. Le bouton Sélectionner une image ouvre le choix de la source : fichier sur l'ordinateur ou une source proposée par la version de Word. Sélectionnez une image dont vous avez le droit d'utiliser le contenu et qui reste suffisamment simple pour ne pas gêner le texte.")
bullet("Échelle : règle la taille de l'image ; Auto est un bon point de départ")
bullet("Estompée : atténue l'image afin qu'elle reste en arrière-plan. Si le logo devient trop pâle, testez le réglage, mais gardez le texte lisible")
paragraph("Après insertion, examinez le document en affichage normal et dans l'aperçu avant impression. Un logo riche en détails ou très contrasté peut rendre certaines lignes difficiles à lire.")
heading("5. Modifier ou supprimer le filigrane", 2)
paragraph("Pour remplacer un filigrane, choisissez un autre modèle ou ouvrez Filigrane personnalisé et modifiez ses paramètres. Pour le retirer, utilisez Création > Filigrane > Supprimer le filigrane. Contrôlez ensuite les pages du document, en particulier si celui-ci comporte plusieurs sections ou des mises en page différentes.")
heading("6. Erreurs fréquentes", 2)
bullet("Utiliser un filigrane sombre qui rend le texte difficile à lire")
bullet("Laisser BROUILLON dans une version finale")
bullet("Confondre filigrane et protection du document")
bullet("Insérer un logo flou, trop grand ou non autorisé")
bullet("Oublier de vérifier les pages après l'application")

heading("Leçon 19 — La couleur de page : choisir un arrière-plan", 1)
screenshot("22.png", "Capture 22 — Menu Couleur de page : couleurs du thème, couleurs standard, aucune couleur, autres couleurs et motifs ou textures.")
heading("1. À quoi sert la couleur de page ?", 2)
paragraph("La commande Couleur de page permet de modifier l'arrière-plan des pages du document. Elle peut être utile pour une page de couverture, une invitation, une fiche pédagogique ou une brochure. Pour un rapport académique ou administratif, le fond blanc demeure généralement le plus confortable à lire et le plus économique à imprimer.")
paragraph("La couleur de page n'est pas la couleur du texte. La couleur du texte se règle dans les outils de police ; la couleur de page se règle dans Création > Couleur de page.")
heading("2. Lire les choix du menu", 2)
bullet("Couleurs du thème : palette harmonisée avec le thème du document. Les nuances permettent de choisir une couleur forte ou plus claire")
bullet("Couleurs standard : sélection rapide de couleurs courantes")
bullet("Aucune couleur : revient à un arrière-plan sans couleur appliquée, généralement blanc à l'écran et sur la page classique")
bullet("Autres couleurs : ouvre une fenêtre pour sélectionner une couleur plus précise")
bullet("Motifs et textures : permet, selon la version, d'appliquer des effets de dégradé, de texture, de motif ou une image d'arrière-plan")
paragraph("La capture montre une page fortement violette. Elle illustre l'effet d'une couleur intense : elle attire l'attention, mais peut devenir fatigante et consommer beaucoup d'encre si elle est imprimée. Pour un manuel, préférez une teinte très légère ou conservez le fond blanc.")
heading("3. Appliquer une couleur simple", 2)
for text in [
    "Cliquez sur l'onglet Création.",
    "Dans Arrière-plan de la page, ouvrez Couleur de page.",
    "Survolez les couleurs pour observer les aperçus, si votre version affiche cette fonction.",
    "Choisissez une couleur claire qui offre un contraste suffisant avec le texte.",
    "Vérifiez le document entier, pas seulement la page visible.",
    "Si le résultat ne convient pas, ouvrez Couleur de page et choisissez Aucune couleur."
]:
    step(text)
heading("4. Choisir une couleur personnalisée", 2)
paragraph("Avec Autres couleurs, Word propose généralement une sélection standard et une sélection personnalisée. Dans la sélection personnalisée, vous pouvez choisir une nuance dans le spectre ou saisir des valeurs colorimétriques, selon la version. Pour une charte graphique, utilisez les valeurs officielles de la couleur institutionnelle plutôt que de choisir une nuance au hasard.")
paragraph("La couleur doit respecter le contraste : un texte noir ou bleu foncé se lit bien sur un fond très clair. Un texte clair sur un fond clair, ou un texte foncé sur un fond très foncé, devient difficile à lire. Testez toujours le résultat à la taille réelle.")
heading("5. Motifs, textures et images de fond", 2)
paragraph("Les options Motifs et textures permettent de créer un fond plus élaboré. Ces effets sont adaptés à des supports visuels spécifiques, mais ils sont rarement nécessaires dans un rapport de plusieurs pages. Les textures répétées, images et dégradés peuvent réduire la lisibilité, alourdir le fichier ou donner un rendu différent à l'impression.")
bullet("Utilisez un motif très léger si le texte doit rester la priorité.")
bullet("Évitez une image de fond contenant beaucoup de détails derrière les paragraphes.")
bullet("Vérifiez les paramètres d'impression : certaines options d'impression des couleurs et images d'arrière-plan peuvent être désactivées dans Word ou le pilote d'imprimante.")
heading("6. Couleur de page et impression : précaution professionnelle", 2)
paragraph("La couleur affichée à l'écran ne garantit pas que l'imprimante reproduira exactement la même nuance. Un fond coloré sur toutes les pages peut utiliser beaucoup d'encre ou de toner. Avant d'imprimer un document long, faites un essai sur une seule page et vérifiez les paramètres d'impression. Pour une remise officielle, respectez les consignes de l'établissement.")
heading("Leçon 20 — Les bordures de page : créer un cadre adapté", 1)
screenshot("23.png", "Capture 23 — Fenêtre Bordure et trame, onglet Bordure de page : types, styles, couleur, largeur, motif et portée.")
heading("1. Définition et utilité", 2)
paragraph("Une bordure de page est un cadre appliqué autour de la page. Elle peut servir à distinguer une couverture, encadrer une fiche, embellir une invitation ou délimiter un document particulier. Elle ne doit pas être confondue avec une bordure de paragraphe ou de tableau : la bordure de page entoure la page, tandis que les autres encadrent un élément précis.")
heading("2. Découvrir les réglages de la fenêtre", 2)
paragraph("La capture 23 présente la fenêtre Bordure et trame, onglet Bordure de page. Les paramètres sont organisés en plusieurs zones :")
bullet("Type : Aucune retire le cadre ; Encadrement crée un cadre simple ; Ombre ajoute un effet d'ombre ; 3D donne un aspect en relief ; Personnalisé permet de choisir les côtés à afficher")
bullet("Style : liste de traits continus, pointillés, doubles ou d'autres formes")
bullet("Couleur : choisit la teinte de la bordure")
bullet("Largeur : définit l'épaisseur du trait. Une largeur très élevée, comme celle visible dans la capture, peut produire un cadre massif ; pour un document courant, commencez par une largeur fine")
bullet("Motif : propose des bordures décoratives illustrées. Elles sont plus adaptées aux invitations ou fiches créatives qu'aux rapports formels")
bullet("Aperçu : permet d'activer ou de désactiver chaque côté du cadre en cliquant sur les repères")
bullet("Appliquer à : détermine si la bordure concerne tout le document, une section, la première page ou une autre portée proposée")
bullet("Options : permet de régler la distance entre la bordure et le bord de la page ou le texte, selon les choix disponibles")
heading("3. Insérer une bordure simple et professionnelle", 2)
for text in [
    "Ouvrez l'onglet Création et cliquez sur Bordures de page.",
    "Dans la fenêtre Bordure et trame, vérifiez que l'onglet Bordure de page est sélectionné.",
    "Dans Type, choisissez Encadrement pour créer un cadre complet.",
    "Dans Style, choisissez un trait simple et continu.",
    "Dans Couleur, sélectionnez une teinte discrète, par exemple gris, bleu foncé ou une couleur de la charte.",
    "Dans Largeur, choisissez une épaisseur fine ; observez l'aperçu avant de valider.",
    "Dans Aperçu, vérifiez que les quatre côtés sont activés. Cliquez sur un côté pour le retirer ou le rétablir si nécessaire.",
    "Dans Appliquer à, choisissez la portée voulue, par exemple tout le document ou première page uniquement.",
    "Cliquez sur Options pour contrôler l'espacement du cadre par rapport au bord et au contenu.",
    "Validez avec OK, puis examinez les pages et l'aperçu avant impression."
]:
    step(text)
heading("4. Comprendre les types de bordure", 2)
paragraph("Encadrement est le choix le plus direct : il dessine les quatre côtés. Ombre ajoute un effet visuel qui peut convenir à une page de présentation. 3D donne un relief artificiel, souvent daté dans les documents modernes. Personnalisé permet de composer le cadre en activant seulement certains côtés. Le choix Aucune retire la bordure.")
paragraph("Le style de trait, la couleur et la largeur se combinent. Par exemple, un encadrement simple avec un trait fin et une couleur sobre donne un résultat plus professionnel qu'un cadre très épais, multicolore et décoratif.")
heading("5. Bordures décoratives : motif et largeur", 2)
paragraph("La liste Motif contient des dessins répétitifs, comme les petites pommes rouges visibles dans la capture. Ces motifs sont amusants pour une invitation ou une fiche destinée aux enfants, mais ils peuvent paraître peu adaptés à un mémoire, un rapport de stage ou une correspondance officielle.")
paragraph("La largeur règle l'épaisseur du cadre ou la taille apparente de certains motifs. N'augmentez pas la largeur au maximum sans vérifier : un cadre trop proche du texte peut réduire l'espace utile et être coupé à l'impression par les limites physiques de l'imprimante.")
heading("6. Appliquer la bordure à une page ou au document", 2)
paragraph("Le menu Appliquer à est essentiel. Il détermine la portée de la bordure. Selon la structure du document et la version de Word, vous pouvez choisir le document entier, une section, la première page ou une portée spécifique. Si le document contient plusieurs sections, une bordure peut ne pas se comporter comme prévu si la portée est mal choisie.")
paragraph("Pour encadrer uniquement une couverture, choisissez la portée correspondant à la première page si elle est proposée. Si cette option n'apparaît pas ou si le document utilise des sections, vérifiez les sauts de section et les réglages de liaison avant de modifier la bordure.")
heading("7. Options et distance du cadre", 2)
paragraph("Le bouton Options permet de contrôler la position de la bordure. Le cadre peut être mesuré à partir du bord de la page ou du texte, selon les réglages disponibles. Cette différence est importante : une bordure mesurée depuis le texte suit la zone de marge, tandis qu'une bordure mesurée depuis le bord de la page se rapproche davantage de la limite physique.")
bullet("Laissez une distance suffisante pour que le cadre ne touche ni le texte ni les éléments de pied de page.")
bullet("Tenez compte des marges et de la zone non imprimable de l'imprimante.")
bullet("Utilisez l'aperçu pour vérifier que le cadre ne coupe pas les titres, images ou numéros de page.")
heading("8. Retirer ou corriger une bordure", 2)
paragraph("Pour retirer un cadre, ouvrez Bordures de page, choisissez Aucune dans Type, puis vérifiez la portée dans Appliquer à avant de valider. Si seule une partie du cadre doit disparaître, utilisez Personnalisé et désactivez le côté correspondant dans l'aperçu.")
heading("9. Erreurs fréquentes et règles de qualité", 2)
bullet("Choisir un motif décoratif inadapté à un document officiel")
bullet("Utiliser une bordure trop épaisse qui réduit l'espace de lecture")
bullet("Oublier la portée et appliquer le cadre à toutes les pages au lieu de la couverture")
bullet("Placer le cadre trop près du bord, ce qui peut provoquer une coupure à l'impression")
bullet("Accumuler filigrane, fond coloré et bordure très décorative : ces effets se concurrencent et rendent le document chargé")
bullet("Ne pas contrôler le document dans l'aperçu avant impression")

heading("Atelier pratique — Créer une couverture sobre", 1)
paragraph("Objectif : appliquer les trois outils de manière harmonieuse sur une page de couverture, sans compromettre la lisibilité.")
heading("Partie 1 — Préparer le document", 2)
for text in [
    "Créez un document de deux pages et saisissez un titre sur la première page.",
    "Enregistrez le fichier sous le nom « Exercice - Décoration de page ».",
    "Ajoutez le nom de l'établissement et le sujet du document."
]:
    step(text)
heading("Partie 2 — Ajouter un filigrane", 2)
for text in [
    "Insérez un filigrane texte personnalisé « DOCUMENT DE FORMATION ».",
    "Choisissez une couleur claire, activez la transparence et sélectionnez une orientation discrète.",
    "Vérifiez que le titre reste parfaitement lisible."
]:
    step(text)
heading("Partie 3 — Tester la couleur de page", 2)
for text in [
    "Choisissez une couleur très pâle pour la couverture uniquement si votre configuration permet de limiter la portée.",
    "Comparez avec la page blanche et choisissez la version la plus lisible.",
    "Si la couleur est appliquée à tout le document et que ce n'est pas souhaité, annulez puis vérifiez la structure des sections ou utilisez une solution adaptée à la couverture."
]:
    step(text)
heading("Partie 4 — Ajouter une bordure", 2)
for text in [
    "Insérez une bordure d'encadrement simple.",
    "Choisissez un trait fin et une couleur sobre.",
    "Réglez les options pour garder une marge de sécurité entre le cadre et le contenu.",
    "Vérifiez le résultat dans l'aperçu avant impression."
]:
    step(text)
heading("Évaluation et vérification des acquis", 1)
for q in [
    "Expliquez la différence entre un thème de document et un filigrane.",
    "Donnez trois exemples d'utilisation professionnelle d'un filigrane.",
    "Pourquoi un filigrane « CONFIDENTIEL » ne protège-t-il pas techniquement un fichier ?",
    "À quoi servent les options Translucide et Diagonale dans la fenêtre du filigrane ?",
    "Quelle est la différence entre Couleur de page et Couleur de police ?",
    "Pourquoi faut-il réfléchir à la consommation d'encre avant d'appliquer une couleur de fond à toutes les pages ?",
    "Expliquez la différence entre une bordure de page et une bordure de paragraphe.",
    "À quoi servent Type, Style, Couleur et Largeur dans la fenêtre Bordure et trame ?",
    "Pourquoi faut-il vérifier le choix Appliquer à et la distance de la bordure avant de valider ?",
    "Citez deux erreurs de décoration qui peuvent nuire à un rapport professionnel."
]:
    bullet(q)
heading("Synthèse — Décorer sans surcharger", 1)
paragraph("Le filigrane transmet une indication visuelle ou identifie discrètement le document ; la couleur de page personnalise son arrière-plan ; la bordure crée un cadre. Ces trois outils se trouvent généralement dans Création > Arrière-plan de la page. Pour un travail professionnel, privilégiez la sobriété, le contraste, la cohérence et la lisibilité. Contrôlez toujours la portée des modifications et le rendu dans l'aperçu avant impression.")
paragraph("Règle du formateur : la décoration doit soutenir le message, jamais le cacher. Un document réussi est celui dont le lecteur remarque d'abord le contenu, puis apprécie la présentation.")
doc.save(FILE)
print(f"Leçons filigrane, couleur de page et bordures ajoutées : {FILE}")
