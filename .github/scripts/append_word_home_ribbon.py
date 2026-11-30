from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT=Path(__file__).resolve().parents[2]
FILE=ROOT/"document-word"/"Formation-Microsoft-Word.docx"
doc=Document(FILE)
TEAL="0F766E"; PALE="E6F4F1"
def h(t,l=1): doc.add_heading(t,level=l)
def p(t): doc.add_paragraph(t)
def b(t): doc.add_paragraph(t,style="List Bullet")
def n(t): doc.add_paragraph(t,style="List Number")
def pic(fn,cap):
 q=doc.add_paragraph();q.alignment=WD_ALIGN_PARAGRAPH.CENTER;q.add_run().add_picture(str(ROOT/"word"/fn),width=Cm(16))
 q=doc.add_paragraph(cap);q.alignment=WD_ALIGN_PARAGRAPH.CENTER
 for r in q.runs:r.italic=True;r.font.size=Pt(9);r.font.color.rgb=RGBColor(100,116,139)
def table(rows):
 t=doc.add_table(rows=1,cols=3);t.style="Table Grid"
 for c,v in zip(t.rows[0].cells,rows[0]):
  c.text=v;sh=OxmlElement("w:shd");sh.set(qn("w:fill"),TEAL);c._tc.get_or_add_tcPr().append(sh)
  for r in c.paragraphs[0].runs:r.bold=True;r.font.color.rgb=RGBColor(255,255,255);r.font.size=Pt(8.5)
 for i,row in enumerate(rows[1:]):
  cells=t.add_row().cells
  for c,v in zip(cells,row):
   c.text=v
   for pp in c.paragraphs:
    pp.paragraph_format.space_after=Pt(3)
    for r in pp.runs:r.font.size=Pt(8.5)
  if i%2==0:
   for c in cells:
    sh=OxmlElement("w:shd");sh.set(qn("w:fill"),"F1F5F9");c._tc.get_or_add_tcPr().append(sh)
doc.add_page_break()
h("MODULE 3 — L’onglet Accueil : mettre en forme et organiser le texte",0)
p("Les captures 4 à 7 illustrent des commandes de l’onglet Accueil. Ce ruban est utilisé très souvent, car il réunit les outils de mise en forme des caractères, d’organisation des paragraphes et de recherche dans le document. Une bonne méthode consiste à sélectionner d’abord le texte concerné, puis à appliquer la commande.")
h("Leçon 5 : le groupe Police — agir sur les caractères",1)
pic("4.PNG","Capture 4 — Groupe Police : exemple de texte sélectionné et mis en forme.")
p("La capture montre un exemple de texte administratif. La première ligne est colorée, inclinée et soulignée; la seconde est en gras et apparaît sur une zone grisée parce qu’elle est sélectionnée. Le ruban affiche notamment la police Cambria et la taille 22. La sélection grise est un repère temporaire de l’écran : elle ne constitue pas nécessairement une couleur de fond imprimée.")
h("Avant toute mise en forme : comprendre la sélection",2)
p("La mise en forme peut s’appliquer à un seul caractère, un mot, une phrase, plusieurs paragraphes ou tout le document. Sélectionnez le texte avec la souris ou le clavier. Si aucun texte n’est sélectionné, certaines commandes s’appliquent au texte que vous allez saisir ou au paragraphe où se trouve le curseur. Vérifiez toujours la sélection pour éviter de modifier une partie non voulue.")
table([("Symbole / commande","Fonction précise","Exemple et bonne pratique"),("Nom de police (ex. Cambria)","Choisir le dessin des caractères : Arial, Calibri, Times New Roman, etc.","Sélectionner le titre puis choisir une police lisible. Éviter de mélanger trop de polices dans un même document."),("Taille (ex. 22)","Définir la hauteur des caractères en points (pt).","Texte courant souvent 11 ou 12 pt; titre plus grand selon la hiérarchie. La taille 22 de la capture est un exemple, pas une règle universelle."),("A↑ — Augmenter la taille","Agrandir progressivement la taille du texte.","Utile pour ajuster rapidement un titre."),("A↓ — Réduire la taille","Diminuer progressivement la taille.","Ne pas réduire excessivement pour faire tenir un texte; revoir plutôt la rédaction ou la mise en page."),("Aa — Modifier la casse","Transformer les lettres en minuscules, MAJUSCULES ou autres variantes proposées.","Sélectionner « République » puis choisir la casse voulue. La casse ne remplace pas la correction des noms propres."),("A + gomme — Effacer la mise en forme","Retirer les mises en forme directes sélectionnées et revenir au style de base.","Utile si le texte a accumulé plusieurs couleurs, tailles et effets. Cela ne supprime pas les mots."),("G — Gras (Ctrl+B)","Épaissir les caractères pour faire ressortir une information.","Mettre en gras un intitulé ou un mot important, pas tout un paragraphe."),("I — Italique (Ctrl+I)","Incliner les caractères.","Pour un terme étranger, une nuance ou une mise en relief modérée."),("S souligné (Ctrl+U)","Tracer une ligne sous le texte. La flèche permet de choisir des styles/couleurs de soulignement selon Word.","À réserver aux titres ou éléments qui doivent être soulignés; dans le numérique, le soulignement peut être confondu avec un lien."),("abc barré — Barré","Tracer une ligne au milieu des caractères.","Indiquer un élément supprimé dans un brouillon; ce n’est pas la même chose que supprimer le texte."),("x₂ — Indice","Placer un caractère plus bas et plus petit.","H₂O : le 2 est en indice. Sélectionner seulement le chiffre puis activer l’indice."),("x² — Exposant","Placer un caractère plus haut et plus petit.","m² ou 2³ : sélectionner le caractère à mettre en exposant."),("A stylisé — Effets de texte","Appliquer certains effets décoratifs : contour, ombre, reflet ou autres effets proposés.","À utiliser avec sobriété; un document professionnel privilégie la lisibilité."),("Surligneur — Couleur de surbrillance","Colorer l’arrière-plan immédiat des caractères comme avec un marqueur.","Surligner un mot-clé à étudier. La flèche choisit la couleur; le bouton principal réutilise la couleur affichée."),("A avec trait coloré — Couleur de police","Changer la couleur des caractères.","Sélectionner le texte, choisir une couleur contrastée et vérifier la lisibilité à l’impression.")])
h("Comment appliquer correctement une mise en forme",2)
for x in ["Saisissez votre texte et relisez-le.","Sélectionnez exactement le mot, la phrase ou le titre à modifier.","Dans Accueil > Police, cliquez sur la commande voulue ou ouvrez sa petite flèche pour choisir une variante.","Observez immédiatement le résultat; si ce n’est pas correct, utilisez Ctrl + Z pour annuler.","Cliquez dans une zone vide pour constater le rendu sans sélection."]:
 n(x)
p("Astuce : plusieurs boutons de Police fonctionnent comme des interrupteurs. Un clic active le gras, l’italique ou le soulignement; un second clic peut désactiver l’effet pour le texte suivant. Le bouton peut rester visuellement activé tant que le curseur se trouve dans un texte qui possède cet attribut.")
h("Leçon 6 : le groupe Paragraphe — structurer les lignes et les idées",1)
pic("5.png","Capture 5 — Bibliothèque de puces et exemple de liste à puces.")
p("Un paragraphe Word est une unité terminée par la touche Entrée. Il peut contenir une seule ligne ou plusieurs lignes qui se replient automatiquement. Les commandes du groupe Paragraphe agissent souvent sur tout le paragraphe, même si vous n’avez sélectionné qu’un mot à l’intérieur.")
h("A. Puces, numérotation et listes à plusieurs niveaux",2)
p("Les listes permettent de présenter des éléments séparés et faciles à lire. Ne créez pas une liste en tapant manuellement plusieurs symboles et espaces : utilisez les outils de liste de Word, qui gèrent l’alignement et la continuité.")
table([("Commande","Explication et utilisation","Précaution"),("Puces • / flèche","Créer une liste dont les éléments sont précédés d’un symbole. La flèche ouvre une galerie : points, cercles, carrés, flèches, coches ou définition d’une puce.","Choisir un symbole lisible et cohérent. Capture 5 : une puce en forme de flèche est appliquée aux prénoms."),("Numérotation 1., 2., 3.","Créer une liste ordonnée. Word numérote les paragraphes et peut poursuivre la suite automatiquement.","Utiliser pour une procédure ou des étapes où l’ordre compte. Capture 6 présente plusieurs formats : chiffres, lettres, chiffres romains."),("Liste à plusieurs niveaux","Organiser des titres et sous-points hiérarchiques, par exemple 1, puis 1.1, puis a).","Ne pas simuler les niveaux avec des espaces. Utiliser les commandes de niveau et de retrait."),("Modifier le niveau de liste","Déplacer un élément vers un niveau hiérarchique supérieur ou inférieur.","Vérifier que les éléments restent dans la bonne rubrique."),("Définir une nouvelle puce / numérotation","Personnaliser le symbole ou le format de la liste.","Éviter les formes décoratives excessives dans un document académique.")])
pic("6.png","Capture 6 — Galerie de numérotation : formats numériques, alphabétiques et romains.")
h("B. Retraits, tri et marques de paragraphe",2)
table([("Symbole / commande","Rôle","Exemple"),("Diminuer le retrait","Rapprocher le paragraphe de la marge ou revenir vers le niveau précédent.","Corriger une liste trop décalée vers la droite."),("Augmenter le retrait","Décaler le paragraphe vers l’intérieur.","Créer un sous-point ou mettre une citation en retrait."),("A→Z / Trier","Trier des paragraphes ou des lignes de tableau, généralement par ordre alphabétique ou numérique.","Classer une liste de noms. Vérifier la sélection et l’ordre avant d’utiliser."),("¶ — Afficher/Masquer","Afficher les marques non imprimables : espaces, tabulations, fins de paragraphe et sauts.","Diagnostic : repérer plusieurs Entrée inutiles ou des espaces répétés. Ces marques ne s’impriment pas.")])
h("C. Alignement du paragraphe",2)
table([("Icône / alignement","Ce que Word fait","Quand l’utiliser"),("Aligner à gauche","Le bord gauche est régulier; le bord droit reste irrégulier.","Texte courant, lettres et documents simples; c’est souvent le plus lisible."),("Centrer","Chaque ligne est centrée entre les marges.","Titre, nom d’une institution ou court élément de couverture; pas un long paragraphe."),("Aligner à droite","Le bord droit est régulier.","Date, lieu ou petite mention placée à droite."),("Justifier","Word ajuste les espaces entre les mots pour aligner les deux bords.","Paragraphes de rapports ou mémoires, en surveillant les grands espaces sur les lignes courtes.")])
p("Les raccourcis courants sont Ctrl + L (gauche), Ctrl + E (centré), Ctrl + R (droite) et Ctrl + J (justifié). L’alignement concerne le paragraphe, pas uniquement le mot sélectionné.")
h("D. Interligne, espacement, ombrage et bordures",2)
table([("Commande","Fonction","Conseil pédagogique"),("Interligne et espacement","Régler la distance entre les lignes et l’espace avant/après les paragraphes.","Pour un document confortable, appliquer une valeur cohérente au corps du texte. Ne pas multiplier les Entrée pour créer de l’espace."),("Trame / ombrage","Ajouter une couleur de fond au paragraphe ou à la cellule selon le contexte.","Utiliser une teinte légère pour mettre en évidence une consigne."),("Bordures","Tracer ou retirer des lignes autour, entre ou sous les paragraphes; la flèche propose différents côtés.","Pour un encadré, sélectionner le paragraphe puis choisir les bordures adaptées. Distinguer bordure et surlignage.")])
h("Leçon 7 : le groupe Modification — trouver et corriger",1)
pic("7.png","Capture 7 — Fenêtre Rechercher et remplacer : remplacer « élèves » par « enseignants ».")
p("Le groupe Modification, à droite de l’onglet Accueil, contient notamment Rechercher, Remplacer et Sélectionner. Ces commandes deviennent très utiles dans un document de plusieurs pages : elles évitent de parcourir chaque ligne manuellement.")
h("1. Rechercher",2)
p("Rechercher permet de localiser un mot, une expression ou un élément dans le document. Dans Word 2016, le bouton ouvre souvent le volet Navigation à gauche. Saisissez le mot dans la zone de recherche; Word affiche les occurrences et permet de passer de l’une à l’autre. Exemple : rechercher « inscription » dans un rapport.")
h("2. Remplacer",2)
p("Remplacer sert à corriger ou modifier une expression répétée. Dans la capture, le champ Rechercher contient « élèves » et le champ Remplacer par contient « enseignants ». Word peut remplacer l’occurrence actuelle ou toutes les occurrences.")
for x in ["Cliquez sur Accueil > Remplacer (ou utilisez Ctrl + H).","Dans Rechercher, saisissez exactement le texte à retrouver.","Dans Remplacer par, saisissez le nouveau texte.","Cliquez sur Rechercher suivant pour examiner une occurrence avant de décider.","Cliquez sur Remplacer pour changer seulement l’occurrence vérifiée.","Cliquez sur Remplacer tout uniquement si vous êtes certain que chaque occurrence doit être modifiée.","Relisez le document : le remplacement peut modifier des contextes où le mot n’avait pas le même sens."]:
 n(x)
callout="Règle de prudence : avant « Remplacer tout », sauvegardez le document et vérifiez le terme recherché. Un remplacement automatique peut modifier des titres, citations, noms ou expressions auxquelles vous ne pensiez pas."
q=doc.add_paragraph();q.paragraph_format.left_indent=Cm(.5);q.paragraph_format.right_indent=Cm(.5);q.paragraph_format.space_before=Pt(6);q.paragraph_format.space_after=Pt(8)
sh=OxmlElement("w:shd");sh.set(qn("w:fill"),PALE);q._p.get_or_add_pPr().append(sh);r=q.add_run(callout);r.bold=True;r.font.color.rgb=RGBColor(15,118,110)
h("3. Sélectionner",2)
p("Sélectionner propose des moyens de choisir le contenu : tout sélectionner, sélectionner des objets ou accéder à des options de sélection selon la version. Ctrl + A sélectionne généralement tout le contenu du document. Avant d’appliquer une police, une couleur ou une suppression après cette commande, vérifiez bien que vous voulez agir sur l’ensemble.")
h("Atelier intégré : réaliser une page propre et professionnelle",1)
for x in ["Tapez le titre « République Démocratique du Congo » et le sous-titre « Province du Nord-Kivu ».","Sélectionnez le titre : choisissez une police lisible, une taille supérieure au corps, une couleur sobre et un alignement adapté.","Mettez le sous-titre en gras, puis utilisez un alignement cohérent. Évitez d’accumuler trop d’effets.","Écrivez « Liste des participants » puis créez une liste à puces avec trois noms via la galerie de puces.","Créez ensuite une liste numérotée de trois étapes; vérifiez que Word numérote automatiquement.","Activez ¶ pour observer les marques de paragraphe, puis désactivez-le.","Ouvrez Remplacer et remplacez un mot de test après avoir vérifié une occurrence.","Enregistrez avec Ctrl + S et relisez la page en retirant la sélection."]:
 n(x)
h("Autoévaluation : je sais maintenant…",1)
for x in ["sélectionner précisément un texte avant de le mettre en forme;","changer police, taille, gras, italique, soulignement et couleur;","utiliser indice et exposant dans un texte scientifique;","créer et personnaliser une liste à puces ou numérotée;","aligner un paragraphe et régler son retrait;","afficher les marques ¶ pour comprendre la structure;","rechercher un terme et remplacer prudemment ses occurrences;","annuler une erreur et sauvegarder mon document."]:
 b("☐ "+x)
doc.save(FILE)
print("Captures Word 4 à 7 et leçon Accueil détaillée ajoutées.")
