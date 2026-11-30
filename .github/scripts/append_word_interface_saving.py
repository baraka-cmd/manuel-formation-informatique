from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

R=Path(__file__).resolve().parents[2]
D=Document(R/"document-word"/"Formation-Microsoft-Word.docx")
TEAL="0F766E"; NAVY="0F172A"; PALE="E6F4F1"
def H(t,l=1): D.add_heading(t,level=l)
def P(t): D.add_paragraph(t)
def B(t): D.add_paragraph(t,style="List Bullet")
def N(t): D.add_paragraph(t,style="List Number")
def PIC(path,caption):
 p=D.add_paragraph();p.alignment=WD_ALIGN_PARAGRAPH.CENTER;p.add_run().add_picture(str(R/"word"/path),width=Cm(15.6))
 c=D.add_paragraph(caption);c.alignment=WD_ALIGN_PARAGRAPH.CENTER
 for r in c.runs:r.italic=True;r.font.size=Pt(9);r.font.color.rgb=RGBColor(100,116,139)
def TABLE(rows):
 t=D.add_table(rows=1,cols=2);t.style="Table Grid"
 for c,v in zip(t.rows[0].cells,rows[0]):
  c.text=v;sh=OxmlElement("w:shd");sh.set(qn("w:fill"),TEAL);c._tc.get_or_add_tcPr().append(sh)
  for r in c.paragraphs[0].runs:r.bold=True;r.font.color.rgb=RGBColor(255,255,255);r.font.size=Pt(9)
 for i,row in enumerate(rows[1:]):
  cells=t.add_row().cells
  for c,v in zip(cells,row):
   c.text=v
   for p in c.paragraphs:
    p.paragraph_format.space_after=Pt(3)
    for r in p.runs:r.font.size=Pt(9)
  if i%2==0:
   for c in cells:
    sh=OxmlElement("w:shd");sh.set(qn("w:fill"),"F1F5F9");c._tc.get_or_add_tcPr().append(sh)
D.add_page_break()
H("MODULE 2 — Comprendre la fenêtre de Word et enregistrer son travail",0)
H("Leçon 3 : repérer les éléments de la fenêtre Word")
P("La capture 3 montre Word 2016 ouvert sur « Document1 ». La page est blanche et le curseur de saisie clignote. Cette fenêtre réunit les commandes pour écrire, présenter, corriger et sauvegarder le document.")
PIC("3.PNG","Capture 3 — Fenêtre principale de Word 2016 et ruban.")
H("1. Barre de titre et barre d’accès rapide",2)
P("La barre de titre, en haut, indique le nom du fichier et l’application. « Document1 » est un nom provisoire souvent attribué à un document nouveau. Après l’enregistrement, le nom choisi apparaît généralement ici. La mention d’activation visible sur la capture concerne la licence Office, pas l’enregistrement du fichier.")
P("En haut à gauche, la barre d’accès rapide contient des commandes fréquentes, notamment Enregistrer, Annuler et Rétablir. Elle reste accessible même lorsque vous changez d’onglet.")
H("2. Le ruban et les onglets",2)
P("Le ruban est la bande de commandes sous la barre de titre. Il est organisé en onglets, puis en groupes. Un onglet regroupe les outils d’un domaine; un groupe rassemble des commandes proches. Cliquer sur un onglet change les outils affichés, mais ne crée pas une nouvelle page dans le document.")
TABLE([("Onglet","Fonction principale"),("Fichier","Gérer le document : nouveau, ouvrir, enregistrer, imprimer, partager, exporter et options."),("Accueil","Rédaction et mise en forme : couper/copier/coller, police, gras, italique, couleur, paragraphes, listes, styles, rechercher/remplacer."),("Insertion","Ajouter tableaux, images, formes, liens, en-têtes, pieds de page, numéros de page et symboles."),("Création","Thèmes et apparence globale du document dans Word 2016; les options varient selon les éditions."),("Disposition","Régler marges, orientation, taille du papier, colonnes, sauts et espacements."),("Références","Table des matières, notes, citations, bibliographie, légendes et index."),("Publipostage","Produire lettres, étiquettes ou enveloppes personnalisées à partir d’une liste."),("Révision","Orthographe, commentaires, suivi des modifications et outils de contrôle."),("Affichage","Modes de lecture, règle, volet de navigation, zoom et organisation des fenêtres."),("Dites-nous ce que vous voulez faire","Rechercher une commande en tapant son nom, par exemple « marges » ou « numéro de page »."),("Partager","Partager ou collaborer lorsque les comptes et emplacements compatibles sont configurés.")])
P("Exemples de choix judicieux : mettre un titre en gras → Accueil; ajouter une photo → Insertion; modifier les marges → Disposition; conserver son travail → Fichier ou bouton Enregistrer.")
H("3. Commandes contextuelles, page et curseur",2)
P("Les commandes sont classées en groupes comme Police, Paragraphe ou Styles. Certaines flèches ouvrent des réglages détaillés. Si vous sélectionnez une image ou un tableau, des onglets contextuels peuvent apparaître : ils proposent des outils spécifiques à l’objet sélectionné.")
P("La zone blanche est la page. Le curseur vertical indique l’endroit où le prochain caractère sera inséré. Les règles aident à repérer marges et retraits. La barre de défilement verticale permet de parcourir le document.")
H("4. Barre d’état et zoom",2)
P("En bas, la barre d’état peut afficher numéro de page, nombre de mots et langue. Les modes d’affichage et le zoom se trouvent à droite. Le zoom agrandit ou réduit la vue à l’écran, mais ne change pas la taille réelle des caractères ni leur impression.")
H("Leçon 4 : Fichier et sauvegarde du document")
P("La capture 0 montre la vue Fichier, souvent appelée vue Backstage. Elle s’ouvre en cliquant sur Fichier. Elle rassemble les opérations sur le fichier et les paramètres de Word, contrairement au ruban qui sert surtout à travailler dans la page.")
PIC("0.png","Capture 0 — Vue Fichier, sélection de la commande Ouvrir.")
TABLE([("Commande","À quoi sert-elle ?"),("Informations","Consulter les propriétés et les options de protection/gestion proposées pour le document."),("Nouveau","Créer un document vierge ou partir d’un modèle."),("Ouvrir","Retrouver un fichier récent, sur le PC, dans un emplacement en ligne ou via Parcourir."),("Enregistrer","Sauvegarder les modifications dans le fichier courant; pour un nouveau fichier, Word demande normalement nom et emplacement."),("Enregistrer sous","Choisir un autre nom, dossier, emplacement ou format; créer une copie sans écraser l’original."),("Imprimer","Choisir imprimante, pages, copies et options; vérifier l’aperçu avant impression."),("Partager","Proposer des options de partage, parfois liées à un compte ou stockage en ligne."),("Exporter","Créer notamment un PDF ou utiliser d’autres formats proposés."),("Fermer","Fermer le document; Word peut demander de sauvegarder les changements."),("Compte","Consulter compte Office, services connectés et informations du produit."),("Options","Régler les préférences de Word : enregistrement, langue, affichage, vérification et ruban.")])
H("1. Comprendre la commande Ouvrir",2)
P("Dans la capture, Ouvrir est sélectionné. Récent affiche les fichiers récemment utilisés; OneDrive personnel correspond à un stockage en ligne; Ce PC donne accès aux emplacements locaux; Ajouter un emplacement permet de configurer une destination; Parcourir ouvre l’explorateur de fichiers.")
P("Sous les noms des documents, le chemin indique leur dossier, par exemple Downloads, Documents ou Bureau. Deux fichiers peuvent avoir le même nom dans des dossiers différents : vérifiez toujours le nom ET l’emplacement avant de sélectionner le fichier.")
H("2. Enregistrer : première sauvegarde",2)
P("Enregistrer signifie écrire les modifications dans un fichier pour pouvoir les retrouver plus tard. Un document nouveau non encore enregistré ne possède pas encore un emplacement et un nom définitifs. Il ne faut pas compter sur la récupération automatique comme seule protection.")
for x in ["Cliquez sur Fichier > Enregistrer, ou sur l’icône Enregistrer, ou appuyez sur Ctrl + S.","Lorsque la fenêtre s’ouvre, choisissez un dossier facile à retrouver, par exemple Documents > Formation Word.","Saisissez un nom clair, par exemple Exercice_1_Word.","Pour un document Word modifiable, vérifiez le type Document Word (*.docx).","Cliquez sur Enregistrer; contrôlez ensuite le nom dans la barre de titre et, si besoin, vérifiez le fichier dans son dossier."]:N(x)
P("Après cette première sauvegarde, Ctrl + S enregistre les changements dans le même fichier. Prenez l’habitude de sauvegarder régulièrement, notamment après une modification importante.")
H("3. Enregistrer sous : nouvelle copie ou nouvel emplacement",2)
P("Enregistrer sous permet de choisir une autre destination, un autre nom ou un format. Il est préférable à Enregistrer si vous voulez conserver la version originale, par exemple « Rapport_v1 » et « Rapport_v2 », ou déplacer une copie dans un autre dossier.")
for x in ["Ouvrez Fichier > Enregistrer sous.","Choisissez Parcourir ou l’emplacement voulu.","Sélectionnez le dossier et saisissez le nom de la nouvelle version.","Choisissez le format si nécessaire, puis cliquez sur Enregistrer.","Vérifiez que le nom affiché correspond bien à la version sur laquelle vous souhaitez travailler."]:N(x)
H("4. Enregistrer ou exporter en PDF",2)
P("Le PDF est pratique pour transmettre ou imprimer un document dont on souhaite préserver la présentation. Le DOCX reste le choix courant pour continuer à modifier le contenu dans Word. Selon l’interface, créez le PDF par Fichier > Exporter > Créer PDF/XPS ou par Enregistrer sous puis sélection du type PDF.")
H("5. Raccourcis utiles",2)
for x in ["Ctrl + S : enregistrer.","F12 : ouvrir généralement Enregistrer sous dans Word pour Windows.","Ctrl + O : ouvrir un document.","Ctrl + N : créer un nouveau document.","Ctrl + P : ouvrir les options d’impression.","Ctrl + Z : annuler la dernière action; ce n’est pas une commande de sauvegarde."]:B(x)
H("6. Erreurs à éviter",2)
for x in ["Fermer le document avant sa première sauvegarde.","Ne pas retenir le dossier où le fichier a été enregistré.","Confondre Enregistrer et Enregistrer sous.","Modifier une copie tout en croyant modifier l’original.","Écraser un document important sans conserver de version.","Confondre DOCX modifiable et PDF de diffusion."]:B(x)
H("Atelier pratique : créer, enregistrer et retrouver",1)
for x in ["Créez un document vierge et saisissez « Mon premier document Word » puis une phrase.","Appuyez sur Ctrl + S et créez le dossier Formation Word dans Documents si nécessaire.","Enregistrez sous le nom Exercice_1_Word.docx.","Ajoutez une phrase et sauvegardez encore avec Ctrl + S.","Fermez le document puis retrouvez-le avec Fichier > Ouvrir > Récent ou Parcourir.","Ouvrez-le et vérifiez que vos phrases sont conservées."]:N(x)
H("Questions de vérification",1)
for x in ["À quoi sert le ruban ?","Quel onglet permet d’insérer une image ?","Quel onglet règle les marges ?","Quelle différence entre Enregistrer et Enregistrer sous ?","Pourquoi vérifier le chemin du fichier ?","Quand utiliser le format PDF ?","Que fait Ctrl + S ?","Comment retrouver un document sauvegardé ?"]:B("☐ "+x)
P("Compétence attendue : reconnaître les principaux onglets, choisir la commande adaptée, sauvegarder sous un nom explicite et retrouver le fichier dans son dossier.")
D.save(R/"document-word"/"Formation-Microsoft-Word.docx")
print("Chapitre interface et sauvegarde ajouté.")
