from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
ROOT=Path(__file__).resolve().parents[2]
FILE=ROOT/"document-word"/"Formation-Microsoft-Word.docx"
d=Document(FILE)
def h(x,l=1): d.add_heading(x,l)
def p(x): d.add_paragraph(x)
def n(x): d.add_paragraph(x,style="List Number")
def b(x): d.add_paragraph(x,style="List Bullet")
def tab(headers,rows):
 t=d.add_table(rows=1,cols=len(headers));t.style="Table Grid"
 for i,x in enumerate(headers):
  c=t.rows[0].cells[i];c.text=x;sh=OxmlElement("w:shd");sh.set(qn("w:fill"),"0F766E");c._tc.get_or_add_tcPr().append(sh)
  for r in c.paragraphs[0].runs:r.bold=True;r.font.name="Poppins";r.font.color.rgb=RGBColor(255,255,255);r.font.size=Pt(9)
 for row in rows:
  cells=t.add_row().cells
  for i,x in enumerate(row):
   cells[i].text=x
   for para in cells[i].paragraphs:
    for r in para.runs:r.font.name="Poppins";r.font.size=Pt(9)
d.add_page_break()
h("ANNEXE PRATIQUE — Clavier, chiffres, apostrophes et caractères spéciaux",0)
p("Cette fiche, placée à la fin du module Word, aide à retrouver les signes qui posent souvent problème : chiffres, apostrophes, guillemets, accents, symboles et caractères accessibles avec Shift ou AltGr. Gardez-la près de vous pendant les exercices.")
h("1. Le clavier physique et la disposition Windows",1)
p("Le clavier physique est celui devant vous (AZERTY, QWERTY, etc.). La disposition de saisie Windows détermine le caractère produit par chaque touche. Si ces deux dispositions ne correspondent pas, une touche marquée A peut produire Q, ou un symbole peut apparaître à la place du signe attendu. Ce n'est pas forcément une panne.")
for x in ["Regardez près de l'horloge Windows l'indicateur de langue, par exemple FRA, FR, ENG ou EN.","Appuyez sur Windows + Espace pour voir les dispositions installées et basculer vers celle qui convient.","Choisissez la variante réelle : Français (France), Français (Belgique), Français (Canada), English (United States), etc.","Pour ajouter une disposition : Paramètres > Heure et langue > Langue et région > options de langue/claviers (les noms peuvent varier).","Testez les touches dans Word ou le Bloc-notes avant de poursuivre."]:n(x)
p("La langue de correction de Word et la disposition du clavier Windows sont deux réglages différents.")
h("2. Les touches modificatrices",1)
tab(["Touche","Rôle","Exemple / attention"],[
("Maj / Shift (⇧)","Maintenue pendant la frappe, donne une majuscule ou le caractère secondaire.","Sur US, Shift+1 donne ! ; sur AZERTY France traditionnel, Shift permet notamment d'obtenir les chiffres de la rangée supérieure."),
("AltGr","Souvent à droite de la barre d'espace ; produit la troisième fonction d'une touche.","La combinaison dépend de la variante active."),
("Verr. Maj / Caps Lock","Verrouille les lettres en majuscules.","Ne remplace pas toujours Shift pour les chiffres/symboles."),
("Ctrl","Raccourcis de commandes.","Ctrl+C copie ; Ctrl+V colle."),
("Alt","Commandes de menus et raccourcis.","Différent d'AltGr."),
("Fn","Touche secondaire sur certains portables.","Peut activer volume, luminosité ou chiffres intégrés ; dépend du modèle.")
])
p("AltGr : maintenez-la, puis appuyez sur la touche portant le signe recherché. Ctrl+Alt peut parfois agir pareil, mais pas dans toutes les applications.")
h("3. AZERTY français traditionnel et QWERTY US",1)
tab(["Repère","AZERTY France traditionnel","QWERTY US"],[
("Début de la rangée lettres","A Z E R T Y","Q W E R T Y"),
("Chiffres rangée supérieure","Généralement avec Shift ; touches seules portent les signes associés.","Généralement sans Shift ; Shift donne ! @ # $ % ^ & * ( )."),
("Apostrophe droite","Sur une touche de la rangée supérieure dans la variante traditionnelle ; Shift peut modifier le résultat.","Touche près d'Entrée ; seule généralement ' ; avec Shift double guillemet."),
("Ponctuation et symboles","Emplacements différents ; certains caractères sont accessibles avec AltGr.","Emplacements différents ; Shift et variantes internationales peuvent changer les signes.")
])
p("Ce tableau décrit les dispositions courantes, pas tous les claviers francophones. AZERTY belge, canadien, suisse et le clavier français standard récent diffèrent. La disposition Windows active et sa carte exacte font foi.")
h("4. Apostrophe et guillemets : reconnaître les signes",1)
tab(["Signe","Nom / usage"],[
("'", "Apostrophe droite, souvent utilisée en code, noms de fichiers et texte simple."),
("’", "Apostrophe typographique : l’école, aujourd’hui, d’accord."),
('"', "Guillemet double droit, courant en informatique."),
("« »", "Guillemets français pour une citation."),
("´", "Accent aigu isolé : ce n'est pas une apostrophe."),
("‘ ’", "Guillemets simples typographiques.")
])
p("Exemple : en français soigné, « J’ai ouvert Word ». Dans certains exercices de programmation, il faut saisir exactement 'J'ai ouvert Word'. Les signes peuvent se ressembler, mais ne sont pas toujours interchangeables.")
h("5. Trouver un symbole sur une touche",1)
for x in ["Repérez si le symbole est principal, en haut ou comme troisième caractère.","Essayez la touche seule.","Pour le caractère supérieur, maintenez Shift.","Pour le troisième caractère, essayez AltGr + touche.","Si le résultat ne correspond pas, vérifiez la disposition avec Windows + Espace.","Pour un signe rare, utilisez Table des caractères Windows ou Word > Insertion > Symbole."]:n(x)
h("6. Chiffres, pavé numérique et Verr Num",1)
p("Sur QWERTY US, les chiffres de la rangée supérieure sont généralement saisis sans Shift. Sur AZERTY français traditionnel, ils sont généralement saisis avec Shift. Les variantes peuvent différer. Le pavé numérique ressemble à une calculatrice et se trouve souvent à droite d'un clavier complet.")
p("Verr Num / Num Lock active le mode chiffres sur les pavés qui en disposent. Lorsqu'il est désactivé, les touches peuvent déplacer le curseur. Sur un portable compact, des chiffres secondaires sur les lettres peuvent nécessiter Fn ou une fonction propre au modèle.")
for x in ["Repérez Verr Num si la touche existe et activez-la.","Testez les chiffres du pavé numérique.","Sur un portable compact, observez les repères Fn et consultez les indications du fabricant plutôt que de deviner."]:n(x)
h("7. Accents et touches mortes",1)
p("Une touche morte attend une deuxième frappe : l'accent ne s'affiche pas nécessairement tout de suite. Sur certaines dispositions, l'accent circonflexe suivi de e produit ê ; l'accent seul peut demander ensuite Espace. Les combinaisons varient selon le clavier.")
p("Windows 11 propose aussi le clavier français standard AZERTY, qui facilite l'accès à des caractères comme É, Ç, œ et æ. Les dispositions anciennes et régionales ne sont pas identiques : vérifiez toujours la variante.")
h("8. Insérer un caractère difficile",1)
h("Table des caractères Windows",2)
for x in ["Recherchez Table des caractères dans Windows (Character Map selon la langue).","Choisissez une police, repérez le signe puis sélectionnez-le et copiez-le.","Dans Word, placez le curseur et collez avec Ctrl+V."]:n(x)
h("Symbole dans Word",2)
for x in ["Placez le curseur et ouvrez Insertion.","Choisissez Symbole > Autres symboles selon votre version.","Sélectionnez le caractère et cliquez sur Insérer."]:n(x)
h("9. Dépannage rapide",1)
tab(["Problème","Vérification"],[
("A donne Q ou inversement","Disposition Windows incorrecte : Windows+Espace."),
("La rangée donne des signes","Comportement normal de la variante ou Shift maintenu."),
("@ ou € ne sort pas","Vérifier AltGr et la disposition active."),
("Apostrophe confondue avec accent","Comparer ', ’, ´ ; utiliser Symbole si besoin."),
("Pavé numérique déplace le curseur","Activer Verr Num."),
("Signe différent de la touche","Vérifier la variante régionale et la langue active.")
])
h("10. Exercices de frappe",1)
for x in ["Écrivez votre nom et utilisez Shift pour les initiales.","Tapez 0 à 9 avec la rangée supérieure puis le pavé numérique.","Écrivez : Aujourd’hui, j’apprends à utiliser Word.","Tapez séparément ', ’, double guillemet et « ».","Essayez @, €, #, &, /, ?, !, { et } selon votre clavier.","Écrivez : École, français, caractère, numéro, où, déjà.","Expliquez comment vérifier la disposition Windows."]:n(x)
h("À retenir",1)
for x in ["Le caractère dépend de la disposition Windows, pas seulement des inscriptions physiques.","Shift et AltGr changent la fonction d'une touche ; les combinaisons varient.","AZERTY France, Belgique, Canada et QWERTY US ne sont pas identiques.","Verr Num contrôle le pavé numérique lorsque présent.","Pour un signe rare, utiliser Table des caractères ou Insertion > Symbole."]:b(x)
h("Sources de vérification",1)
p("Microsoft Learn — Dispositions de clavier Windows : https://learn.microsoft.com/fr-fr/globalization/windows-keyboard-layouts")
p("Microsoft Learn — Clavier français standard AZERTY et caractères : https://learn.microsoft.com/globalization/keyboards/azerty_english")
p("Les exemples sont pédagogiques. En cas de différence, consultez la carte de la disposition réellement installée : elle prévaut sur une liste générale de combinaisons.")
d.save(FILE)
print(f"Annexe clavier ajoutée : {FILE}")
