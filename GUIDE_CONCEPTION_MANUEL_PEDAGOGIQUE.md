# Guide de conception du manuel pédagogique d’initiation à l’informatique

> **Document de référence pour les prochaines conversations et les travaux réalisés sur ce dépôt.**  
> Ce guide reprend la vision, la méthode pédagogique, l’organisation du dépôt, la charte graphique et le processus de production définis pour le manuel.

Je comprends mieux ce que tu souhaites. Tu ne veux pas simplement compiler des captures d'écran dans un fichier Word. Tu veux **concevoir un véritable module pédagogique d'initiation à l'informatique**, avec une démarche professionnelle, une progression logique, une rédaction accessible et une mise en page digne d'un manuel de formation.

Nous allons donc traiter ce projet comme un travail de conception pédagogique et de publication documentaire, et non comme une simple rédaction.

Le dépôt GitHub sera notre espace de travail : il conservera les captures originales, les illustrations préparées, les documents de travail et les versions successives du manuel. Le fichier Word final sera le résultat d'un processus organisé, vérifié et documenté.

L'objectif est qu'un apprenant qui n'a jamais utilisé un ordinateur puisse ouvrir le manuel, comprendre les explications, observer les illustrations et réaliser les manipulations sans avoir constamment besoin de demander l'aide du formateur.

## 1. Notre vision : créer un manuel qui enseigne réellement

Un bon manuel pour débutants doit répondre à cinq exigences fondamentales.

### 1. La compréhension
L'apprenant comprend ce qu'il lit, même s'il ne connaît aucun vocabulaire informatique.

### 2. La progression
On commence par les notions les plus simples avant d'aborder les manipulations plus avancées.

### 3. L'illustration
Chaque capture d'écran doit aider à comprendre une manipulation précise.

### 4. La pratique
L'apprenant réalise lui-même les exercices sur son ordinateur.

### 5. La qualité professionnelle
Le document est agréable à lire, bien organisé, sans fautes et prêt à être imprimé ou distribué.

Il faut garder une idée importante : **la qualité d'un manuel ne se mesure pas au nombre de pages, mais à la capacité de l'apprenant à comprendre et à appliquer ce qu'il a appris.**

Nous ne chercherons donc pas à remplir artificiellement le document. Nous développerons chaque notion suffisamment pour qu'elle soit comprise.

## 2. Organisation professionnelle du dépôt GitHub

Puisque le dépôt existe déjà, nous allons le considérer comme le référentiel officiel du projet.

Il ne doit pas contenir uniquement les captures d'écran. Il doit permettre de comprendre comment le manuel est construit, de retrouver les sources et de suivre les évolutions.

Voici l'organisation recommandée :

```text
manuel-formation-informatique/
├── README.md
├── 01-sources/
│   └── Captures originales de Windows et Word
├── 02-illustrations/
│   └── Copies annotées : flèches, numéros, encadrements
├── 03-contenu/
│   └── Plans, textes, chapitres et exercices
├── 04-document/
│   └── Fichier Word en cours de construction
├── 05-publication/
│   └── Version finale validée du manuel
├── DOCUMENTATION.md
└── GUIDE_CONCEPTION_MANUEL_PEDAGOGIQUE.md
```

### Pourquoi cette organisation ?

Elle permet de séparer clairement les différents éléments du projet.

| Élément | Rôle |
|---|---|
| Captures originales | Conserver les images telles qu'elles ont été prises |
| Illustrations annotées | Montrer les zones importantes sans dégrader les originaux |
| Contenu pédagogique | Conserver les explications et la structure des chapitres |
| Document de travail | Construire et corriger le Word |
| Publication | Conserver uniquement la version validée pour les apprenants |

Nous éviterons de mélanger les images originales avec les images modifiées. C'est une règle importante pour garder un travail propre et pouvoir corriger une illustration sans devoir refaire la capture.

### Gestion des versions

Nous utiliserons Git pour suivre les évolutions du manuel.

Exemples :

```bash
git add .
git commit -m "Ajout des captures du module Windows"
git push
```

Puis, après la préparation d'un chapitre :

```bash
git add .
git commit -m "Rédaction du chapitre sur le bureau Windows"
git push
```

Chaque étape importante sera ainsi conservée. Si une erreur apparaît dans une version, nous pourrons retrouver les fichiers précédents.

## 3. La méthode pédagogique : comment nous rédigerons chaque chapitre

C'est ici que se trouve la partie la plus importante du projet.

Nous allons adopter une méthode de rédaction utilisée dans les supports de formation : **expliquer, montrer, guider, faire pratiquer et vérifier.**

Chaque chapitre suivra une structure stable, afin que l'apprenant retrouve toujours les mêmes repères.

### Structure type d'un chapitre

1. **Introduction** — Présenter la notion avec des mots simples.
2. **Explication détaillée** — Décrire les éléments un par un : icônes, barre des tâches, menu Démarrer, arrière-plan, zone de notification, etc.
3. **Illustration** — Insérer une capture d'écran complète, puis une version annotée.
4. **Manipulation guidée** — Expliquer exactement quoi faire, dans quel ordre et ce que l'apprenant doit observer.
5. **À retenir** — Résumer les informations essentielles.
6. **Exercice pratique** — Demander à l'apprenant de reproduire les manipulations sans regarder immédiatement la correction.
7. **Vérification des acquis** — Poser quelques questions pour vérifier la compréhension.

### Exemple concret de rédaction : le menu Démarrer

Nous n'écrirons pas simplement :

> Le menu Démarrer permet d'accéder aux applications.

Cette phrase est correcte, mais elle est trop courte pour un véritable débutant.

Nous rédigerons plutôt une explication de ce type :

#### Le menu Démarrer de Windows

Le menu Démarrer est une partie importante de Windows. Il permet à l'utilisateur de retrouver les programmes installés sur son ordinateur et d'accéder à plusieurs fonctions du système.

Lorsque nous cliquons sur le bouton Démarrer, un menu apparaît à l'écran. Dans ce menu, nous pouvons rechercher une application, ouvrir certains paramètres de l'ordinateur ou accéder aux options permettant d'arrêter ou de redémarrer la machine.

**Comment ouvrir le menu Démarrer ?**

1. Regardez la barre des tâches, généralement située en bas de l'écran.
2. Repérez le bouton qui porte le logo Windows.
3. Cliquez une seule fois sur ce bouton avec le bouton gauche de la souris.
4. Observez le menu qui apparaît.
5. Prenez quelques secondes pour reconnaître les différentes parties du menu.

*Illustration 3.1 — Le bouton Démarrer et le menu qui apparaît après le clic.*

**Conseil du formateur :** prenez le temps de découvrir le menu. Ne cliquez pas au hasard sur les éléments que vous ne connaissez pas encore.

Cet exemple montre notre niveau d'explication : nous ne supposons pas que l'apprenant connaît déjà la souris, le bouton gauche ou la barre des tâches. Si une notion est nouvelle, elle sera expliquée avant d'être utilisée.

## 4. La progression générale du module

Nous ne commencerons pas directement par les fonctions avancées de Word. Il faut d'abord construire les bases.

Voici le plan pédagogique provisoire. Il sera ajusté après l'analyse de toutes les captures d'écran.

1. **Module 1 — Découvrir l'informatique**  
   Comprendre ce qu'est un ordinateur, à quoi il sert, les principales parties d'un ordinateur et les règles de base pour bien l'utiliser.

2. **Module 2 — Découvrir Windows**  
   Comprendre le bureau, les icônes, le menu Démarrer, la barre des tâches, les fenêtres et les principales commandes.

3. **Module 3 — Utiliser la souris et le clavier**  
   Apprendre à cliquer, double-cliquer, faire un clic droit, déplacer la souris, utiliser les touches principales et saisir du texte.

4. **Module 4 — Gérer les fichiers et les dossiers**  
   Créer un dossier, enregistrer un fichier, copier, déplacer, renommer, supprimer et retrouver un document.

5. **Module 5 — Découvrir Microsoft Word**  
   Comprendre l'interface de Word, créer un document, saisir du texte, sélectionner, corriger et mettre en forme.

6. **Module 6 — Mettre en forme un document**  
   Utiliser les polices, les tailles, les couleurs, les titres, les paragraphes, l'alignement, les listes et les espacements.

7. **Module 7 — Enregistrer et imprimer**  
   Enregistrer correctement un document, choisir son emplacement, comprendre les formats de fichier et préparer l'impression.

8. **Module 8 — Exercices pratiques et évaluation**  
   Réaliser un travail complet : créer un document, le mettre en forme, l'enregistrer et le retrouver.

Cette progression est volontairement logique : l'apprenant découvre d'abord l'environnement, puis apprend à manipuler les fichiers, et enfin utilise Word pour produire ses propres documents.

Si les captures couvrent déjà certains chapitres, nous les exploiterons. Si une notion importante n'est pas illustrée, nous identifierons précisément la capture complémentaire à réaliser.

## 5. La charte graphique du manuel Word

Nous allons créer une identité visuelle cohérente. Le document doit être agréable à lire pendant une longue séance de formation, aussi bien sur écran qu'après impression.

Je recommande une présentation moderne, sobre et professionnelle, inspirée des manuels de formation informatique.

### A. Police de caractères : Poppins

La police s'appelle **Poppins**.

| Élément | Police | Taille recommandée |
|---|---|---:|
| Titre de couverture | Poppins Bold | 30–36 pt |
| Titre de chapitre | Poppins Bold | 24 pt |
| Titre de section | Poppins SemiBold | 18 pt |
| Sous-section | Poppins Medium | 14 pt |
| Texte principal | Poppins Regular | 11,5–12 pt |
| Légende d'image | Poppins Italic | 9–10 pt |
| Conseil ou remarque | Poppins Medium | 10,5–11 pt |

Nous utiliserons le gras pour mettre en évidence les notions importantes, mais sans transformer chaque phrase en texte gras.

L'italique sera réservé notamment aux termes étrangers, aux légendes et à certaines remarques.

Les couleurs seront utilisées avec modération. Elles doivent guider la lecture, pas distraire l'apprenant.

### B. Palette de couleurs

- **Teal — #0F766E :** titres principaux et repères pédagogiques.
- **Navy — #0F172A :** texte et titres secondaires.
- **Bleu clair — #E0F2FE :** encadrés explicatifs.
- **Gris clair — #F1F5F9 :** fonds discrets et zones de séparation.
- **Orange discret :** avertissements et erreurs à éviter.

## 6. La mise en page Word : les règles que nous respecterons

La mise en page sera définie dès le départ, puis appliquée à tout le document.

| Paramètre | Règle recommandée |
|---|---|
| Format | A4, portrait |
| Marges | Environ 2,5 cm |
| Police | Poppins |
| Interligne | 1,5 pour le texte principal |
| Alignement | Justifié pour les paragraphes |
| Espacement | 6 à 8 pt après les paragraphes |
| Pagination | Automatique en pied de page |

### Pourquoi le texte sera justifié ?

Le texte justifié permet d'obtenir des paragraphes dont les bords gauche et droit sont alignés. Cela donne au document une présentation soignée.

Cependant, nous vérifierons les espacements entre les mots. Si une ligne présente des espaces excessifs, nous corrigerons la formulation ou la mise en page.

### Pourquoi utiliser un interligne de 1,5 ?

Un interligne de 1,5 laisse suffisamment d'espace entre les lignes pour faciliter la lecture.

Il permet également aux apprenants de prendre des notes ou d'annoter le document lorsqu'il est imprimé.

Nous ne l'appliquerons pas aveuglément aux légendes, aux tableaux ou aux références : ces éléments pourront avoir un espacement adapté.

### Les titres seront de véritables styles Word

Nous utiliserons les styles intégrés :

- **Titre 1** pour les chapitres.
- **Titre 2** pour les grandes sections.
- **Titre 3** pour les sous-sections.

Cela permettra de générer automatiquement une table des matières, de naviguer dans le document et de modifier globalement les titres sans devoir les corriger un par un.

## 7. Comment nous allons utiliser les captures d'écran

Tes captures constituent la matière première du manuel.

Nous allons les traiter avec méthode.

1. **Identifier la capture**  
   Nous déterminerons ce qu'elle représente : une fenêtre, un menu, un bouton, une boîte de dialogue ou une procédure.

2. **Comprendre son rôle pédagogique**  
   Nous déciderons quelle notion elle doit expliquer et à quel endroit du chapitre elle sera placée.

3. **Préparer une illustration**  
   Nous conserverons l'original et créerons une copie annotée si nécessaire.

4. **Ajouter des repères visuels**  
   Nous pourrons ajouter des flèches, des numéros, des encadrements ou des zones de surbrillance.

5. **Rédiger la légende**  
   Chaque image aura un numéro et une légende explicative.

6. **Vérifier la lisibilité**  
   Nous contrôlerons que les textes de la capture restent visibles dans le document Word, y compris après impression.

### Convention d'annotation

- **Flèche rouge :** indique l'endroit où l'apprenant doit cliquer.
- **Numéro bleu ou teal :** indique l'ordre des étapes.
- **Encadrement :** attire l'attention sur une zone importante.
- **Légende :** explique ce que l'image permet de comprendre.

Nous éviterons de placer trop de flèches sur une seule capture. Une image doit expliquer une idée principale. Si elle devient trop chargée, nous la diviserons en deux illustrations.

Les annotations définitives seront réalisées sur les propres captures du dépôt, en respectant leur contenu réel. Les images d'exemple trouvées ailleurs ne remplaceront pas les captures originales de l'apprenant.

## 8. Le processus de production : de la capture au manuel final

Nous allons travailler par étapes, sans brûler les phases.

### Cycle de production d'un chapitre

1. Inventaire des captures disponibles.
2. Identification des notions à enseigner.
3. Construction du plan du chapitre.
4. Rédaction pédagogique en français simple.
5. Préparation des illustrations annotées.
6. Intégration dans le document Word.
7. Relecture pédagogique et technique.
8. Validation du chapitre.

Nous ne considérerons pas un chapitre comme terminé simplement parce que son texte est rédigé.

Il devra être vérifié sur plusieurs points :

- L'explication est-elle compréhensible pour un débutant ?
- Les étapes sont-elles dans le bon ordre ?
- Les captures correspondent-elles réellement aux explications ?
- Les boutons et les menus décrits sont-ils visibles ?
- Les exercices permettent-ils de pratiquer la notion ?
- La mise en page est-elle correcte ?

## 9. Comment nous allons contrôler la qualité du manuel

Avant la publication, nous effectuerons une véritable vérification éditoriale.

### Contrôle pédagogique

Nous vérifierons que le vocabulaire est simple, que les notions sont expliquées avant leur utilisation et que les exercices correspondent aux leçons.

### Contrôle technique

Nous vérifierons les manipulations Windows et Word, les noms des menus, les boutons, les raccourcis clavier et les différences éventuelles entre les versions de Windows ou de Microsoft Word.

Lorsque l'apparence d'une fenêtre dépend de la version du logiciel, nous le préciserons au lieu de présenter une seule interface comme universelle.

### Contrôle visuel

Nous vérifierons :

- Les titres et sous-titres.
- Les marges et les espacements.
- Les images et leurs légendes.
- Les tableaux.
- Les numéros de page.
- La table des matières.
- Les pages qui risquent d'être trop vides ou trop chargées.

### Contrôle final

Nous ouvrirons le fichier Word pour vérifier qu'il est utilisable, puis nous examinerons également son rendu PDF afin de détecter les problèmes d'impression ou de pagination.

## 10. Ce que tu recevras à la fin

Le dépôt GitHub restera la source officielle du projet.

Lorsque le manuel sera suffisamment complet et validé, nous préparerons :

### Manuel de formation — Word
Document modifiable, organisé et prêt à être utilisé en formation.

### Version PDF
Version stable pour lecture, partage et impression.

### Illustrations pédagogiques
Captures annotées conservées dans le dépôt, pour faciliter les futures mises à jour.

Nous pourrons également conserver les sources de rédaction et la documentation du projet, afin que le manuel puisse évoluer si Windows ou Word change.

## Ma recommandation finale pour ce projet

Je te recommande de ne pas commencer immédiatement par la mise en forme de toutes les captures.

La première véritable étape de conception sera **l'audit pédagogique du dépôt** :

1. Examiner toutes les captures disponibles.
2. Les classer par thème et par ordre d'apprentissage.
3. Identifier les notions déjà couvertes.
4. Repérer les notions manquantes.
5. Construire le plan définitif du module.
6. Définir la charte Word.
7. Commencer la rédaction du premier chapitre.

C'est cette méthode qui nous permettra de produire un manuel cohérent, plutôt qu'un ensemble de pages indépendantes.

**Notre exigence sera simple : chaque page doit enseigner quelque chose, chaque illustration doit aider à comprendre, et chaque chapitre doit permettre à l'apprenant de progresser réellement.**

---

## Consignes aux futurs chats et intervenants

- Lire ce guide avant de commencer ou de reprendre le travail sur le manuel.
- Consulter le contenu réel du dépôt et les captures avant de rédiger ou de modifier le document.
- Ne jamais prétendre avoir examiné une image, créé un fichier ou poussé un changement sans l'avoir réellement fait.
- Préserver les captures originales ; annoter uniquement des copies.
- Respecter la progression pédagogique, le français simple, la charte Poppins et les règles de mise en page décrites ci-dessus.
- Avancer chapitre par chapitre, avec vérification et validation.
- Ne pas déclarer le manuel complet tant que les chapitres prévus, les illustrations, les exercices et les contrôles de qualité ne sont pas réalisés.
- Documenter les modifications importantes dans Git et conserver les versions utiles.
