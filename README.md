# Insertion photos Word — complément Office.js

Complément Word (volet Office.js) qui insère automatiquement vos photos sur des
pages **A4 paysage**, avec un choix automatique du modèle selon le nombre de
photos et leur orientation (portrait / paysage), en optimisant le placement pour
minimiser le vide sur chaque page — **sans limite de nombre de pages**.

## Fonctionnalités

- Sélection multiple de photos **ou d'un dossier entier** (une série = un dossier = un
  document Word ; fichiers triés par nom, sous-dossiers inclus). Bouton « Tout effacer »
  entre deux séries.
- **Qualité maximale, aucune compression** : les fichiers JPEG/PNG sont insérés avec
  leurs octets d'origine, quel que soit le poids du document (une photo de 50 Mo ajoute
  ~50 Mo au fichier). L'image est simplement affichée à la taille de sa case, sa
  résolution native reste intacte pour l'impression et les agrandissements.
- **NEF / NRW (Nikon RAW)** : le raw ne pouvant pas être rendu par Word, le complément
  extrait l'**aperçu JPEG intégré** au NEF (pleine résolution sur la plupart des
  boîtiers Nikon récents) et l'insère — c'est la conversion de format envisagée. Si le
  fichier ne contient pas d'aperçu exploitable, il est signalé et ignoré : convertissez-le
  alors en JPEG côté boîtier/logiciel. Une conversion préalable NEF → JPEG reste
  recommandée pour une qualité optimale.
- Détection automatique de l'orientation de chaque photo.
- **Modèles de page A4 paysage** (marges : 2 cm gauche/droite, 1 cm haut/bas ;
  les photos occupent le maximum de hauteur et sont centrées verticalement) :

  | Modèle | Grille | Capacité |
  |---|---|---|
  | 1 photo pleine page | 1 × 1 | 1 |
  | 2 photos paysage empilées | 2 × 1 | 2 |
  | 2 photos portrait côte à côte | 1 × 2 | 2 |
  | 3 photos (1 grande + 2) | 2 rangées | 3 |
  | 4 photos | 2 × 2 | 4 |
  | 5 photos (2 + 3) | 2 rangées | 5 |
  | 6 photos | 2 × 3 | 6 |
  | **8 photos (2 lignes de 4)** | 2 × 4 | 8 |
  | 12 photos | 3 × 4 | 12 |
  | 16 photos | 4 × 4 | 16 |

- **Mode automatique** : répartit les photos en privilégiant
  1) aucune case vide quand c'est évitable, 2) le moins de pages possible,
  3) les plus grandes photos possibles — **nombre de pages illimité**.
  Les portraits vont par paires dans des pages « 2 photos portrait » ; un portrait
  isolé rejoint le lot paysage. Exemples :
  - 8 photos paysage → 1 page « 2 lignes de 4 »
  - 2 portraits → 1 page « 2 photos portrait »
  - 10 photos → 1 page 2×2 + 1 page 2×3
  - 100 photos → 7 pages, sans case vide
- **Pèle-mêle 2 pages / 3 pages** : éclate toutes les photos sélectionnées sur
  exactement 2 ou 3 pages, avec le mélange de tailles qui minimise le vide
  (s'il n'y a pas assez de place, le complément ajoute automatiquement les pages
  nécessaires).
- **Grandes photos (> 10 Mo)** : placées en **grand format (demi-page A4)**
  (pages « 2 photos paysage empilées ») en mode automatique, et dans les cases
  demi-page en pèle-mêle. Dans le volet, badges **GF-P** / **GF-L** (grand format
  portrait/paysage), **P** (portrait, carrés compris), **L** (paysage).
- **Mode manuel** : un seul modèle pour toutes les photos (l'orientation opposée est
  adaptée à la cellule). Dans la liste, les modèles standards sont préfixés **« a. »**
  (motif = photos par ligne, ex. « a. 4 photos : 2 / 2 ») et les modèles à orientation
  imposée **« p. »** (motif P/L par case, ex. « p. 4 photos : P+L / L+P ») ; les
  portraits vont dans les cases P, les paysages dans les cases L, les photos en trop
  remplissent les cases libres. Dispositions perso fournies :
  portrait+paysage / paysage+portrait · 4 paysages (2+2) · 3 portraits ·
  9 paysages (3×3) · 3 portraits / 2 paysages / 3 portraits ·
  2 paysages / 1 paysage / 2 paysages.
- **Photos en ligne, alignées par rangées** : chaque rangée du modèle est un
  paragraphe centré ; chaque photo est redimensionnée exactement à sa case du plan
  et l'espace restant de la rangée est réparti au-dessus/en-dessous — la géométrie
  du plan est respectée page entière, avec un minimum de vide. Aucun tableau
  n'est inséré. Pour déplacer une photo librement ensuite : clic droit >
  **Habillage du texte > Derrière le texte** (à régler au cas par cas : Word sur
  le web n'accepte pas la transformation automatique en images flottantes).
- Options : mise en page A4 paysage automatique du document, conservation de l'ordre
  de sélection.
- Aperçu du **plan d'insertion** (pages, modèles, nombre de photos par page) avant
  insertion.
- **Outils du document** (après insertion), applicables à **toutes les pages ou à une
  page choisie** dans un sélecteur :
  - *Redimensionnement proportionnel* : même hauteur / même largeur / taille
    identique, sur la plus petite ou sur la plus grande (agrandissements limités à
    la zone utile) ;
  - *Positionnement* : aligner le bord gauche/centre/droit, aligner le bord haut en
    haut ou le bord bas en bas, espacement équitable horizontal et vertical ;
  - *Réorganisation* : reconstruit la page choisie avec le modèle sélectionné dans
    la liste (utile après réorganisation manuelle).

## Structure

```
serve.js                   Serveur HTTPS local (npm run serve)
manifest.xml               Manifeste du complément (à charger dans Word)
src/taskpane/
  taskpane.html            Interface du volet
  taskpane.css             Styles
  taskpane.js              Lecture des photos, insertion Word (Word.js)
  layouts.js               Catalogue des modèles + algorithme de placement (autonome, testé)
  nef-preview.js           Extraction de l'aperçu JPEG intégré aux NEF (autonome, testé)
  commands.html/js         Stub de commandes (FunctionFile du manifeste)
assets/                    Icônes du complément (16/32/80 px)
test/layouts.test.js       Tests Node de l'algorithme de placement
test/nef-preview.test.js   Tests Node de l'extraction NEF
tools/make_icons.py        Génération des icônes (PNG pur Python)
```

## Tests

```bash
npm test    # placement + extraction NEF (Node, sans dépendance)
npm run check
```

## Installation et utilisation pas à pas

Le volet du complément doit être servi en **HTTPS** sur `https://localhost:3000`
(exigence d'Office.js). Le script `serve.js` fait tout : il génère les certificats
de développement Office et sert le dossier.

### 1. Installer Node.js (une seule fois)

Téléchargez et installez la version LTS depuis https://nodejs.org (choix par défaut
à chaque étape). Vérifiez dans un terminal (`cmd`) :

```bat
node --version
```

### 2. Préparer le dossier (une seule fois)

Ouvrez un terminal dans le dossier du projet (tapez `cmd` dans la barre d'adresse de
l'Explorateur, ou clic droit > « Ouvrir dans le terminal »), puis :

```bat
npm install
```

### 3. Servir le dossier (à chaque session)

```bat
npm run serve
```

- Au premier lancement, Windows peut afficher une demande d'installation du
  certificat de développement : acceptez-la (« Oui »), c'est ce qui rend le HTTPS
  de confiance pour Word.
- Laissez la fenêtre ouverte tant que vous utilisez le complément
  (`Ctrl+C` pour arrêter). Vous devez pouvoir ouvrir
  https://localhost:3000/src/taskpane/taskpane.html dans votre navigateur sans
  alerte de sécurité (l'aperçu affichera une page du volet, c'est normal).

### 4. Charger le complément dans Word (une seule fois par machine)

1. Ouvrez Word (document vierge).
2. Onglet **Insertion** > **Compléments** (ou **Obtenir des compléments**) >
   **Mes compléments**.
3. Dans la fenêtre « Compléments Office », onglet **Mes compléments**, cliquez
   **Charger mon complément** (Upload My Add-in).
4. Sélectionnez le fichier `manifest.xml` du dossier du projet.
5. Le bouton **Insérer des photos** apparaît dans l'onglet **Accueil**, groupe
   **Photos**. Cliquez dessus pour ouvrir le volet.

### 5. Utilisation

1. Dans le volet : **Choisir un dossier…** (une série = un dossier) ou
   **Choisir des photos…**.
2. Vérifiez le **plan d'insertion** (pages, modèles, photos par page) et
   ajustez : mode **Automatique**, **Pèle-mêle 2 pages**, **Pèle-mêle 3 pages**
   ou **Modèle manuel** (ex. « 8 photos (2 lignes de 4) »).
3. Cliquez **Insérer les photos** : le document passe en A4 paysage (option
   active) et les pages sont créées à la fin du document, photos alignées par
   rangées selon le plan. Pour un déplacement libre d'une photo : clic droit >
   Habillage du texte > Derrière le texte.
4. **Tout effacer**, puis passez au dossier suivant (un document Word par série :
   enregistrez sous un nouveau nom avant la série suivante).

### Variante Word sur le web

Avec `npm run serve` en marche, ouvrez https://www.office.com/launch/word,
créez un document, puis **Insertion** > **Compléments** > **Charger mon
complément** > `manifest.xml`. Le navigateur accède à `https://localhost:3000`
de votre machine, comme Word.

### Déploiement durable (optionnel)

Pour distribuer le complément sans serveur local, publiez le manifeste via
l'**Espace d'administration Microsoft 365** (Intégration > Applications Office)
et servez les fichiers statiques depuis un hébergement HTTPS de production (les
URL `SourceLocation` du manifeste sont alors à mettre à jour).

### Important : Office 2024 / Office perpétuel (clé d'activation)

Les versions **perpétuelles** d'Office (2021, 2024 avec clé d'activation) **ne prennent pas
en charge le chargement de compléments de test** : ni le bouton « Charger mon complément »
dans « Mes compléments », ni l'onglet « Dossier partagé ». Ces mécanismes sont réservés à
**Microsoft 365** (abonnement). Sur Office 2024, utilisez **Word sur le web**
(https://www.office.com/launch/word) avec `npm run serve` en marche : Insertion >
Compléments > « Charger mon complément » > `manifest.xml`.

## Limites connues

- La mise en page A4 paysage est appliquée à la **première section** du document ;
  `section.pageSetup` nécessite une version récente de Word. En cas d'échec, le volet
  affiche un avertissement : réglez la mise en page manuellement
  (*Mise en page → Orientation → Paysage*, *Taille → A4*).
- Les photos sont insérées **en ligne** (Word sur le web ne permet pas de poser
  des images flottantes de façon fiable via l'API) : le déplacement libre se
  règle photo par photo via l'habillage du texte.
- EXIF : l'orientation des photos est respectée quand le navigateur applique
  l'orientation EXIF (cas des navigateurs récents) ; sans cela, une photo tournée
  apparaîtrait dans son sens brut.
