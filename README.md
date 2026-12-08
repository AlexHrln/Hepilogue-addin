# Hépilogue – Saisie (complément Excel)

Panneau latéral pour corriger ou ajouter les données brutes de paiement du mois, sans aller dans les tables.
Il fonctionne dans Excel pour Microsoft 365 (Mac, Windows, web) sur le classeur partagé dans SharePoint.

## Ce que fait le panneau

**L'opération de l'onglet actif**
- Le panneau affiche l'opération de l'onglet où vous êtes. Changez d'onglet : il suit. Sur un onglet sans opération (indices, tables…), il garde la dernière.
- Il reconnaît l'onglet d'une opération :
  1. par ses noms locaux `Nom_operation` et `Mois_en_cours` — un onglet créé en copiant le tableau de bord (clic droit › Déplacer ou copier › Créer une copie) les a d'office ;
  2. sinon par les noms du classeur, s'ils pointent vers cet onglet ;
  3. sinon par le nom de l'onglet, s'il correspond à une opération connue (majuscules, espaces et tirets ignorés : « Fourmies Jeanne III » = FOURMIES-JEANNEIII).
- Le mois est celui de l'onglet (cellule `Mois_en_cours`, ou C3). On peut en choisir un autre dans l'en-tête du panneau.
- Si l'onglet change pendant une saisie, la fiche reste ouverte ; le panneau passe à la nouvelle opération quand vous la quittez.

**Situations sans date de réception**
- Un bandeau orange s'affiche quand une situation chargée pour l'opération affichée n'a pas de `Date_Réception` dans BDD_Paiements : ses paiements ne sont rattachés à aucun mois et manquent au tableau de bord. Le bandeau ne concerne que l'opération affichée.
- « Compléter » liste ces situations (par fichier PDF) et propose la date lue à la fin du nom du fichier (`…___260612.pdf` → 12/06/2026), à vérifier avant d'enregistrer. La date est écrite sur toutes les lignes de la situation.

**Paiements du mois**
- Il liste les entreprises payées ce mois-ci, mandataire puis sous-traitants, lot par lot. Quand une entreprise a plusieurs lignes dans BDD_Paiements pour le même mois et le même lot, elles sont cumulées en une seule, comme dans le tableau de bord.
- Une entreprise s'ouvre en fiche avec les montants cumulés du mois et les champs corrigés :
  - avancement total, part propre, révision et avance HT, par taux de TVA ;
  - coefficient de révision, TVA autoliquidée ;
  - retenue de garantie, pénalités, autres retenues, remboursement d'avance ;
  - montant payé TTC.
- « Ajouter une ligne » crée un paiement pour l'opération affichée. Choisir une entreprise connue remplit son rôle, son mandataire, son lot et l'autoliquidation. La date de réception est proposée dans le mois affiché, puisque c'est elle qui rattache la ligne au mois.

Quand plusieurs lignes sont cumulées, une correction est reportée sur la dernière ligne extraite (l'écart entre l'ancien et le nouveau cumul) ; les autres lignes ne changent pas et le total reste juste. Un nouveau coefficient de révision s'applique à toutes les lignes du mois.

Les montants se saisissent à la française (`12 345,67`) ou par calcul (`=1000*1,2`).

**Référentiel** — lots et entreprises de l'opération affichée
- Toucher un lot ou une entreprise ouvre sa fiche : modifiez puis « Enregistrer », ou « Supprimer ».
- Renommer un lot ou une entreprise : le panneau indique où l'ancien nom est utilisé (entreprises, paiements, avancement de la même opération) et propose de le remplacer partout. Sans ce report, ces lignes ne seraient plus rattachées dans le tableau de bord.
- Supprimer : le panneau prévient si le nom est encore utilisé. Seule la ligne du référentiel est supprimée ; les paiements et l'avancement ne sont jamais supprimés.
- Un doublon (même lot, ou même entreprise sur le même lot, dans l'opération) est refusé.
- Ajouter une opération : elle est inscrite dans la liste des opérations reconnues par l'extraction (feuille masquée « Liste des opérations »). Elle apparaît dans le tableau de bord dès son premier lot, que le panneau propose d'ajouter aussitôt.
- Ajouter un lot dans BDD_Marches, avec ses montants et sa révision.
- Ajouter une entreprise dans BDD_ST : mandataire ou sous-traitant, montants, avance.

**Présentation**
- L'en-tête reprend un cartouche de plan : l'opération, le mois, le total payé du mois et, s'il y a lieu, les situations sans date de réception. Pendant une saisie, il se réduit à l'opération et au mois.
- Une valeur corrigée est surlignée en jaune ; l'ancienne valeur s'affiche en dessous.
- La police (Archivo, licence libre SIL OFL, dans `src/fonts/`) est hébergée avec le panneau : aucun appel à un service extérieur.

## Ce que le panneau ne fait pas

Il ne calcule rien et ne contrôle rien. Il écrit dans les tables ; Excel recalcule et le tableau de bord affiche le résultat.

## Sécurités d'écriture

- Les colonnes calculées ne sont jamais écrites. Sur une ligne ajoutée, leurs formules sont recopiées.
- Seules les cellules modifiées sont écrites.
- Avant d'écrire, la table est relue et la ligne retrouvée par ses valeurs. Si un collègue l'a modifiée entre-temps, rien n'est écrit et le panneau le signale.
- Un texte qui ressemble à un nombre ou à une date (n° de facture `25-02-34`) reste du texte.
- Aucune colonne n'est ajoutée aux tables : le flux Power Automate n'est pas concerné.
- Aucune donnée ne quitte le classeur. **Ne déposez jamais le classeur dans le dossier hébergé.**

## Mise en service

### 1. Héberger les fichiers en HTTPS

**Option A — GitHub Pages**
1. Sur github.com, créez un dépôt `hepilogue-addin` (public : seul le code est publié).
2. « Add file » › « Upload files » : glissez tout le contenu du dossier.
3. « Settings » › « Pages » › « Deploy from a branch », branche `main`, dossier `/ (root)`.
4. Adresse : `https://<compte>.github.io/hepilogue-addin`. Vérifiez que `…/src/taskpane.html` s'ouvre dans un navigateur.

**Option B — Azure Static Web Apps**
1. Portail Azure › Static Web Apps › Créer, plan « Free », source « Other », puis copiez le jeton de déploiement.
2. Dans le Terminal, depuis le dossier : `npx @azure/static-web-apps-cli deploy ./ --deployment-token <jeton> --env production`

SharePoint ne convient pas à l'hébergement : il télécharge les fichiers `.html` au lieu de les afficher.

### 2. Adapter le manifeste

```
cd ~/Downloads/hepilogue-addin
./configurer.sh https://<compte>.github.io/hepilogue-addin
```
Le fichier `manifest-production.xml` est créé. À défaut, remplacez dans `manifest.xml` toutes les occurrences de `https://localhost:3000` par votre adresse.

### 3. Tester sur votre Mac, sur une copie du classeur

1. Quittez Excel.
2. Finder › Aller › Aller au dossier `~/Library/Containers/com.microsoft.Excel/Data/Documents/`. Créez-y un dossier `wef` s'il n'existe pas, puis copiez-y `manifest-production.xml`.
3. Rouvrez Excel. Onglet Insertion › Compléments › Mes compléments : choisissez « Hépilogue – Saisie ». Le bouton **Saisie** apparaît ensuite dans l'onglet Accueil.

### 4. Déployer pour l'équipe

1. admin.microsoft.com › Paramètres › Applications intégrées › Charger des applications personnalisées.
2. Type « Complément Office », chargez `manifest-production.xml`.
3. Choisissez les utilisateurs ou le groupe, puis déployez. Le bouton **Saisie** apparaît sous quelques heures (24 h au plus).
4. Retirez ensuite le manifeste du dossier `wef` de votre Mac.

## Adapter le panneau

Tout est dans `src/js/00-config.js` :
- `paiement.matrix` et `paiement.fields` : les champs affichés dans la fiche d'un paiement (ajouter ou retirer une ligne suffit) ;
- `paiement.identity` : les champs demandés pour une nouvelle ligne ;
- `lot` et `entreprise` : les champs des fiches du référentiel ;
- `tables` et `dashboard` : les noms des tables et des cellules nommées.

## Mettre à jour le panneau

Les utilisateurs n'ont rien à faire : le manifeste ne contient que l'adresse du panneau, pas son code. Il suffit de remplacer les fichiers sur GitHub et d'augmenter le numéro `?v=…` dans `src/taskpane.html` (il force les postes à recharger les scripts). Chaque poste prend la nouvelle version à la prochaine ouverture du panneau, au plus tard une dizaine de minutes après la publication (délai du cache de GitHub Pages).

Le manifeste ne change que si l'adresse d'hébergement, le nom, les icônes ou le bouton du ruban changent. Dans ce cas : augmentez `<Version>` dans le manifeste, puis rechargez-le dans le centre d'administration, sur la fiche du complément (Applications intégrées).

Si une ancienne version reste affichée sur Mac, quittez Excel et videz le dossier `~/Library/Containers/com.microsoft.Excel/Data/Library/Application Support/Microsoft/Office/16.0/Wef/`.
