# S&S Portfolio Manager

Application Google Apps Script du portefeuille S&S (3Digit). Le dossier à copier dans Google ne contient que les quatre fichiers d’origine.

## Fichiers à coller dans Apps Script

Tout est dans `apps-script/` :

| Fichier | Rôle dans Google |
| --- | --- |
| `Code.gs` | Serveur |
| `Index.html` | Page |
| `Styles.html` | Feuille de style incluse par `Index.html` |
| `appsscript.json` | Manifeste (fuseau `Europe/Paris`, services avancés Sheets et People) |

Le nom `Styles` doit rester tel quel : `Index.html` appelle `include('Styles')`.

Dans l’éditeur Apps Script : coller les trois fichiers visibles, puis afficher le fichier manifeste `appsscript.json` dans les paramètres du projet et y coller le quatrième. Les services avancés Google Sheets et People API doivent être activés.

## Ce qui n’est pas à copier

`test/` et `package.json` servent uniquement à exécuter le code ici, sans le Google Sheet Airbus Helicopters. Ils ne font pas partie du projet Apps Script.

Le cahier des charges appliqué est dans `cahier-des-charges-topics.txt`. Les identifiants techniques (`PROJECTS`, `apiSaveProject`, `ProjectModule`, `#projectOverlay`, `.project-modal`, `openProjectRowModal`) restent inchangés. Seuls les textes visibles listés dans ce cahier passent de Project à Topic. Le sous-titre de jalon `February • Call For Proj.` est conservé.

Les colonnes sont reconnues par un rôle (`ID`, `TOPIC_TYPE`, `NAME`, `OWNER_3D`, …) et non plus par une position fixe. L’onglet maître est trouvé d’abord par le gid `1419181878`, puis par les alias de nom. Les clés de cache sont en `V6_`.

## Voir l’interface

```bash
npm start
```

Ouvre la page servie par cette commande. C’est la vraie interface, branchée sur un classeur d’exemple en mémoire. La page d’accueil reprend les colonnes du Sheet Airbus (voir plus bas) avec des topics fictifs. L’adresse `/classic` reprend un ancien classeur sans colonne Topic type. Rien de tout cela n’écrit dans le Google Sheet Airbus.

## Structure du Sheet Airbus

`test/fixtures/airbus-sheet-structure.csv` reprend l’export CSV de l’onglet `S&S Projects Database` :

- lignes 1 à 4 telles quelles : totaux et `CATEGORIES`, catégories, années (`2 026` écrit avec une espace fine insécable), 139 titres de colonnes avec leurs espaces et retours à la ligne ;
- lignes 5 et suivantes : quatre topics **fictifs** (ES-0001 à ES-0004). Aucune donnée réelle n’est dans ce repo public.

Les totaux de la ligne 1 sont ceux des topics fictifs. Un export CSV ne contient ni fusions, ni listes déroulantes, ni formules : `buildAirbusWorkbook()` dans `test/gas-runtime.mjs` les ajoute. Les fusions suivent les blocs des lignes 2 et 3. Les listes sont posées sur les colonnes à valeurs de liste. Des formules sont posées sur `Project complexity score`, `Project complexity label`, `SCORE /100`, `Score Priority` et sur les totaux. Ces trois éléments sont supposés : à corriger ici si le Sheet diffère.

`test/fixtures/airbus-budget-tab.csv` reprend de la même façon l’onglet `BUDGET` du classeur : 12 colonnes (`Topic ID S&S`, budget 2026 à 2032, `Forum`, `Funding Level 1`, `Funding Level 2`, `WBS elements`), les quatre lignes d’en-tête telles quelles, puis des lignes **fictives**, une par ligne de financement (un topic peut en avoir plusieurs). L’appli ne doit pas le prendre pour l’onglet maître, et le gel d’un jalon le recopie tel quel. Les fusions et les listes de cet onglet sont supposées, comme pour l’onglet maître.

## Onglet BUDGET dans l’appli

L’onglet est trouvé par son nom (`BUDGET`, `Budget`, `Budget lines`, `Topics Budget`) et lu une fois en arrière-plan au démarrage, sans bloquer le tableau. Ses lignes sont rattachées aux topics par la colonne `Topic ID S&S`.

- **Vue détaillée d’un topic** : une catégorie « BUDGET tab » liste les lignes du topic, regroupées sous les sous-catégories de l’onglet (`Budget`, `Funding`). Les cellules se modifient sur place et « + Add budget line » ajoute une ligne, dont on choisit le Forum (obligatoire). Les lignes ajoutées sont écrites **à la fin de l’onglet**, avec les listes, formats de nombre et formules de la dernière ligne, mais sans ses bordures ni sa mise en forme. Les cellules à formule restent en lecture.
- **Une ligne par Forum** : la colonne `Forum` de l’onglet sert de type de ligne. À la création d’un topic, le formulaire propose une ligne par choix de la liste Forum (6 aujourd’hui), avec le Forum verrouillé (🔒) ; on peut en ajouter d’autres pour le Forum de son choix. Le serveur ajoute de lui-même les Forums manquants. Sur un topic existant, la première ligne de chaque Forum garde son Forum, et le serveur refuse tout changement qui laisserait un Forum du topic sans ligne. Une duplication reprend les lignes du topic source et complète les Forums manquants.
- **Tableau** : un petit bouton sur l’ID déplie les lignes BUDGET du topic sous sa ligne, avec « Open in topic » pour ouvrir la fiche. En mode « Edit table », les cases de ce petit tableau se modifient sur place, sans changer sa taille ni son style (Entrée valide, Échap annule ; Forum et Funding ouvrent leur liste). Les cases modifiées passent en jaune clair et partent avec « Save to sheet », comme le reste du tableau ; « Discard » les annule.

Le type de ligne est la colonne titrée `Forum`. Sans elle, l’appli prend une colonne à liste titrée `Budget type`, `Line type`, `Type`, `Nature` ou `Category` ; sans aucune des deux, un nouveau topic reçoit une seule ligne vide. Les listes du classeur de test ont six Forums fictifs (Alpha à Zeta).

Les écritures suivent les mêmes règles que l’onglet maître : verrou, contrôle des en-têtes, garde de conflit (valeur d’origine envoyée avec chaque cellule), périmètre 3Digit du topic et droits par catégorie (`BUDGET` dans « Category access »).

## Chargement et réactivité

- Ouverture : 10 topics s’affichent tout de suite, puis le reste arrive par paquets de 1 000 lignes. Pendant ce chargement l’appli est en **lecture seule** (bandeau orange, « + Add Topic » grisé). Les paquets sont gardés en cache, si bien que l’ouverture suivante sert tout en un appel.
- En arrière-plan, hors de la file d’enregistrement : l’onglet BUDGET, puis les onglets de jalons déverrouillés (ouverts ensuite sans attente).
- Les listes déroulantes alimentées par une plage sont lues en un seul appel `batchGet`.
- Les enregistrements sont optimistes : l’écran change tout de suite, l’écriture part dans une file, et l’écran revient en arrière si le Sheet refuse.

Quand l’équipe Sheet change les colonnes, remplacer les quatre premières lignes du CSV par le nouvel export, garder des lignes de topics fictives, puis lancer `npm test`.

## Lancer les tests locaux

```bash
npm test
```

Le test charge le vrai `Code.gs` dans un substitut des services Apps Script (Spreadsheet, Sheets API, Cache, Properties, Lock, Drive, People, Session). Le classeur local reprend la forme attendue par le code : quatre lignes d’en-tête, colonnes `Project ID S&S`, `Project Name` et `Dpt Owner 3D`, catégories fusionnées, feuilles `_SYS_USERS` et `_SYS_SNAPSHOTS`. Un second classeur place `Topic type` en colonne B et `Topic Name` en colonne C, avec des colonnes leurres (`Project ID internal`, `Forum 2027`, `Funding Level 1 2027`) et une année `2 026` écrite avec un espace insécable.

Une troisième série ouvre le classeur construit sur la structure Airbus : 139 colonnes, rôles trouvés par leur titre, 9 catégories, 56 colonnes budget de 2026 à 2032, listes, formules, mise à jour par un éditeur ESA, conflit, création d’un topic et gel d’un jalon. Quatre vérifications portent sur la structure de l’onglet `BUDGET`.

Une dernière série couvre 2 105 topics chargés par 10 puis par 1 000, et l’onglet `BUDGET` : lecture avec sous-catégories et listes, enregistrement et ajout de lignes, refus (valeur périmée, ligne d’un autre topic, colonnes changées, 3Digit hors périmètre, catégorie en lecture seule), recopie des formules, lignes par défaut à la création avec et sans colonne de type.

Cela couvre l’ouverture, le cache, les droits ADMIN / EDITOR / VIEWER, le mode démo, la création et la mise à jour chirurgicale, le rejet d’un conflit, la conservation des formules, la numérotation `ES-XXXX`, le gel et le verrouillage d’un jalon, la recherche d’annuaire, la création automatique des feuilles système, la résolution de l’onglet par gid, et le refus d’une création sans Topic type.

Cela ne remplace pas le classeur Airbus, ni les clics Déployer > Tester les déploiements et Déployer > Gérer les déploiements. Les quatre fichiers de `apps-script/` sont ceux à coller, puis à publier en nouvelle version du déploiement existant.
