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

Les colonnes sont reconnues par un rôle (`ID`, `TOPIC_TYPE`, `NAME`, `OWNER_3D`, …) et non plus par une position fixe. L’onglet maître est trouvé d’abord par le gid `1419181878`, puis par les alias de nom. Les noms de cache portent la version `CACHE_VERSION` (en haut de `Code.gs`, `V7` aujourd’hui) : on l’augmente quand le code change la lecture des colonnes, pour qu’un nouveau collage soit pris en compte tout de suite, sans toucher au Sheet. L’ancienne copie `PROP_SCHEMA_V6_…` des propriétés du script est supprimée au premier démarrage.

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

`test/fixtures/airbus-budget-tab.csv` reprend de la même façon l’onglet `BUDGET` du classeur : 13 colonnes (`Topic ID S&S`, budget 2026 à 2032, `Forum`, `Funding Level 1`, `Funding Level 2`, `WBS elements`, `Type`), les quatre lignes d’en-tête telles quelles, puis des lignes **fictives**, une par ligne de financement (un topic peut en avoir plusieurs). L’appli ne doit pas le prendre pour l’onglet maître, et le gel d’un jalon le recopie tel quel. Les fusions et les listes de cet onglet sont supposées, comme pour l’onglet maître.

`test/fixtures/airbus-footprint-tab.csv` reprend l’onglet `Footprint` : ligne 1 vide, « FOOTPRINT » en ligne 2, ligne 3 vide, titres `Topic ID S&S`, `Region`, `Country`, `Entity`, `Site`, `Deployment date` en ligne 4, puis des lignes **fictives** (un topic peut avoir plusieurs sites). `Region`, `Country`, `Entity` et `Site` sont des listes déroulantes ; leurs choix dans la copie de test sont inventés.

`test/fixtures/airbus-faq-tab.csv` reprend l’onglet `FAQ` : ligne 1 vide, « FAQ » en lignes 2 et 3, titres `user`, `Timestamp`, `Question`, `Answer` en ligne 4, puis trois questions **fictives**.

## Onglet BUDGET dans l’appli

L’onglet est trouvé par son nom (`BUDGET`, `Budget`, `Budget lines`, `Topics Budget`) et lu une fois en arrière-plan au démarrage, sans bloquer le tableau. Ses lignes sont rattachées aux topics par la colonne `Topic ID S&S`.

- **Vue détaillée d’un topic** : une catégorie « BUDGET tab » liste les lignes du topic, regroupées sous les sous-catégories de l’onglet (`Budget`, `Funding`). Les cellules se modifient sur place et « + Add budget line » ajoute une ligne, dont on choisit le Type (obligatoire). Les lignes ajoutées sont écrites **à la fin de l’onglet**, avec les formats de nombre et formules de la dernière ligne, mais sans ses bordures ni sa mise en forme. Leurs listes déroulantes sont celles que l’appli propose, prises dans les premières lignes de l’onglet (lignes 5 à 12), et non celles de la dernière ligne, qui peut en porter d’autres. Elles sont copiées case à case (comme un collage de la validation), donc elles gardent leur apparence (flèche ou puce) : une liste recréée par script prendrait le style par défaut de Google Sheets. Les cellules à formule restent en lecture. Le tableau n’a pas de colonne « Row ». Une ligne ajoutée se supprime avec ✕ en fin de ligne : une ligne pas encore enregistrée disparaît tout de suite ; une ligne déjà dans le Sheet passe barrée (↺ pour la garder) et sa ligne est supprimée de l’onglet BUDGET à l’enregistrement. La première ligne de chaque Type est la ligne par défaut du topic et ne se supprime pas (le serveur refuse aussi).
- **Une ligne par Type** : la colonne `Type` de l’onglet (NRC OPEX, NRC CAPEX…) sert de type de ligne. À la création d’un topic, le formulaire propose une ligne par choix de la liste Type (5 aujourd’hui), avec le Type verrouillé (🔒) ; on peut en ajouter d’autres pour le Type de son choix. Le serveur ajoute de lui-même les Types manquants. Sur un topic existant, la première ligne de chaque Type garde son Type, et le serveur refuse tout changement qui laisserait un Type du topic sans ligne. Une duplication reprend les lignes du topic source et complète les Types manquants. Le `Forum` est une colonne ordinaire, modifiable sur chaque ligne.
- **Tableau** : un petit bouton sur l’ID déplie les lignes BUDGET du topic sous sa ligne, avec « Open in topic » pour ouvrir la fiche. En mode « Edit table », les cases de ce petit tableau se modifient sur place, sans changer sa taille ni son style (Entrée valide, Échap annule ; les colonnes à liste ouvrent leur liste). Les cases modifiées passent en jaune clair et partent avec « Save to sheet », comme le reste du tableau ; « Discard » les annule.
- **Colonnes des années du tableau** (2026 (k€) à 2032) : sur l’onglet Topics en direct, chaque case additionne la colonne de l’année sur toutes les lignes BUDGET du topic. Le sélecteur « k€ View » propose « All BUDGET lines » puis un choix par Type (NRC OPEX, NRC CAPEX…) ; le tri par année et la colonne Total suivent ce choix. Ces cases se lisent seulement : on modifie les montants dans les lignes BUDGET (petit tableau déplié ou fiche topic), et la somme se met à jour dès l’enregistrement. Pendant la lecture de l’onglet BUDGET, ces cases, la ligne TOTAL et les cartes k€ restent vides (jamais un 0 trompeur) ; le panneau en bas à droite montre le chargement. Les onglets de jalons gelés et un classeur sans onglet BUDGET gardent les colonnes par année de l’onglet principal et l’ancien sélecteur.
- **Actuals et Commitments** : les colonnes de l’année en cours de l’onglet principal (`2026 Actuals`, `2026 Commitments`), sous la catégorie `ACTUALS / COMMITMENTS` (anciennement `BUDGET`, toujours acceptée, comme `REQUESTED`). Un titre de la forme « 2026 OPEX » ou « 2026 Actuals » est reconnu quelle que soit sa catégorie. Si l’onglet principal n’en a pas, l’appli prend les colonnes de l’onglet BUDGET dont le titre contient « Actual » ou « Commitment ». Les montants écrits comme du texte (« 1 234,5 », « 95 k€ », « (12) ») sont lus aussi. Dans la fiche d’un topic, les cases de la catégorie ACTUALS / COMMITMENTS sont deux fois moins larges (90 px), pour que les huit montants d’une année tiennent sur une ligne.

Le type de ligne est la colonne titrée `Type` (ou `Budget type`, `Line type`), trouvée par son titre en ligne 4 et non par sa position. Sans elle, un nouveau topic reçoit une seule ligne vide. Dans le classeur de test, la colonne `Type` est placée en fin d’onglet (sa vraie position n’est pas connue) avec cinq choix : `NRC OPEX`, `NRC CAPEX`, `RC`, `Savings`, `Revenues` (les trois derniers sont fictifs). Les Forums de test restent six valeurs fictives (Alpha à Zeta).

Les écritures suivent les mêmes règles que l’onglet maître : verrou, contrôle des en-têtes, garde de conflit (valeur d’origine envoyée avec chaque cellule), périmètre 3Digit du topic et droits par catégorie (`BUDGET` dans « Category access »).

## Onglet Footprint dans l’appli

L’onglet `Footprint` (trouvé par son nom, quelle que soit la casse) dit où un topic est déployé : une ligne par site, rattachée au topic par `Topic ID S&S`. Il remplace les colonnes `Region`, `Country`, `Entity` et `Site` de l’onglet principal. En attendant qu’elles soient supprimées à la main du Sheet, ces quatre informations se saisissent aux deux endroits ; l’appli n’a besoin d’aucun changement le jour où les colonnes disparaissent de l’onglet principal.

- **Vue détaillée d’un topic** (création et modification) : une catégorie « Footprint tab », après « BUDGET tab », fonctionne comme elle : `Region`, `Country`, `Entity`, `Site` en listes (les choix de l’onglet), `Deployment date` en date. « + Add footprint line » ajoute un site, écrit à la fin de l’onglet avec les listes des premières lignes de l’onglet (celles que propose l’appli). Une ligne ajoutée se supprime avec ✕ ; la première ligne du topic reste. Pas de colonne Type : rien n’est imposé.
- **Création d’un topic** : la fiche propose une ligne vide ; à l’enregistrement, les lignes sont écrites avec le nouvel ID. Sans rien remplir, le topic reçoit une ligne avec son seul ID.
- Mêmes règles d’écriture que l’onglet BUDGET : verrou, contrôle des en-têtes, garde de conflit, périmètre 3Digit du topic. « Category access » ne liste que les catégories de l’onglet principal, donc pas `FOOTPRINT` : l’onglet est modifiable par quiconque peut modifier le topic. L’onglet est lu en arrière-plan peu après le démarrage (« Loading the Footprint tab » en bas à droite) ; une modification à la main dans l’onglet vide son cache, et le bouton « Refresh » de l’appli relit tout de suite les onglets BUDGET et Footprint (une ligne ajoutée à la main dans le Sheet apparaît alors dans la fiche, sans recharger la page).
- Côté serveur, BUDGET et Footprint partagent le même code (`makeLineTabModule_` dans `Code.gs`) ; `apiGetFootprintLines` / `apiSaveFootprintLines` sont les appels de l’onglet.

## FAQ

Le bouton « ? FAQ » de la barre du haut ouvre la FAQ, reliée à l’onglet `FAQ` du classeur maître (trouvé par son nom ; colonnes trouvées par leur titre en ligne 4).

- Tout le monde lit la FAQ, cherche dans les questions et réponses, et pose une question : l’appli écrit en fin d’onglet son email (`user`), la date et l’heure à la seconde (`Timestamp`, affichée `2026-12-22 14:21:48` dans la FAQ, avec le format `yyyy-mm-dd hh:mm:ss` posé sur la case du Sheet) et la question. Elle apparaît tout de suite dans « Waiting for an answer ». Un Timestamp écrit à la main comme du texte reste tel quel.
- Les administrateurs répondent ou modifient une réponse (`Answer`) et suppriment une question, depuis la FAQ. Le serveur vérifie que la ligne porte toujours la même question avant d’écrire (sinon : « refresh the FAQ »).
- L’onglet est lu en arrière-plan peu après l’ouverture de l’appli, puis gardé en cache ; une modification à la main dans l’onglet vide ce cache. « ↻ Refresh » dans la FAQ relit l’onglet.

## Chargement et réactivité

La page est dessinée à 90 % (`zoom: 0.9` dans `Styles.html`, réglable par `--page-zoom`), ce qui donne la vue de Chrome dézoomé à 90 %. En mode « Edit table », les cases des lignes de topics ont le style du petit tableau BUDGET : du texte simple, modifiable sur place, sans cadre ni flèche de liste ; chaque case modifiable (lignes de topics et petit tableau BUDGET) a un fin cadre gris, dessiné à l’intérieur de la case pour ne pas changer la taille du tableau ; elle passe en bleu clair au survol et en jaune clair une fois modifiée. Les cases verrouillées (Type, formules) n’ont pas de cadre.

- Ouverture : 10 topics s’affichent tout de suite, puis le reste arrive par paquets de 1 000 lignes. Pendant ce chargement l’appli est en **lecture seule** (bandeau orange « View only for now », « + Add Topic » grisé). Les paquets sont gardés en cache, si bien que l’ouverture suivante sert tout en un appel.
- En arrière-plan, hors de la file d’enregistrement : l’onglet BUDGET, l’onglet Footprint, puis les onglets de jalons déverrouillés (ouverts ensuite sans attente).
- Les listes déroulantes alimentées par une plage sont lues en un seul appel `batchGet`.
- Les enregistrements sont optimistes : l’écran change tout de suite, l’écriture part dans une file, et l’écran revient en arrière si le Sheet refuse.
- **Un seul témoin, en bas à droite** : chaque chargement ou enregistrement en cours a sa ligne dans le panneau du coin bas droit (« Loading the portfolio… », « Loading topics (1000 of ~3000)… », « Loading the BUDGET tab… », « Saving the topic… », « Sending the question… », « Creating the OP snapshot in Drive… »…). Quand il se termine, la ligne affiche « ✓ … Done » (ou « ✕ … Failed ») puis disparaît. Aucun autre témoin dans la page : plus d’écran de démarrage, de voile plein écran, de spinner dans les bandeaux, de « Saving… » dans la barre d’outils ou dans la FAQ. Les montants pas encore lus restent vides (jamais 0). Chaque appel au serveur passe par `callServer`, qui ajoute sa ligne (table `ACTIVITY_LABELS` dans `Index.html`) ; le chargement des topics par paquets a une seule ligne pour toute la boucle. Rien ne bloque la page pendant un appel : le gel d’un jalon masque seulement les boutons de sa carte, et les « Demo Settings » se ferment tout de suite.
- Appels lents : à tester avec 3 à 4 secondes par appel (`node preview/check.mjs --delay=4000`, ou `RPC_DELAY_MS=4000 npm start`).

Quand l’équipe Sheet change les colonnes, remplacer les quatre premières lignes du CSV par le nouvel export, garder des lignes de topics fictives, puis lancer `npm test`.

## Lancer les tests locaux

```bash
npm test
```

Le test charge le vrai `Code.gs` dans un substitut des services Apps Script (Spreadsheet, Sheets API, Cache, Properties, Lock, Drive, People, Session). Le classeur local reprend la forme attendue par le code : quatre lignes d’en-tête, colonnes `Project ID S&S`, `Project Name` et `Dpt Owner 3D`, catégories fusionnées, feuilles `_SYS_USERS` et `_SYS_SNAPSHOTS`. Un second classeur place `Topic type` en colonne B et `Topic Name` en colonne C, avec des colonnes leurres (`Project ID internal`, `Forum 2027`, `Funding Level 1 2027`) et une année `2 026` écrite avec un espace insécable.

Une troisième série ouvre le classeur construit sur la structure Airbus : 139 colonnes, rôles trouvés par leur titre, 9 catégories, 56 colonnes budget de 2026 à 2032, listes, formules, mise à jour par un éditeur ESA, conflit, création d’un topic et gel d’un jalon. Quatre vérifications portent sur la structure de l’onglet `BUDGET`.

Une dernière série couvre 2 105 topics chargés par 10 puis par 1 000, et l’onglet `BUDGET` : lecture avec sous-catégories et listes, enregistrement et ajout de lignes, refus (valeur périmée, ligne d’un autre topic, colonnes changées, 3Digit hors périmètre, catégorie en lecture seule), recopie des formules, une ligne par Type à la création, refus d’un changement qui laisserait un Type sans ligne. Deux vérifications couvrent l’onglet `Footprint` : structure, listes et dates, puis modification, ajout, suppression de lignes et création d’un topic.

Cela couvre l’ouverture, le cache, les droits ADMIN / EDITOR / VIEWER, le mode démo, la création et la mise à jour chirurgicale, le rejet d’un conflit, la conservation des formules, la numérotation `ES-XXXX`, le gel et le verrouillage d’un jalon, la recherche d’annuaire, la création automatique des feuilles système, la résolution de l’onglet par gid, et le refus d’une création sans Topic type.

Cela ne remplace pas le classeur Airbus, ni les clics Déployer > Tester les déploiements et Déployer > Gérer les déploiements. Les quatre fichiers de `apps-script/` sont ceux à coller, puis à publier en nouvelle version du déploiement existant.
