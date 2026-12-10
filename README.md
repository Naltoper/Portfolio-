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

Ouvre la page servie par cette commande. C’est la vraie interface, branchée sur un classeur d’exemple en mémoire. La page d’accueil a la colonne Topic type. L’adresse `/classic` reprend un classeur sans cette colonne. Rien de tout cela n’écrit dans le Google Sheet Airbus.

## Lancer les tests locaux

```bash
npm test
```

Le test charge le vrai `Code.gs` dans un substitut des services Apps Script (Spreadsheet, Sheets API, Cache, Properties, Lock, Drive, People, Session). Le classeur local reprend la forme attendue par le code : quatre lignes d’en-tête, colonnes `Project ID S&S`, `Project Name` et `Dpt Owner 3D`, catégories fusionnées, feuilles `_SYS_USERS` et `_SYS_SNAPSHOTS`. Un second classeur place `Topic type` en colonne B et `Topic Name` en colonne C, avec des colonnes leurres (`Project ID internal`, `Forum 2027`, `Funding Level 1 2027`) et une année `2 026` écrite avec un espace insécable.

Cela couvre l’ouverture, le cache, les droits ADMIN / EDITOR / VIEWER, le mode démo, la création et la mise à jour chirurgicale, le rejet d’un conflit, la conservation des formules, la numérotation `ES-XXXX`, le gel et le verrouillage d’un jalon, la recherche d’annuaire, la création automatique des feuilles système, la résolution de l’onglet par gid, et le refus d’une création sans Topic type.

Cela ne remplace pas le classeur Airbus, ni les clics Déployer > Tester les déploiements et Déployer > Gérer les déploiements. Les quatre fichiers de `apps-script/` sont ceux à coller, puis à publier en nouvelle version du déploiement existant.
