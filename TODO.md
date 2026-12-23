# Tâches du projet S&S Portfolio Manager

Statuts : **Terminé** ou **Non fait**.

| Tâche | Statut |
| --- | --- |
| FAQ : vérifier sur le vrai Sheet le format de la date et les droits d'écriture sur l'onglet FAQ | Non fait |
| Vérifier l'affichage de la colonne C3 Business Value (montrée en zone de texte) | Non fait |
| Ajouter les Types manquants aux topics déjà existants | Non fait |
| Mettre à jour la structure de test de l'onglet BUDGET avec l'export réel des en-têtes (position de la colonne Type) | Non fait |
| Ne plus copier les bordures de la dernière ligne quand on crée un topic | Non fait |
| Écrire le cache en moins d'appels (aujourd'hui un appel par morceau) | Non fait |
| Tester avec la vraie latence de Google Sheets (voir détail ci-dessous) | Non fait |
| Onglet Footprint : catégorie dans la fiche topic (création et modification) | Terminé |
| Vérifier l'onglet Footprint sur le vrai Sheet (listes, format de la date) | Non fait |
| Supprimer à la main les colonnes Region, Country, Entity, Site de l'onglet principal | Non fait |

## Détail : tester avec la vraie latence

La copie de test locale ne reproduit pas la latence des appels au vrai Google Sheet, beaucoup plus longue en réel.

- Sur le PC et le compte Google **personnels** (jamais le compte Airbus), avec l'assistant IA ouvert et son extension Chrome installée.
- Créer un Google Sheet de test avec exactement la même structure (mêmes onglets, mêmes en-têtes), rempli de données **fictives**.
- Activer l'API Apps Script et utiliser `clasp` pour envoyer `Code.gs`, `Index.html` et `Styles.html` sans copier-coller.
- L'assistant pilote Chrome, ouvre l'appli et mesure les temps réels.
- Ce qui compte surtout : le nombre d'appels au serveur et leur enchaînement (chaque appel a un coût fixe, même avec 500 lignes), plus que le volume de données.
- Optimiser à partir de ces mesures, en comparant avant / après. Le compte Airbus peut avoir une latence différente.
