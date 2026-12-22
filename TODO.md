# Tâches du projet S&S Portfolio Manager

Statuts : **Terminé** ou **Non fait**.

## Chargement et réactivité

| Tâche | Statut |
| --- | --- |
| Fusionner la branche `cursor/table-edit-save-2859` (enregistrement dans le tableau, droits par catégorie) | Terminé |
| Afficher 10 topics à l'ouverture, puis charger le reste par paquets de 1 000 lignes | Terminé |
| Lecture seule pendant le chargement (bandeau orange, « + Add Topic » grisé) | Terminé |
| Mettre en cache les paquets de 1 000 lignes pour que l'ouverture suivante se fasse en un appel | Terminé |
| Lire les listes déroulantes alimentées par une plage en un seul appel | Terminé |
| Précharger en arrière-plan les onglets de jalons déverrouillés | Terminé |
| Écrire le cache en moins d'appels (aujourd'hui un appel par morceau) | Non fait |

## Onglet BUDGET

| Tâche | Statut |
| --- | --- |
| Ajouter la structure de l'onglet BUDGET aux tests, avec des données fictives | Terminé |
| Lire l'onglet BUDGET en arrière-plan au démarrage | Terminé |
| Afficher les lignes BUDGET dans la fiche topic, comme une catégorie avec ses sous-catégories | Terminé |
| Modifier les lignes BUDGET et en ajouter depuis la fiche topic | Terminé |
| Bouton dans le tableau pour déplier les lignes BUDGET d'un topic | Terminé |
| Retirer la colonne « Row » du petit tableau déplié | Terminé |
| En mode « Edit table », modifier sur place les cases du petit tableau déplié | Terminé |
| Fiche topic, catégorie « BUDGET tab » : réduire la largeur des cases pour que la ligne tienne à l'écran | Terminé |
| À la création d'un topic, une ligne par Type, avec le Type verrouillé | Terminé |
| Lignes ajoutées : Type au choix, obligatoire | Terminé |
| Refuser une modification qui laisserait un Type du topic sans ligne | Terminé |
| Ne plus copier les bordures (contours noirs) sur les lignes BUDGET ajoutées | Terminé |
| Mettre à jour le Sheet : ajouter dans l'onglet BUDGET la nouvelle colonne de type, avec sa liste déroulante, qui remplace le Forum comme type de ligne | Terminé |
| Le type de ligne BUDGET est la colonne Type (au lieu de Forum) ; le Forum devient une colonne ordinaire | Terminé |
| Fiche topic, BUDGET tab : retirer la colonne « Row » | Terminé |
| Fiche topic, ACTUALS / COMMITMENTS : cases deux fois moins larges | Terminé |
| Fiche topic, BUDGET tab : supprimer les lignes ajoutées (jamais la ligne par défaut de chaque Type) | Terminé |
| Ajouter les Types manquants aux topics déjà existants | Non fait |
| Mettre à jour la structure de test de l'onglet BUDGET avec l'export réel des en-têtes (position de la colonne Type) | Non fait |

## Onglet principal

| Tâche | Statut |
| --- | --- |
| Ne plus copier les bordures de la dernière ligne quand on crée un topic | Non fait |
| Vérifier l'affichage de la colonne C3 Business Value (montrée en zone de texte) | Non fait |
| Colonnes des années : somme des lignes BUDGET du topic, filtrée par le k€ View (un choix par Type) | Terminé |
| Edit table : les cases des lignes de topics prennent le style du petit tableau BUDGET | Terminé |
| Page affichée à 90 % par défaut | Terminé |
| Actuals / Commitments de l'année en cours vides sur le vrai Sheet : lecture des montants en texte et repli sur l'onglet BUDGET | Terminé |
| Actuals / Commitments vides : la catégorie BUDGET de l'onglet principal est devenue ACTUALS / COMMITMENTS, l'appli la reconnaît | Terminé |
| Edit table : cadre fin et gris sur les cases modifiables (lignes de topics et petit tableau BUDGET) | Terminé |
| Actuals / Commitments toujours vides après collage : l'appli réutilisait les colonnes gardées en cache par l'ancien code ; les caches portent maintenant la version du code | Terminé |
| Actuals / Commitments : vérifier sur le vrai Sheet | Non fait |

## FAQ

| Tâche | Statut |
| --- | --- |
| Bouton « FAQ » dans la barre du haut, relié à l'onglet FAQ (user, Timestamp, Question, Answer) | Terminé |
| Poser une question (email et date écrits), recherche, questions en attente de réponse | Terminé |
| Réponse, modification et suppression par les administrateurs | Terminé |
| Timestamp avec heures, minutes et secondes | Terminé |
| Vérifier sur le vrai Sheet (format de la date, droits d'écriture sur l'onglet FAQ) | Non fait |

## Appels lents au Sheet

| Tâche | Statut |
| --- | --- |
| Passer l'appli en revue avec un délai simulé (`--delay`) | Terminé |
| Montants en cours de lecture : vides dans le tableau, la ligne TOTAL et les cartes k€ (jamais 0) | Terminé |
| Gel d'un jalon sans voile bloquant | Terminé |
| Un seul témoin de chargement / enregistrement, en bas à droite : une ligne par action en cours, « Done » à la fin puis disparition | Terminé |
| Retirer tous les autres témoins (écran de démarrage, voile, spinners des bandeaux, « Saving… », puces de la FAQ, « Searching directory… ») | Terminé |
| Demo Settings sans voile bloquant | Terminé |

## Tests et mise en production

| Tâche | Statut |
| --- | --- |
| Tests locaux : chargement par 1 000, lecture, enregistrement et refus sur BUDGET, une ligne par Type | Terminé |
| Documenter l'onglet BUDGET et le chargement dans le README | Terminé |
| Coller `Code.gs`, `Index.html` et `Styles.html` dans l'Apps Script Airbus et publier une nouvelle version | Non fait |
| Tester sur le vrai Google Sheet Airbus (création, lignes BUDGET, contours, droits) | Non fait |
