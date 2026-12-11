# Organigramme du Speed Festival

Organigramme interactif de l'organisation interne du Speed Festival : le bureau et comité de pilotage, les 5 familles de pôles et leurs pôles.

- Clic sur un pôle : sa page en arbre, avec chaque rôle, sa raison d'être et ses redevabilités visibles directement, séparées **avant** et **pendant** le Speed (filtre Tout / Avant / Pendant)
- Rubrique **Grandes deadlines** par pôle, chaque deadline liée à un ou plusieurs rôles
- Respo et Scribe du pôle en encadrés compacts (qui s'en occupe + redevabilités spécifiques)
- Membres en bulles d'initiales, clic = nom et rôles de la personne
- Ajout et suppression de rôles, de redevabilités et de deadlines, écrits directement dans le Google Sheet (protégés par un code d'équipe)

## Lien avec le Google Sheet

Le Google Sheet « Rôles et redevabilités - STAFF Speed » est la référence. L'installation du petit script Google est décrite dans [apps-script/README.md](apps-script/README.md). Tant que l'adresse du script (`SHEET_API` en haut du script de `index.html`) est vide, la page affiche une copie intégrée, en lecture seule.

Une seule page : `index.html`, sans dépendance ni build. Publiée avec GitHub Pages.
