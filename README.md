# Organigramme du Speed Festival

Outil de visualisation de l'organisation interne du Speed Festival (V1), présenté en organigramme.

Navigation de branche en branche : Speed Festival › groupe thématique › pôle › fiche d'un rôle. Chaque niveau a sa propre adresse (`#groupe-…`, `#pole-…`, `#role-…`), on peut donc partager le lien d'une branche.

- Les pôles, regroupés par thème (couleurs reprises du tableau « Rôles et redevabilités - STAFF Speed »)
- Respo du pôle et Scribe du pôle en bandeau compact (qui s'en occupe + redevabilités spécifiques)
- Membres de chaque rôle en bulles d'initiales, clic = nom et rôles de la personne
- Pour chaque rôle : raison d'être, redevabilités avant et pendant le Speed (texte), petite to-do
- Avancement par pôle et global, calculé sur les to-do cochées

Une seule page : `index.html`, sans dépendance ni build. Publiée avec GitHub Pages.

**Limite de la V1** : les cases cochées et les to-do sont enregistrées dans le navigateur de chacun (localStorage), elles ne sont pas partagées entre personnes. Le partage et la connexion des membres viendront en V2 avec une base de données.

## Mettre à jour les données

Tout est en haut du script dans `index.html` :

- `MEMBRES` : la liste des personnes (`ini` = initiales de la bulle, `nom` = nom affiché au clic)
- `AFFECTATIONS` : qui est sur quel rôle, par identifiant de rôle (`pole--role`). **L'attribution actuelle est un exemple provisoire.**
- `RAW` : les pôles, rôles, raisons d'être et redevabilités
