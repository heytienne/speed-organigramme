# Relier l'organigramme au Google Sheet

Le script `Code.gs` s'installe dans le Google Sheet « Rôles et redevabilités - STAFF Speed ». Il permet à l'organigramme de **lire** le tableau à chaque ouverture, et d'**ajouter ou supprimer des rôles, des redevabilités et des grandes deadlines** directement dans le tableau.

## Installation (une seule fois, environ 5 minutes)

1. **Sauvegarde** : dans le Sheet, *Fichier › Créer une copie*.
2. *Extensions › Apps Script*. Remplace tout le contenu de `Code.gs` par celui de [Code.gs](Code.gs), puis enregistre.
3. **Passage à la nouvelle organisation** : choisis la fonction `miseEnPlace` dans la liste en haut, clique sur *Exécuter* et accepte les autorisations. Elle :
   - crée l'onglet **Pôles** (famille, pôle, nouveau) ;
   - renomme les pôles de la colonne B selon les 5 familles et déplace quelques rôles (voir le tableau plus bas) ;
   - remplace « Scribe du cercle » par « Scribe du pôle » ;
   - ajoute Respo et Scribe aux pôles qui n'en ont pas ;
   - crée l'onglet **Deadlines** (pôle, date, intitulé, rôles concernés, identifiant, fait).
4. *(Plus de code d'équipe depuis le 11 décembre : chaque modification est signée par le prénom connecté. La propriété `CODE` peut être supprimée.)*
5. *Déployer › Nouveau déploiement*, type **Application Web** :
   - *Exécuter en tant que* : **Moi**
   - *Qui a accès* : **Tout le monde**
6. Copie l'URL qui finit par `/exec` et colle-la dans `index.html` à la ligne `const SHEET_API="";` (ou envoie-la à Claude).

Ensuite, le tableau est la référence : toute modification faite dans le Sheet apparaît dans l'organigramme au prochain chargement. Les familles et les pôles se gèrent dans l'onglet **Pôles**. Les membres se saisissent dans les colonnes F à H (un prénom par case). Les redevabilités sont une par ligne dans les cases D (avant) et E (pendant). Les grandes deadlines sont dans l'onglet **Deadlines** : la colonne *Rôles* liste les rôles concernés séparés par des virgules, la colonne *Id* est remplie par le script, et la colonne *Fait* contient « oui » quand la deadline est faite (case à cocher dans l'appli).

## Répartition appliquée par `miseEnPlace`

| Ancien pôle | Nouveau pôle |
|---|---|
| Pilotage | Bureau et comité de pilotage (tête de l'organigramme) |
| Prog | Artistes |
| Com | Communication |
| Resto | Restauration |
| Camping | Camping et after |
| Village | Village et animations |
| Technique - Lieu | Technique et lieu, sauf : Officier règlementaire › Conformité réglementaire, Mr Caca › Déchets, Responsable production et Voiturier › Logistique sur place |
| Chantier | Logistique sur place, sauf Chef déco et Scénographe › Déco |
| Prévention & Secours | Prévention et secours |
| Billetterie | Billetterie et cashless |
| Subventions | Finances |
| Merch, Bar, Sécurité, Bénévoles, Partenariats | inchangés |

Si tu as déjà installé une version précédente du script : remplace simplement le code. L'onglet Deadlines se crée tout seul au premier ajout de deadline.

Après une modification du script, il faut refaire *Déployer › Gérer les déploiements › Modifier › Nouvelle version* pour que l'URL serve la nouvelle version.

## Inscriptions et back-office (11 décembre)

- **S'inscrire** : le bouton sur chaque rôle écrit le prénom dans la première case libre des colonnes Membres (F à H). Un rôle a 3 places au maximum. Il faut le code d'équipe.
- **Back-office** (`#admin`, lien en bas de l'accueil) : ajoute une propriété de script **CODE_ADMIN** (Paramètres du projet › Propriétés du script), Le back-office ne s'ouvre qu'avec ce code. Attention : les données affichées (deadlines, inscrits) restent lisibles par toute personne qui a le lien de l'organigramme, le code protège l'accès aux vues du back-office, pas les données elles-mêmes.
- **remiseAZeroDeadlines()** : à lancer une fois à la main (menu Exécuter). Supprime toutes les lignes de l'onglet Deadlines et ajoute « Speed Festival » au 27/08/2027 pour le Bureau et comité de pilotage. Irréversible : fais une copie de l'onglet avant si besoin.

## Connexion par prénom, propositions et fil d'activité (11 décembre, après-midi)

- À l'ouverture, l'appli demande « Je me connecte en tant que ». La liste des 23 prénoms est écrite dans `index.html` (constante `PERSONNES`, à compléter à la fin pour garder les couleurs). On peut aussi taper un prénom absent de la liste. L'ordre de la liste fixe la couleur de chaque prénom.
- Plus de code d'équipe : toute modification est une proposition signée. Une redevabilité ajoutée est enregistrée avec « (proposé par Prénom) » à la fin du texte.
- Inscriptions sans limite : un prénom par case (F, G, H, compatible avec les listes déroulantes). Au-delà de 3 inscrits, ou si une case refuse le prénom, il va dans l'onglet **Inscriptions** (Pôle | Rôle | Prénom | Date, créé tout seul). Si le tableau a bougé entre-temps, le rôle est retrouvé par son nom.
- Chaque action (inscription, retrait, proposition, deadline, rôle) est ajoutée à l'onglet **Activité** (créé tout seul : Date | Qui | Action | Détail). Le back-office l'affiche dans l'onglet « Activité ».
- Après avoir recollé `Code.gs` : *Déployer › Gérer les déploiements › crayon › Version : Nouvelle version › Déployer* (l'adresse ne change pas).

## Les présidents du monde (11 décembre)

- En haut du pôle Bureau et comité de pilotage : encart doré avec les deux photos, les redevabilités des présidents et un bouton « Devenir président du monde ».
- Le bouton envoie l'action `president` : le prénom connecté est ajouté à l'onglet **Présidents du monde** (créé tout seul : Date | Prénom) et au fil d'activité. Les candidats ne s'affichent que dans le back-office (onglet Inscriptions et tableau de bord), jamais dans l'organigramme.
- Les redevabilités de l'encart sont écrites dans `index.html` (constante `PRES_REDEV`).

## Réorganisation de la commission Technique (14 décembre)

Fonction `reorgTechnique()` à lancer une fois depuis l'éditeur Apps Script (relancer ne crée pas de doublons) :
- pôles Technique (ex-Technique et lieu), Lieu, Logistique (ex-Logistique sur place), Chantier ; pôle Déchets et rôle Régisseur supprimés ;
- Technique : Entrée, Technique scènes · Lieu : Responsable production, Déchets, Barrières, Signalétique, Entrée, WC · Logistique : Responsable production, Électricien·ne, Aquaman·woman, Voiturier·ère · Chantier : Chef·fe montage, Chef·fe démontage, Respo vie de camp, Restaurateur·rice semaine ;
- tous les rôles en écriture inclusive (Deadlines et onglet Inscriptions suivent).
