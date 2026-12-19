# Gestion des intrants (v2)

Application web installable (PWA) de gestion des stocks de produits de santé, avec les données dans un Google Sheet (via Google Apps Script).

## Fonctions
- Comptes : un gestionnaire (tous les droits) et des utilisateurs (saisie et consultation). Le premier écran crée le compte gestionnaire.
- Tableau de bord : alertes, statistiques du mois, produits les plus utilisés, mouvements sur 6 mois.
- Stock par lot avec date de péremption. Les sorties prennent d'abord les lots qui expirent en premier et jamais les lots périmés.
- Stock de sécurité par produit, alerte (rupture, seuil atteint, péremption sous 3 mois, périmé), notifications sur l'appareil, e-mail quotidien aux gestionnaires.
- Consommation moyenne mensuelle (3 derniers mois) et calcul des besoins selon la couverture choisie.
- Bordereaux d'entrée et de sortie à plusieurs produits, historique avec l'utilisateur, exports CSV.

## Catalogue des intrants
- Onglet **Catalogue** (gestionnaire) : liste des intrants avec forme (comprimé, solution buvable, injectable…), dosage / grammage et conditionnement. Pour une variante, utilisez « + variante » : même nom, autre dosage.
- Le catalogue contient au départ « Alcool 70° (1 Litre) ». Une liste peut être collée d'un coup : `Nom ; Forme ; Dosage ; Conditionnement`.
- Onglet **Produits** : cochez les intrants du catalogue présents en stock, puis renseignez stock disponible, péremption et stock de sécurité.
- Onglet **Besoins** : fiche de zone sanitaire (N°, Intrant, Stock dispo., Péremption, Besoin exprimé) à imprimer, enregistrer en PDF ou exporter en CSV.

## Inventaire = stock actuel
Onglet **Inventaire** (gestionnaire) : téléchargez le modèle Excel (`N°, Intrant, N° de lot, Stock dispo., Péremption, Besoin exprimé`), remplissez-le (un produit avec plusieurs lots = plusieurs lignes), puis importez-le (CSV ou Excel).
- Le fichier **devient le stock actuel**, lot par lot. Un intrant à 0 reste affiché (rupture) ; un intrant **absent du fichier est retiré de la plateforme** (catalogue, stock, mouvements). Une quantité vide compte pour 0.
- Le **besoin exprimé** du fichier est repris tel quel dans Besoins et dans l'expression de besoin ; vide, il est calculé.
- Chaque import est enregistré comme « Ajustement inventaire » (pas de consommation) et noté dans le `Journal`.
- Le **gestionnaire principal** peut **tout remettre à zéro** (mouvements, quantités, besoins, numérotation des courriers), après avoir tapé « REMISE A ZERO ».

## Sorties et bordereau d'envoi
- Une sortie reçoit un **n° de courrier** automatique (modifiable), selon le modèle réglé par le gestionnaire principal dans l'onglet Utilisateurs (`{N}` numéro d'ordre annuel, `{NNN}` sur 3 chiffres, `{AAAA}` année). Modèle par défaut : `{N}/{AAAA}/MS/DDS-ZOU//ZS-DAA/CAR/SA`.
- À l'enregistrement, **Imprimer le bordereau de livraison** produit le bordereau d'envoi de la Direction départementale de la santé du Zou (désignation, quantité, observation = lot et péremption). Il reste réimprimable depuis l'Historique.
- **Sortie à deux niveaux** : si l'utilisateur n'est pas l'administrateur principal (même gestionnaire), le bordereau est seulement **émis** (feuille `Emis`) : on peut le voir, l'imprimer ou l'exporter en PDF, mais **le stock ne sort pas**. L'administrateur principal le **confirme** depuis l'Historique (les lots du bordereau sont alors sortis du stock, avec vérification de la disponibilité) ou l'annule (l'émetteur peut aussi annuler le sien). L'administrateur principal peut aussi cocher « Émettre seulement » (saisie ou import d'un bordereau PDF).
- **Dates** : saisie et affichage en **jj/mm/aaaa** partout (stockage interne inchangé).
- L'export du stock se fait en **Excel** (une ligne par lot).

## Import d'un bordereau
Onglet **Importer bordereau** (gestionnaire) : choisissez « reçu » (entrée) ou « livré » (sortie), téléchargez le canevas ou prenez un bordereau existant (CSV ou Excel avec Désignation et Quantité, et si présents Lot, Péremption, Date, Source). Les désignations sont associées au catalogue (forme, dosage, conditionnement et stock actuel affichés) et corrigeables avant l'enregistrement. Pour un bordereau reçu, la source est conservée et visible sur chaque lot dans l'onglet Stock.

## Suppression totale d'un intrant
Le gestionnaire principal (le premier gestionnaire actif) peut supprimer totalement un intrant : catalogue, stock et lignes de mouvements (historique, fiches de stock). Confirmation par saisie de « SUPPRIMER », action irréversible notée dans la feuille `Journal`. Les autres gestionnaires ne peuvent supprimer que les intrants qui ne sont pas en stock.

## Inventaire, sorties et signataires
- L'import d'un inventaire (gestionnaire seulement) ajoute automatiquement au catalogue les intrants du fichier qui n'y sont pas, et au stock ceux qui ont une quantité.
- Un bordereau de sortie ne propose que les produits en stock. L'émetteur est le compte connecté ; le réceptionnaire est obligatoire ; d'autres signataires sont possibles. Le bordereau s'imprime depuis l'Historique avec les cases de signature.

## Versions
`Code.gs` contient `VERSION` et `index.html` contient `NEED_V` : si les deux ne correspondent pas (script Google non redéployé), l'application affiche un bandeau rouge « Le script Google n'est pas à jour ». Après chaque mise à jour de `Code.gs` : Déployer > Gérer les déploiements > Modifier > Nouvelle version.

## Fichiers
- `index.html` : l'application. L'URL de l'API est en haut du script (`API`).
- `Code.gs` : backend Apps Script, à coller dans le Google Sheet.
- `manifest.webmanifest`, `sw.js`, `icons/` : installation sur l'écran d'accueil.

## Installation
1. Google Sheet > Extensions > Apps Script : remplacez le contenu de `Code.gs` par celui de ce dépôt. Déployer > Gérer les déploiements > Modifier > Nouvelle version (accès : Tout le monde).
2. Pour les e-mails d'alerte : dans l'éditeur, choisissez la fonction `installerAlerteQuotidienne` et cliquez sur Exécuter une fois (autorisez l'envoi d'e-mails). Renseignez l'e-mail du gestionnaire.
3. Poussez le dossier sur GitHub, puis Settings > Pages > branche `main`, racine.
4. Ouvrez l'adresse GitHub Pages, créez le compte gestionnaire, puis ajoutez les produits (stock de départ et stock de sécurité) et les utilisateurs.

## Feuilles du Google Sheet
`Produits`, `Mouvements` et `Utilisateurs` sont créées ou mises à jour automatiquement. Les mots de passe y sont stockés hachés (SHA-256 avec sel). Limitez l'accès à ce Sheet aux administrateurs.

## Limites
Les notifications sur l'appareil s'affichent à l'ouverture de l'application. Hors application, les alertes arrivent par e-mail. L'URL de l'API est publique, mais toutes les actions exigent une connexion.

## Mots de passe
- Les mots de passe sont stockés **en clair** dans la feuille `Utilisateurs` (colonne `mot_de_passe`) : le gestionnaire peut les lire et les modifier directement dans le Google Sheet (prise en compte à la connexion suivante). Les adresses e-mail (colonne `email`) s'y corrigent aussi. Les anciens mots de passe hachés restent acceptés et sont convertis en clair à la première connexion.
- **Mot de passe oublié ?** (écran de connexion) : l'utilisateur saisit l'adresse e-mail de son compte (ou son identifiant) ; le mot de passe est envoyé à l'adresse enregistrée. Un compte encore en ancien format haché reçoit un mot de passe provisoire. Une demande toutes les 5 minutes par compte ; la réponse est la même que le compte existe ou non.
- Attention : toute personne ayant accès à la feuille voit les mots de passe. Limitez le partage du Google Sheet aux gestionnaires.
