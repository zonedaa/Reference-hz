# Références reçues — HZ DAA (application installable)

Application web installable (PWA) : GitHub Pages + Google Apps Script + Google Sheet.

## Contenu du dossier (à déposer à la racine du dépôt GitHub)
- `index.html`, `export.js`, `config.js`, `manifest.webmanifest`, `sw.js`, `favicon.ico`, `logo.png`, dossier `icons/` : l'application.
- `Code.gs` : à coller dans Apps Script (il ne va pas sur GitHub).

## Mise en route
1. Google Sheet > *Extensions > Apps Script* : remplacez le contenu par `Code.gs`, enregistrez.
2. Exécutez la fonction `setup` et **autorisez l'accès** (Sheets et envoi d'emails, nécessaire pour la récupération du mot de passe).
3. *Déployer > Gérer les déploiements > Modifier > Nouvelle version* (même URL). Premier déploiement : Application web, exécuter en « Moi », accès « Tout le monde ».
4. `config.js` contient l'URL du déploiement (`/exec`).
5. GitHub : déposez les fichiers à la racine, *Settings > Pages > Deploy from branch (main, /root)*.

## Comptes
- **Inscription libre, sans validation** : toute personne qui ouvre l'application ou un lien de saisie crée son compte (nom, email, mot de passe, zone) et entre directement, avec le rôle « Saisie ».
- **Administrateur** (créé par `setup`) : identifiant `admin`, mot de passe `ADMIN-2026`. **Changez-le** dans Utilisateurs. Les anciens comptes à code se connectent avec leur nom comme identifiant et leur ancien code comme mot de passe.
- Menu **Utilisateurs** (administrateur) : liste des comptes avec mots de passe affichés, modification du rôle ou de la zone, **désactivation / réactivation**, suppression. Un administrateur ne peut pas se désactiver lui-même.
- **Mot de passe oublié** : l'email du compte reçoit un code à 6 chiffres (valable 30 min, 5 essais) pour choisir un nouveau mot de passe. Quota Google : environ 100 emails par jour avec un compte gratuit.

## Deux façons d'utiliser l'application
- **Application complète** (adresse du site ou application installée) : menu vertical à gauche avec les icônes Saisie du mois, Tableau de bord, Rapport du mois, et pour l'administrateur Formations sanitaires et Utilisateurs.
- **Lien de saisie** (Formations sanitaires > « Copier le lien de saisie » ou « Copier le lien de la zone ») : la personne crée son compte ou se connecte, puis ne voit que le formulaire du centre.

## Installation sur ordinateur et téléphone
- Android / Chrome / Edge : bouton « Installer l'application » (écran de connexion ou menu), ou menu du navigateur > Installer.
- iPhone / iPad (Safari) : Partager > Sur l'écran d'accueil.
- L'affichage s'adapte à la rotation de l'écran (portrait et paysage).

## Calculs et cibles
- Total = avec fiche + sans fiche ; taux de décès = décédés ÷ total.
- Cibles du tableau de bord (≥ 80 % pour avec fiche, diagnostic correct, justifiées, adéquates, opportunes ; taux de décès ≤ 5 %) : constante `SEUILS` en haut du script de `index.html`.

## Rapport du mois en Word et PowerPoint
Dans **Rapport du mois**, choisissez le mois puis cliquez sur « Télécharger en Word » ou « Télécharger en PowerPoint » : les fichiers sont générés dans le navigateur, sans passer par le serveur, et restent modifiables.
- **Word** (page 1 en portrait, tableau en paysage) : bandeau avec logo, faits marquants rédigés automatiquement, 10 indicateurs clés avec cibles et évolution, points d'attention, répartition par commune et par type, complétude de la saisie, puis le tableau détaillé du canevas (sous-totaux par commune et par zone, total général).
- **PowerPoint** (8 diapositives) : couverture, faits marquants, indicateurs clés, évolution mensuelle, qualité des références, évolution des cas, communes et type de centre, complétude.
- Les bibliothèques (docx et PptxGenJS) sont chargées depuis internet : une connexion est nécessaire la première fois.
