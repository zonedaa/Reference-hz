# Références reçues — HZ DAA (application web)

Application GitHub Pages + Google Apps Script + Google Sheet, d'après le canevas
« Point des références reçues en pédiatrie/néonatologie ».

## Mise en route (15 min)
1. **Google Sheet** : ouvrez votre feuille, puis *Extensions > Apps Script*. Collez le contenu de `Code.gs`, enregistrez.
2. Exécutez la fonction `setup` une fois (autorisez l'accès). Elle crée les onglets `Saisies`, `FOSA`, `Utilisateurs`
   et un administrateur par défaut : code **ADMIN-2026** (changez-le dans l'onglet `Utilisateurs`).
3. *Déployer > Nouveau déploiement > Application web* : exécuter en tant que **Moi**, accès **Tout le monde**. Copiez l'URL `/exec`.
4. Collez cette URL dans `config.js`.
5. **GitHub** : créez un dépôt, déposez `index.html` et `config.js`, puis *Settings > Pages > Deploy from branch (main, /root)*.
6. Ouvrez l'application, connectez-vous en administrateur, onglet **Administration** : importez le canevas des formations sanitaires (Zone, Commune, Centre de santé, Type public/privé : modèle Excel téléchargeable) ou ajoutez-les ligne par ligne, puis créez les codes des utilisateurs (zone DAA, ZOBOZA ou TOUTES).

## Utilisation mensuelle
- Chaque agent choisit le mois et la zone, remplit la ligne de chaque FOSA, puis clique sur **Enregistrer** (une ligne = mois + zone + FOSA ; réenregistrer met à jour).
- **Tableau de bord** : indicateurs du mois, évolution mensuelle, FOSA les plus référantes.
- **Rapport du mois** : le canevas Excel rempli (sous-totaux par zone, total général), impression/PDF et export CSV.

## Règles de calcul
- Total = avec fiche + sans fiche ; taux de décès = décédés ÷ total.
- Cellule jaune : moyens de transport ≠ total, ou décès > total.

## Cibles et alertes
Les cibles (≥ 80 % pour avec fiche, diagnostic correct, justifiées, adéquates, opportunes ; taux de décès ≤ 5 %) sont indicatives. Modifiez la constante `SEUILS` en haut du script de `index.html` selon vos normes.
Le tableau de bord compare chaque indicateur au mois précédent et affiche la complétude de la saisie par commune.
