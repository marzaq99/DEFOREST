# RDUE Assistant douanier

Application web statique en français et en anglais pour rechercher les produits de l'annexe I et les codes documentaires présents dans la base du projet.

## Utilisation

Ouvrez `index.html` dans un navigateur. Les recherches, filtres, fiches, favoris, comparaison, historique et export CSV fonctionnent sans installation.

Utilisez le sélecteur de langue en haut de l'application pour passer du français à l'anglais. La langue choisie est enregistrée dans ce navigateur.

Les favoris, recherches récentes et comparaisons sont stockés localement dans le navigateur. Ils ne sont pas envoyés à un serveur.

## Déploiement Cloudflare Pages

Cette application n'a ni serveur ni étape de compilation. Pour la publier par téléversement direct :

1. Dans Cloudflare, ouvrez **Workers & Pages** et créez un projet Pages par téléversement direct.
2. Glissez-déposez le dossier du projet (ou une archive ZIP de son contenu).
3. Configurez la racine du site sur le dossier contenant `index.html`. Aucun framework, commande de build ou dossier de sortie distinct n'est requis.

Le dossier publié doit contenir ensemble `index.html`, `style.css`, `app.js` et `data.js`.

## Technologies et limites

L'interface est en HTML et CSS, avec du JavaScript natif exécuté dans le navigateur. Java n'est pas nécessaire ; un déploiement Cloudflare Pages statique ne peut pas exécuter une application Java côté serveur.

La base reprend les entrées de la source VBA du projet : 89 produits, 15 codes documentaires et 37 synonymes. Les traductions françaises sont indicatives et non officielles. L'outil ne détermine pas l'assujettissement et ses références réglementaires doivent être vérifiées à partir des textes officiels à jour.
