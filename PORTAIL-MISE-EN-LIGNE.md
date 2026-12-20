# Mise en ligne du portail clients HI-TECH RH

## État
Ce dossier prépare une application Netlify **distincte** du site vitrine Squarespace `hitechrh.fr`. Ne pas fusionner la branche de préproduction dans `main` ni activer les dépôts de documents en production avant recette.

- Dépôt GitHub : `Eklathe/hitechrh`
- Branche à déployer sur **un nouveau site Netlify** : `deploy/portail-clients`
- Build : `npm run build`
- Répertoire publié : `dist`
- Domaine souhaité : `portail.hitechrh.fr`
- Route : `/audit-rh-paie`

## Déploiement distinct

1. Netlify : Add new project > Import an existing project > GitHub > `Eklathe/hitechrh`.
2. Créer un nouveau projet (ex. `hitechrh-portail`) : **ne pas remplacer** le site Netlify `hitechrhfr`.
3. Choisir la branche de production du **nouveau projet** : `deploy/portail-clients`.
4. Configurer les variables en scope Functions : `ENTRA_TENANT_ID`, `ENTRA_SPA_CLIENT_ID`, `ENTRA_API_CLIENT_ID`, `ENTRA_API_CLIENT_SECRET`, `CLIENT_FOLDERS_JSON`, `ENABLE_SHAREPOINT_UPLOADS`.
5. Par défaut : `ENABLE_SHAREPOINT_UPLOADS=false` sur ce nouveau site. Ne pas recopier le secret client par courriel ou dans GitHub.
6. Valider le build, le chargement de `/` et `/audit-rh-paie` sur l'URL `*.netlify.app` créée automatiquement.
7. DNS du domaine : créer le sous-domaine `portail.hitechrh.fr` dans la zone DNS autoritaire, avec la cible CNAME **affichée par Netlify** pour le nouveau site. Vérifier la configuration et le certificat TLS avant communication.
8. Entra > Inscriptions d'applications > `HiTechRH - Portail Clients` > Authentification SPA : ajouter l'URI exacte `https://portail.hitechrh.fr/audit-rh-paie` (et l'URL `*.netlify.app/audit-rh-paie` uniquement si tests sur cette adresse). Ne pas supprimer l'URI de préproduction.
9. Sur Squarespace : Navigation principale > Ajouter un lien > titre `Espace client` > URL `https://portail.hitechrh.fr/` ; publier après validation.
10. Recette bloquante : tests compte MTEC, compte Étienne, compte non autorisé, accès croisés impossibles, Upload fictif autorisé, refus des autres dossiers, révocation des liens anonymes, contrôle Graph dossiers, conformité RGPD.
11. **Après seulement** la recette et les autorisations adéquates : activation éventuelle des dépôts en production de ce nouveau site.

## Pourquoi conserver un nouveau projet Netlify ?
Le site vitrine reste sur Squarespace. Le projet Netlify d'origine et sa prévisualisation ne doivent pas être utilisés comme hébergement permanent du portail. Des fonctions privées et des variables d'environnement propres au portail doivent être maintenues dans une application isolée.

## Limites techniques encore à valider
- Mettre à jour et tester `package-lock.json` : il ne contient pas encore les dépendances ajoutées à `package.json` (MSAL et jose). Une installation avec `npm ci` peut échouer.
- L'accès dossier est encore défini par `CLIENT_FOLDERS_JSON`. Le portail d'administration/stockage Microsoft Lists annoncé n'est pas encore implémenté.
- Tester l'autorisation de l'application Graph `Files.SelectedOperations.Selected` explicitement sur **chaque** dossier SharePoint autorisé.
- Le dépôt de fichiers réels et l'ouverture au public doivent attendre la recette de sécurité.

