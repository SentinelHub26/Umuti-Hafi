> **L'application est maintenant en ligne sur https://umuti-hafi.pages.dev/ (Cloudflare Pages).** Les pages de ce dépôt ne font que rediriger. Le code de la version 29 reste dans l'historique : commit `cc34c06`.

# Umuti Hafi (nom provisoire)

Application pour trouver, au Burundi, la pharmacie où un médicament est disponible.

- `index.html`, `config.js` : application installable (GitHub Pages)
- `script/Code.gs` : base commune, à coller dans Apps Script depuis un Google Sheets
- `demo/` : démonstration avec données fictives

## Mise en service

1. Google Sheets vierge > Extensions > Apps Script : coller `script/Code.gs`, enregistrer.
2. Exécuter `installer` et autoriser Google Sheets, Drive (pièces des pharmacies) et l'envoi d'e-mails (alertes), puis noter le code administrateur affiché dans le journal.
3. Déployer > Nouveau déploiement > Application Web (exécuter en tant que : moi ; accès : tout le monde).
4. Mettre l'adresse `/exec` dans `config.js`.

Ne jamais écrire de code d'accès dans ce dépôt : il est public.

## Conformité

Aucune pharmacie n'accède à la plateforme sans pièces obligatoires déclarées conformes par l'administrateur. Le script le vérifie lui-même. Les pièces vont dans un dossier Google Drive privé, les décisions dans l'onglet `Journal`.

## Langues

Français, anglais, swahili et kirundi : textes dans `langues.js`, relecture dans `relecture.html`. Un nouveau texte s'ajoute dans les quatre langues. L'administration existe en français et en anglais.

## Formulaire des produits (version 10)

`formulaire-produits.xlsx` contient : nom commercial, DCI, forme, dosage, taille du conditionnement primaire, numéro de lot, date d’expiration, disponibilité. La pharmacie l’importe depuis « Espace pro > Stock », l’administrateur depuis « Espace pro > Catalogue ». Un produit inconnu du catalogue attend la validation de l’administrateur. Les lots ne sont jamais envoyés au public.

Cette version demande `script/Code.gs` à jour : Déployer > Gérer les déploiements > crayon > Nouvelle version.

JSZip 3.10.1 (licence MIT) lit et écrit les fichiers Excel.

## Horaires et services (version 11)

L'inscription demande les horaires jour par jour et les services connexes ; la pharmacie les modifie dans « Espace pro > Coordonnées ». Colonnes ajoutées à la feuille Pharmacies : `horaires`, `services`, `autres_services`. Le script `script/Code.gs` doit être à jour.

## Examen des inscriptions (version 12)

L'administrateur déclare chaque élément (numéro au registre et pièces) « Conforme » ou « À refaire » ; la décision masque les autres choix. Dès qu'il y a un manquement, la seule issue est de retourner la demande ; le script refuse l'ouverture de l'accès. La pharmacie ne voit alors que les éléments retournés, les corrige, et la demande revient automatiquement. Colonnes ajoutées à Pharmacies : `num_statut`, `num_motif`, `retour_le`.

## Rapidité et suppression (version 14)

Le script lit chaque feuille une seule fois par appel, garde les données publiques en cache (5 minutes au plus, vidé à chaque changement) et renvoie l'état à jour avec la réponse. Les décisions et statuts sont enregistrés en arrière-plan et regroupés ; les e-mails partent dans un second appel.

« Catalogue > Supprimer tout le catalogue » garde une copie dans `SauveProduits` et `SauveStock`, restaurable jusqu'à la suppression suivante. Une pharmacie peut vider son propre stock.

## Pharmacies de gros (version 16)

À l'inscription, une pharmacie se déclare « de détail » ou « de gros » (colonne `type`). Une pharmacie de gros n'est jamais montrée aux patients. Une pharmacie de détail active cherche ses produits manquants dans « Espace pro > Grossistes », demande confirmation avec des quantités, et publie les besoins introuvables (feuille `Avis`, gardés 30 jours). Les grossistes voient ces besoins regroupés, sans le nom des officines, et ne voient pas le stock des autres grossistes.

## Mouvement des produits (version 18, script 7)

« Espace pro > Statistiques », réservé aux pharmacies dont l'accès est actif : demandes reçues, confirmées, refusées ou sans réponse, ruptures, durée de rupture, retours en stock, recherches des patients, avec un export Excel. La feuille `Mouvements` est créée automatiquement : une ligne par pharmacie et par mois, 13 mois gardés. Les ventes au comptoir ne sont pas suivies.

## Partage, favoris, affiche et arrivages (version 19, script 8)

- `?m=` ouvre une liste de produits, `?ph=` ouvre la fiche d'une pharmacie (« Envoyer la liste », « Partager », code QR).
- « Mes pharmacies » : favoris gardés sur l'appareil.
- « Coordonnées > Faire connaître ma pharmacie » : affiche A4 avec code QR (`qrcode.min.js`, licence MIT).
- « Grossistes » : arrivages des 7 derniers jours, calculés avec la feuille `Mouvements`.

## Graphiques des statistiques (version 20, script 9)

Dessinés en SVG et HTML par l'application, sans bibliothèque : réponses, demandes et ruptures par mois (12 mois), produits les plus demandés, ruptures les plus longues, demandes ou recherches par quartier. Les compteurs de quartier utilisent des clés `q:` dans `Mouvements` et `Tendances`.
