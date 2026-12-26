# Umuti Hafi (nom provisoire)

Application pour trouver, au Burundi, la pharmacie où un médicament est disponible.

- `index.html`, `config.js` : application installable (GitHub Pages)
- `script/Code.gs` : base commune, à coller dans Apps Script depuis un Google Sheets
- `demo/` : démonstration avec données fictives

## Mise en service

1. Google Sheets vierge > Extensions > Apps Script : coller `script/Code.gs`, enregistrer.
2. Exécuter `installer`, puis noter le code administrateur affiché dans le journal.
3. Déployer > Nouveau déploiement > Application Web (exécuter en tant que : moi ; accès : tout le monde).
4. Mettre l'adresse `/exec` dans `config.js`.

Ne jamais écrire de code d'accès dans ce dépôt : il est public.
