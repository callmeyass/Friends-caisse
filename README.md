# Friends Caisse

**Version en ligne (Vercel)** : `index.html` à la racine est la caisse (application installable, fonctionne hors ligne grâce à `sw.js`). Chaque envoi sur GitHub la met à jour automatiquement.

Caisse de Friends Coffee Shop & Bakery (Meknès).

- `lanceur/caisse.html` : à installer **une seule fois** sur le PC de la caisse (Bureau, nom `caisse.html`). À chaque ouverture, il télécharge la dernière version et la garde en mémoire pour fonctionner sans internet.
- `app/version.json` : indique la version active. Pour revenir à une version précédente, remettre ici l'ancien numéro et l'ancien fichier.
- `app/caisse-vXX.html` : les versions de la caisse.
- `script/Code.gs` : le script Google Sheets (synchronisation, e-mails de clôture, scanner de factures).

Aucune donnée de vente, code PIN ou lien Google n'est stocké ici : tout reste sur le PC de la caisse et dans le Google Sheet.
