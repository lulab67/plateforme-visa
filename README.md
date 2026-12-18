# Plateforme visa — Solares Bauen

Suivi des visas de documents d'exécution. Deux applications Streamlit qui partagent la même base :

- **Plateforme visa interne** (`app.py`) : préparation et suivi des visas (positions, trames, bordereaux
  « Visa type » Excel / PDF, relances, tableau de bord, Dépôts reçus). Connexion SSO Microsoft.
- **Plateforme visa partenaires** (`portail.py`) : portail des entreprises titulaires (état de leurs visas,
  dépôt des documents à viser). Comptes par entreprise.

## Production

- Données : MongoDB Atlas (`donnees.py` → `db_mongo.py`).
- Fichiers : Bifrost, NAS Synology, dossier `BDD/<COLLECTION>` (`stockage.py` → `synology_client.py`),
  noms chiffrés.
- Connexion interne : SSO Microsoft Entra ID (`ui/auth_sso.py`, `st.login`).
- PDF du bordereau : LibreOffice, installé par `packages.txt` sur Streamlit Community Cloud.

Les secrets sont fournis par l'administrateur des outils et collés dans les réglages de chaque appli
(Settings > Secrets). Ils ne sont **jamais** dans ce dépôt. Liste des clés (noms seulement) :
`secrets.toml.exemple`.

Deux applis Streamlit Community Cloud pointent sur ce dépôt : fichier principal `app.py` pour l'interne,
`portail.py` pour les partenaires.

## Démonstration

Avec le secret `demo_en_ligne = true`, l'appli charge un jeu fictif dans une base en mémoire
(effacée à chaque redémarrage) et ne touche ni à MongoDB ni au NAS.

## En local

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements-dev.txt
copy secrets.toml.exemple .streamlit\secrets.toml   # puis remplir les valeurs
streamlit run app.py
streamlit run portail.py --server.port 8502
```

Pour la connexion Microsoft en local : `redirect_uri = "http://localhost:8501/oauth2callback"`,
adresse déclarée dans l'inscription Entra.

## Tests

```bash
python -m pytest -q
```

Chaque test utilise une base MongoDB en mémoire (mongomock) et un faux NAS.
