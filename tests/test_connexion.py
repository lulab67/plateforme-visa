# Connexion à la Plateforme visa interne : SSO Microsoft obligatoire en production,
# login partagé seulement pour les démos en ligne (secret demo_en_ligne).

import os
import core

APPLI = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def test_sans_aucun_secret_rien_ne_s_affiche_ni_ne_se_lit(base):
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(os.path.join(APPLI, "app.py"), default_timeout=60)
    at.run()
    assert not at.exception
    assert any("Connexion Microsoft non configurée" in e.value for e in at.error)
    assert len(at.sidebar.radio) == 0   # pas de menu


def test_secrets_microsoft_incomplets_liste_les_cles_manquantes(base):
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(os.path.join(APPLI, "app.py"), default_timeout=60)
    at.secrets["auth"] = {"redirect_uri": "http://localhost:8501/oauth2callback"}
    at.run()
    assert not at.exception
    message = " ".join(e.value for e in at.error)
    assert "cookie_secret" in message and "client_id" in message


def test_demo_en_ligne_garde_le_login_partage(base):
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(os.path.join(APPLI, "app.py"), default_timeout=60)
    at.secrets["demo_en_ligne"] = True
    # Compte fictif dans les secrets, comme en ligne (config.yaml n'est pas publié).
    at.secrets["credentials"] = {"usernames": {"essai": {"name": "Essai", "password": "x"}}}
    at.secrets["cookie"] = {"name": "essai", "key": "cle-de-test", "expiry_days": 1}
    at.run()
    assert not at.exception
    assert not any("Connexion Microsoft" in e.value for e in at.error)
    assert any(t.label == "Identifiant" for t in at.text_input)
