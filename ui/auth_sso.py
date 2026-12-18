"""
Connexion obligatoire par le SSO Microsoft (Entra ID) pour une application Streamlit.

À appeler tout en haut de l'appli, avant tout affichage ou accès aux données :

    from auth_sso import exiger_connexion
    utilisateur = exiger_connexion()

Rend l'adresse du compte connecté, en minuscules. Elle sert d'auteur dans l'historique
Mongo et au cloisonnement des données dans le code.

Cache de connexion : après st.login, Streamlit pose dans le navigateur un cookie d'identité
signé avec cookie_secret. Il survit au rafraîchissement de la page, à la fermeture de
l'onglet et du navigateur, pendant 30 jours (durée fixée par Streamlit). Il n'y a donc rien
à coder pour ne pas se reconnecter à chaque rafraîchissement. Règles :
- ne jamais garder l'état de connexion dans st.session_state, qui est vidé à chaque
  rafraîchissement (c'est ce qui oblige à se reconnecter avec un login maison),
- streamlit 1.58 ou plus : en 1.57.0, le cookie ne durait que le temps du navigateur ouvert,
- changer cookie_secret déconnecte tout le monde,
- un compte désactivé dans Entra reste connecté à l'appli jusqu'à la fin de son cookie.
  [acces] duree_max_jours raccourcit ce délai : passé ce nombre de jours depuis la dernière
  connexion, l'appli redemande la connexion. Avec la session Microsoft encore ouverte dans le
  navigateur, c'est un simple clic, sans mot de passe.

Secrets attendus :

    [auth]
    redirect_uri = "https://<appli>.streamlit.app/oauth2callback"
    cookie_secret = "<longue chaîne aléatoire>"
    client_id = "<ID d'application (client) dans Entra>"
    client_secret = "<secret client dans Entra>"
    server_metadata_url = "https://login.microsoftonline.com/<ID du locataire>/v2.0/.well-known/openid-configuration"

    [acces]
    domaines = ["@exemple.fr"]   # adresses acceptées, en plus de la limite d'Entra
    duree_max_jours = 7          # facultatif, 30 jours sinon
    admins = ["prenom.nom@exemple.fr"]   # accès aux pages et boutons d'administration

Page ou bouton d'administration (archivage, initialiser_versions, taille de la base) :

    if est_admin(utilisateur):
        ...

Demande streamlit>=1.58 et Authlib>=1.3.2.
"""

import time

import streamlit as st

CLES_AUTH = ("redirect_uri", "cookie_secret", "client_id", "client_secret",
             "server_metadata_url")


def _verifier_secrets():
    auth = st.secrets.get("auth", {})
    manquantes = [c for c in CLES_AUTH if not str(auth.get(c, "")).strip()]
    if manquantes:
        st.error("Connexion Microsoft non configurée. Clés manquantes dans [auth] : "
                 + ", ".join(manquantes))
        st.stop()
    acces = st.secrets.get("acces", {})
    domaines = [str(d).strip().lower() for d in acces.get("domaines", [])]
    if not domaines:
        st.error("Aucun domaine autorisé dans [acces] domaines.")
        st.stop()
    # « exemple.fr » sans @ laisserait passer « x@faux-exemple.fr »
    if any(not d.startswith("@") or d.count("@") != 1 for d in domaines):
        st.error("[acces] domaines : chaque domaine doit commencer par @, par exemple "
                 "\"@exemple.fr\".")
        st.stop()
    if len(str(auth["cookie_secret"])) < 32:
        st.error("[auth] cookie_secret est trop court (32 caractères au moins).")
        st.stop()
    return domaines, acces.get("duree_max_jours")


def _connexion_trop_ancienne(duree_max_jours):
    """Vrai si la connexion date de plus de duree_max_jours.

    Se fonde sur « iat » (date d'émission du jeton d'identité Microsoft), que Streamlit
    garde dans st.user avec les autres informations du jeton. Si le champ manque, le
    contrôle ne s'applique pas : afficher st.user une fois pour le vérifier.
    """
    if not duree_max_jours:
        return False
    try:
        emis_le = float(st.user.get("iat"))
    except (TypeError, ValueError):
        return False
    return time.time() - emis_le > float(duree_max_jours) * 86400


def _ecran_de_connexion():
    """Écran de connexion commun à toutes les apps, toujours le même : un cadre avec le
    titre, une phrase et le bouton à droite. Ne pas le personnaliser."""
    with st.container(border=True):
        st.title("Connexion")
        st.write("Veuillez vous connecter avec votre compte Microsoft Office pour accéder "
                 "à l'outil:")
        st.markdown('<div style="height:2.5rem"></div>', unsafe_allow_html=True)
        with st.container(horizontal=True, horizontal_alignment="right"):
            st.button("Connexion avec Microsoft", on_click=st.login, type="primary")


def est_admin(utilisateur):
    """Vrai si l'adresse est dans [acces] admins. À tester avant toute action
    d'administration : archivage, conversion de la base, page de place occupée."""
    admins = {str(a).strip().lower() for a in st.secrets.get("acces", {}).get("admins", [])}
    return bool(utilisateur) and utilisateur.lower() in admins


def exiger_connexion():
    """Arrête l'appli tant que l'utilisateur n'est pas connecté avec son compte du bureau."""
    domaines, duree_max_jours = _verifier_secrets()

    if st.user.is_logged_in and _connexion_trop_ancienne(duree_max_jours):
        st.logout()  # efface le cookie, la page se recharge sur l'écran de connexion
        st.stop()

    if not st.user.is_logged_in:
        _ecran_de_connexion()
        st.stop()

    # Selon la configuration d'Entra, l'adresse arrive dans l'un ou l'autre champ
    adresse = str(st.user.get("email") or st.user.get("preferred_username") or "").lower()
    if not adresse or not any(adresse.endswith(d) for d in domaines):
        st.error("Ce compte n'a pas accès à l'application.")
        st.button("Se déconnecter", on_click=st.logout)
        st.stop()

    with st.sidebar:
        st.caption(f"Connecté : {adresse}")
        st.button("Se déconnecter", on_click=st.logout)
    return adresse
