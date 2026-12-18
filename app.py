# ============================================================================
#  app.py — point d'entrée Streamlit : connexion, barre latérale, puis
#  affichage de la page choisie. Chaque page vit dans ui/page_*.py ;
#  toute la logique métier est dans core.py.
# ============================================================================

import streamlit as st
import core
from ui.style import appliquer_css
from ui.auth import connecter
from ui.sidebar import barre_laterale
from ui.erreurs import messages_clairs
from ui import base_mongo, demo_en_ligne, stockage_nas, page_suivi, page_dashboard, page_depots, page_base, page_trames, page_admin

APP_VERSION = "9.0"
st.set_page_config(page_title=f"{core.NOM_PLATEFORME} — Solares Bauen", page_icon=":material/fact_check:",
                   layout="wide")
appliquer_css()
# Connexion d'abord : rien ne s'affiche et aucune donnée n'est lue avant.
utilisateur, authenticator = connecter()
stockage_nas.preparer()      # fichiers sur Bifrost (sauf démos en ligne)
base_mongo.preparer(utilisateur or "demo")   # données dans MongoDB (en mémoire pour les démos)
base_mongo.initialiser()     # trames système (une fois par démarrage)
demo_en_ligne.preparer()

ctx = barre_laterale(authenticator, APP_VERSION)
ctx["utilisateur"] = utilisateur
ctx["utilisateur_nom"] = str(st.user.get("name") or "") if utilisateur else ""

PAGES = {
    "Suivi des visas": page_suivi,
    "Dashboard": page_dashboard,
    "Dépôts reçus": page_depots,
    "Base de données": page_base,
    "Trames de visa": page_trames,
    "Administration": page_admin,
}
with messages_clairs():
    PAGES[ctx["page"]].afficher(ctx)
