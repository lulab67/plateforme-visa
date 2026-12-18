# ============================================================================
#  portail.py — point d'entrée de « Plateforme visa partenaires », le portail des entreprises.
#  Application Streamlit SÉPARÉE de la « Plateforme visa interne » (app.py) :
#  même base et même stockage, mais une entreprise connectée ne voit que ses
#  lots et ne peut que déposer. Lancement :
#     python -m streamlit run portail.py --server.port 8502
#  Toute la logique est dans core.py (section 16) ; l'écran dans ui/page_portail.py.
# ============================================================================

import streamlit as st
import core
import donnees
from ui.style import appliquer_css
from ui.erreurs import messages_clairs
from ui import base_mongo, demo_en_ligne, stockage_nas, page_portail

PORTAIL_VERSION = "1.8"
st.set_page_config(page_title=f"{core.NOM_PORTAIL} — Solares Bauen", page_icon=":material/upload_file:",
                   layout="wide", initial_sidebar_state="expanded")
appliquer_css()
stockage_nas.preparer()      # fichiers sur Bifrost (sauf démos en ligne)
base_mongo.preparer("portail")   # données dans MongoDB (en mémoire pour les démos)
base_mongo.initialiser()     # trames système (une fois par démarrage)
demo_en_ligne.preparer()

entreprise = page_portail.connexion()      # arrête la page tant que l'entreprise n'est pas connectée
donnees.definir_auteur(f"entreprise:{entreprise['id']}")   # auteur des modifications
with messages_clairs():
    page_portail.afficher(entreprise, PORTAIL_VERSION)
