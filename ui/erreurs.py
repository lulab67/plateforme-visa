# ============================================================================
#  ui/erreurs.py — messages clairs au lieu d'une trace Python, pour les deux
#  applis (règle du skill outils-streamlit) :
#    - ConflitDeVersion : quelqu'un a modifié la même fiche au même moment ;
#    - stockage.ErreurStockage : Bifrost (NAS) a refusé ou n'a pas répondu ;
#    - ValueError : enregistrement refusé par la base (fiche ou texte trop gros…).
# ============================================================================

from contextlib import contextmanager

import streamlit as st
import db_mongo
import stockage


@contextmanager
def messages_clairs():
    """À placer autour de l'affichage d'une page."""
    try:
        yield
    except db_mongo.ConflitDeVersion:
        st.warning("Quelqu'un d'autre vient de modifier cette fiche. Rechargez la page (touche F5) "
                   "pour voir sa version, puis refaites votre modification.", icon=":material/sync_problem:")
    except stockage.ErreurStockage as erreur:
        st.error(str(erreur), icon=":material/cloud_off:")
    except ValueError as erreur:
        st.error(f"Enregistrement refusé : {erreur}", icon=":material/error:")
