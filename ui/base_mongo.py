# ============================================================================
#  ui/base_mongo.py — branche les données sur MongoDB au démarrage des deux
#  applis (avant core.init_db).
#  Production : MongoDB Atlas, secrets MONGO_URI, MONGO_USERNAME,
#  MONGO_PASSWORD, DB_NAME et COLLECTION (fournis par l'administrateur des
#  outils). Démos en ligne : base en mémoire, partagée par les sessions de
#  l'appli et effacée à son redémarrage.
# ============================================================================

import streamlit as st
import donnees
from ui.demo_en_ligne import lire_secret

CLES_MONGO = ("MONGO_URI", "MONGO_USERNAME", "MONGO_PASSWORD", "DB_NAME", "COLLECTION")


@st.cache_resource(show_spinner=False)
def _base_de_demo():
    import base_memoire
    return base_memoire.nouvelle_base()


def preparer(utilisateur):
    """Branche la base (une fois par démarrage) et note l'auteur des modifications
    de cette exécution. Arrête la page si un secret manque."""
    if lire_secret("demo_en_ligne"):
        if not donnees.branche():
            import base_memoire
            base_memoire.brancher(_base_de_demo())
    else:
        manquantes = []
        for cle in CLES_MONGO:
            if not str(lire_secret(cle) or "").strip():
                manquantes.append(cle)
        if manquantes:
            st.error("Base de données (MongoDB) non configurée. Secrets manquants : "
                     + ", ".join(manquantes) + ". Ils sont fournis par l'administrateur des outils.")
            st.stop()
        if not donnees.branche():
            import db_mongo
            donnees.brancher(db_mongo)
    donnees.definir_auteur(utilisateur)


@st.cache_resource(show_spinner=False)
def _initialiser_une_fois(identite_base):
    import core
    core.init_db()
    return True


def initialiser():
    """core.init_db (trames système, trames livrées d'une base neuve), une seule
    fois par démarrage et par base, et non à chaque clic."""
    import db_mongo
    if lire_secret("demo_en_ligne"):
        identite = id(db_mongo.collection().database)   # base en mémoire de ce démarrage
    else:
        identite = "production"
    _initialiser_une_fois(identite)
