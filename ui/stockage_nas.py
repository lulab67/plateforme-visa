# ============================================================================
#  ui/stockage_nas.py — branche le stockage des fichiers sur Bifrost (NAS
#  Synology) au démarrage des deux applis.
#  Production : obligatoire, secrets [synology] et COLLECTION (fournis par
#  l'administrateur des outils) ; le dossier de l'appli est BDD/<COLLECTION>.
#  Essais en local avant Bifrost (secret DOSSIER_FICHIERS_LOCAL) : les fichiers
#  vont dans ce dossier du poste, sous-dossier <COLLECTION> s'il est donné.
#  Démos en ligne (secret demo_en_ligne) : les fichiers restent en mémoire.
# ============================================================================

import streamlit as st
import stockage
from ui.demo_en_ligne import lire_secret

CLES_SYNOLOGY = ("host", "user", "password")


def preparer():
    """Active le NAS pour les nouveaux fichiers, ou arrête la page avec la liste
    des secrets manquants. Sans effet pour les démos en ligne."""
    if lire_secret("demo_en_ligne"):
        return
    dossier_local = str(lire_secret("DOSSIER_FICHIERS_LOCAL") or "").strip()
    if dossier_local:
        _utiliser_dossier_local(dossier_local)
        return
    synology = lire_secret("synology") or {}
    manquantes = []
    if not str(lire_secret("COLLECTION") or "").strip():
        manquantes.append("COLLECTION")
    for cle in CLES_SYNOLOGY:
        if not str(synology.get(cle, "")).strip():
            manquantes.append(f"[synology] {cle}")
    if manquantes:
        st.error("Serveur de fichiers (Bifrost) non configuré. Secrets manquants : "
                 + ", ".join(manquantes) + ". Ils sont fournis par l'administrateur des outils.")
        st.stop()
    from synology_client import EXTENSIONS_PERMISES, TAILLE_MAX, client_synology
    try:
        client = client_synology()
    except ValueError as erreur:
        st.error(f"Serveur de fichiers (Bifrost) mal configuré : {erreur}")
        st.stop()
    stockage.utiliser_nas(client, EXTENSIONS_PERMISES, TAILLE_MAX)


def _utiliser_dossier_local(dossier_local):
    """Essais en local : fichiers rangés dans un dossier du poste au lieu de Bifrost."""
    import os
    from synology_client import EXTENSIONS_PERMISES, TAILLE_MAX
    if not os.path.isdir(dossier_local):
        st.error(f"Dossier de fichiers d'essai introuvable : {dossier_local}")
        st.stop()
    racine = dossier_local
    collection = str(lire_secret("COLLECTION") or "").strip()
    if collection:
        racine = os.path.join(dossier_local, collection)
    client = stockage.DossierLocal(racine, set(EXTENSIONS_PERMISES), TAILLE_MAX)
    stockage.utiliser_nas(client, EXTENSIONS_PERMISES, TAILLE_MAX)
    st.sidebar.caption(":material/folder: Fichiers : dossier local d'essai (pas Bifrost)")
