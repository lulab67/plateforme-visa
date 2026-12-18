# Rubrique « Place et archivage » de la page Administration : réservée aux
# administrateurs, affichée ici avec un faux administrateur et un faux NAS.



def _page(admin):
    import streamlit as st
    import base_memoire, core, stockage
    from ui import page_admin
    from test_stockage_nas import FauxNas
    from synology_client import EXTENSIONS_PERMISES, TAILLE_MAX
    if "base" not in st.session_state:
        st.session_state["base"] = base_memoire.nouvelle_base()
    base_memoire.brancher(st.session_state["base"])
    core.init_db()
    stockage.utiliser_nas(FauxNas(), EXTENSIONS_PERMISES, TAILLE_MAX)
    page_admin._est_admin = lambda utilisateur: admin
    st.session_state["rubrique_admin"] = "base" if admin else "projets"
    page_admin.afficher({"chefs": [], "chef_code": None, "chef_nom": None, "proj_code": None,
                         "lot": None, "utilisateur": "admin@solares-bauen.fr", "portefeuille": None})
    stockage.utiliser_memoire()


def test_rubrique_place_et_archivage_pour_l_administrateur(base):
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_function(_page, args=(True,), default_timeout=60)
    at.run()
    assert not at.exception, at.exception
    textes = " ".join(m.value for m in at.markdown) + " ".join(c.value for c in at.caption)
    assert "Aucun projet à archiver" in textes
    assert any("historique" in b.label for b in at.button)


def test_rubrique_absente_sans_droits(base):
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_function(_page, args=(False,), default_timeout=60)
    at.run()
    assert not at.exception, at.exception
    assert not any("historique" in b.label for b in at.button)
