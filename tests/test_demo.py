# Jeu de démonstration : contenu attendu et protection d'une base existante.

import os

import core
import db_mongo
import demo

APPLI = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def test_demo_remplit_une_base_vide(base):
    assert demo.charger_demo() is True
    assert [c["nom"] for c in core.get_chefs()] == ["Christian Mahler", "Julie Klein"]
    assert all(c["email"] for c in core.get_chefs())
    assert [p["code"] for p in core.get_projets()] == ["CPAM67-02", "EHPAD-03", "MEINAU-01"]
    assert [p["code"] for p in core.get_projets(archive=1)] == ["HALLE-00"]
    for projet in core.get_projets():
        assert projet["moa"] and projet["adresse"]
        for lot in core.get_lots(projet["code"]):
            assert lot["lot_numero"] and lot["lot_denomination"] and lot["entreprise"]
    avis = {p["avis"] for p in core.get_positions("MEINAU-01")}
    assert {"VSO", "VAO", "VAOB", "REF", "MQ"} <= avis
    # Chaque position utilise une trame qui existe (celles du tableau livré).
    noms = core.trame_names()
    for projet in core.get_projets() + core.get_projets(archive=1):
        for position in core.get_positions(projet["code"]):
            assert position["famille"] in noms, position["famille"]


def test_demo_historique_de_visas_sur_12_mois(base):
    demo.charger_demo()
    delais = core.delais_de_visa()
    attendus = 0
    for mois in demo.DELAIS_HISTORIQUE:
        attendus = attendus + len(mois)
    assert len(delais) == attendus + 1   # + le document « déjà visé » de la Meinau
    assert len({d["mois"] for d in delais}) >= 12
    assert 0 < core.statistiques_delais(delais)["nb_retard"] < len(delais)
    assert demo.ajouter_historique_demo() == 0   # une seule fois


def test_demo_relances_titulaire_variees(base):
    demo.charger_demo()
    etats = {}
    for projet in core.get_projets():
        for lot in core.get_lots(projet["code"]):
            positions = core.get_positions(projet["code"], lot["id"])
            etats[(projet["code"], lot["lot_numero"], lot["lot_denomination"])] = \
                core.relance_status(projet["code"], lot, positions)[0]
    assert etats[("MEINAU-01", "05", "CHAUFFAGE VENTILATION")] is True   # relancé il y a 20 j
    assert etats[("MEINAU-01", "06", "PLOMBERIE SANITAIRE")] is False    # il y a 5 j
    assert etats[("CPAM67-02", "05", "CVC")] is True                     # jamais relancé
    assert etats[("EHPAD-03", "05", "CVC PLOMBERIE")] is False


def test_demo_rappels_sb_varies(base):
    demo.charger_demo()
    niveaux = [r["niveau"] for r in core.get_rappels_sb()]
    assert {"retard", "proche", "ok"} <= set(niveaux)
    # Le dépôt déjà visé et l'historique sur 12 mois n'apparaissent plus dans les rappels ouverts.
    tous = core.get_rappels_sb(ouverts_seulement=False)
    historique = 0
    for mois in demo.DELAIS_HISTORIQUE:
        historique = historique + len(mois)
    assert len(tous) == len(niveaux) + 1 + historique


def test_demo_fichiers_lisibles(base):
    demo.charger_demo()
    for projet in core.get_projets():
        for position in core.get_positions(projet["code"]):
            for fichier in core.get_fichiers(position["id"]):
                assert core.read_fichier(fichier).startswith(b"%PDF-1.4")


def test_demo_contient_un_ancien_visa(base):
    demo.charger_demo()
    archives = core.get_positions("MEINAU-01", archive=1)
    assert [(a["pos"], a["avis"]) for a in archives] == [("3.2.2", "REF")]


def test_demo_equipes_bordereaux_et_pieces_a_verifier(base):
    demo.charger_demo()
    assert [(e["nom"], e["chefs"]) for e in core.get_teams()] == [
        ("Équipe Strasbourg", ["CM"]), ("Équipe Sud Alsace", ["JK"])]
    lot_cvc = core.get_lots("MEINAU-01")[0]
    assert [b["libelle"] for b in core.get_bordereaux(lot_cvc["id"])] == ["VISA N°02", "VISA N°01"]
    assert core.prochain_numero(lot_cvc["id"]) == 3
    statuts = set()
    for position in core.get_positions("MEINAU-01"):
        for piece in position["att"]:
            statuts.add(piece["s"])
    assert core.STATUT_A_VERIFIER in statuts


def test_demo_ne_touche_pas_une_base_existante(base):
    core.add_chef("Marie Dupont")
    assert demo.charger_demo() is False
    assert core.get_projets() == []


def test_demo_en_ligne_charge_une_base_vide_avec_le_secret(base):
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(os.path.join(APPLI, "portail.py"), default_timeout=60)
    at.secrets["demo_en_ligne"] = True
    at.run()
    assert not at.exception
    assert core.get_chefs() and core.get_entreprises()
    # Plus de message : sa fin apparaissait seule sous l'en-tête de Streamlit.
    assert not any("Démonstration" in c.value for c in at.caption)


def test_sans_le_secret_la_base_reste_vide(base):
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(os.path.join(APPLI, "portail.py"), default_timeout=60)
    at.run()
    assert not at.exception
    assert core.get_chefs() == []
    assert any("Bifrost" in e.value for e in at.error)   # production : NAS obligatoire
    assert not any("Démonstration" in c.value for c in at.caption)


def test_demo_en_ligne_chargee_une_seule_fois_en_cas_d_arrivees_simultanees(base):
    import threading
    from ui import demo_en_ligne
    erreurs = []

    def arrivee():
        try:
            demo_en_ligne.charger_une_seule_fois(id(db_mongo.collection().database))
        except Exception as erreur:
            erreurs.append(erreur)

    fils = [threading.Thread(target=arrivee) for _ in range(4)]
    for fil in fils:
        fil.start()
    for fil in fils:
        fil.join()
    assert erreurs == []
    assert len(core.get_chefs()) == 2
