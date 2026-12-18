# Rappels de visa côté Solares Bauen : ouverts au dépôt, échéance en jours
# ouvrés, clôture manuelle.

import datetime as dt
import calendrier
import core


def _position(l, ref="3.1", des="CTA"):
    return core.get_position(core.add_position("TEST-01", l["id"], ref, des, "Centrale de traitement d'air double flux"))


def test_depot_ouvre_un_rappel_a_10_jours_ouvres(lot):
    projet, l = lot
    p = _position(l)
    resultat = core.save_fichier(projet, l, p, "FT CTA.pdf", b"%PDF")
    rappel = core.rappel_ouvert(p["id"])
    assert rappel["id"] == resultat["rappel_id"]
    assert rappel["date_depot"] == dt.date.today().isoformat()
    assert rappel["echeance"] == calendrier.ajouter_jours_ouvres(dt.date.today(), 10).isoformat()
    assert rappel["fichiers"] == ["FT CTA.pdf"]
    assert (rappel["pos"], rappel["des"], rappel["niveau"], rappel["jours_restants"]) == ("3.1", "CTA", "ok", 10)


def test_delai_du_lot_respecte(lot):
    projet, l = lot
    l["delai_visa_sb"] = 3
    core.save_lot(l)
    l = core.get_lot(l["id"])
    p = _position(l)
    core.save_fichier(projet, l, p, "a.pdf", b"%PDF", date_depot="2026-10-30")  # vendredi
    assert core.rappel_ouvert(p["id"])["echeance"] == "2026-11-04"


def test_second_depot_complete_le_rappel_sans_repousser(lot):
    projet, l = lot
    p = _position(l)
    core.save_fichier(projet, l, p, "a.pdf", b"%PDF", date_depot="2026-10-01")
    core.save_fichier(projet, l, p, "b.pdf", b"%PDF")
    rappels = core.get_rappels_sb(lot_id=l["id"])
    assert len(rappels) == 1
    assert rappels[0]["fichiers"] == ["a.pdf", "b.pdf"]
    assert rappels[0]["echeance"] == calendrier.ajouter_jours_ouvres(dt.date(2026, 10, 1), 10).isoformat()


def test_niveaux_retard_proche_ok(lot):
    projet, l = lot
    aujourd_hui = dt.date.today()
    cas = {"retard": 15, "proche": 9, "ok": 0}
    positions = {}
    for niveau, il_y_a in cas.items():
        jour = aujourd_hui
        restant = il_y_a
        while restant:
            jour -= dt.timedelta(days=1)
            if calendrier.est_ouvre(jour):
                restant -= 1
        p = _position(l, des=niveau)
        positions[niveau] = p["id"]
        core.save_fichier(projet, l, p, f"{niveau}.pdf", b"%PDF", date_depot=jour.isoformat())
    for niveau, pid in positions.items():
        assert core.rappel_ouvert(pid)["niveau"] == niveau
    # Tri par échéance : le plus urgent en premier.
    assert [r["des"] for r in core.get_rappels_sb(lot_id=l["id"])] == ["retard", "proche", "ok"]


def test_cloture_manuelle(lot):
    projet, l = lot
    p = _position(l)
    rappel_id = core.save_fichier(projet, l, p, "a.pdf", b"%PDF")["rappel_id"]
    core.cloturer_rappel_sb(rappel_id)
    assert core.rappel_ouvert(p["id"]) is None
    tous = core.get_rappels_sb(lot_id=l["id"], ouverts_seulement=False)
    assert tous[0]["cloture"] == 1 and tous[0]["date_cloture"] == dt.date.today().isoformat()
    # Un nouveau dépôt après clôture ouvre un nouveau rappel.
    core.save_fichier(projet, l, p, "b.pdf", b"%PDF")
    assert core.rappel_ouvert(p["id"])["fichiers"] == ["b.pdf"]


def test_filtres_par_projet(lot, base):
    projet, l = lot
    p = _position(l)
    core.save_fichier(projet, l, p, "a.pdf", b"%PDF")
    assert len(core.get_rappels_sb(projet="TEST-01")) == 1
    assert core.get_rappels_sb(projet="AUTRE") == []
