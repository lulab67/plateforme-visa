# Archivage sur Bifrost (page Administration) : projets archivés depuis plus de
# 2 ans et historique de plus d'un an, avec un faux NAS.

import datetime as dt
import types
import pytest
import core
import db_mongo
import donnees
from test_stockage_nas import FauxNas


@pytest.fixture
def nas(monkeypatch):
    # db_mongo nomme l'archive de l'historique avec le secret COLLECTION.
    monkeypatch.setattr(db_mongo, "st", types.SimpleNamespace(secrets={"COLLECTION": "visa"}))
    return FauxNas()


def _projet_archive_il_y_a(code, jours):
    core.set_projet_archive(code, 1)
    projet = core.get_projet(code)
    donnees.changer("projets", projet["id"],
                    {"date_archive": (dt.date.today() - dt.timedelta(days=jours)).isoformat()})


def test_projet_archive_depuis_plus_de_2_ans_part_sur_bifrost(lot, nas):
    projet, l = lot
    pid = core.add_position("TEST-01", l["id"], "3.1", "PAC", "PAC air/eau")
    core.save_fichier(projet, l, core.get_position(pid), "fiche.pdf", b"%PDF")
    position = core.get_position(pid)
    position["avis"] = "VSO"; position["marque"] = "Daikin"; position["typeprop"] = "Altherma 3"
    core.save_position(position)
    core.log_relance("TEST-01", l["id"], 1, ["3.1"])
    core.emettre_bordereau(core.get_projet("TEST-01"), l, core.get_positions("TEST-01", l["id"]))

    _projet_archive_il_y_a("TEST-01", 400)
    assert core.projets_a_archiver() == []
    assert core.archiver_projet("TEST-01", nas)[0] is False

    _projet_archive_il_y_a("TEST-01", 800)
    assert [p["code"] for p in core.projets_a_archiver()] == ["TEST-01"]
    ok, nombre = core.archiver_projet("TEST-01", nas)
    assert ok and nombre == 4   # position, fichier, rappel, relance
    for table in ("positions", "fichiers", "rappels_sb", "relances"):
        assert donnees.compter(table) == 0, table
    # Restent : projet, lot, bordereau et le résumé du visa.
    assert donnees.compter("lots") == 1 and donnees.compter("bordereaux") == 1
    visa = donnees.premier("visas", {"projet": "TEST-01"})
    assert visa["avis"] == "VSO" and visa["marque"] == "Daikin"
    chemin = core.get_projet("TEST-01")["archive_bifrost"]
    assert chemin.startswith("archives/projet_") and chemin.endswith(".jsonl.gz")
    relus = db_mongo.lire_archive(nas, chemin)
    assert sorted(document["t"] for document in relus) == ["fichiers", "positions", "rappels_sb", "relances"]
    # Le projet ne se restaure plus et ne repart pas une deuxième fois.
    core.set_projet_archive("TEST-01", 0)
    assert core.get_projet("TEST-01")["archive"] == 1
    assert core.projets_a_archiver() == []


def test_nas_en_panne_rien_n_est_retire(lot, nas):
    projet, l = lot
    core.add_position("TEST-01", l["id"], "3.1", "PAC", "PAC air/eau")
    _projet_archive_il_y_a("TEST-01", 800)
    nas.en_panne = True
    with pytest.raises(ConnectionError):
        core.archiver_projet("TEST-01", nas)
    assert donnees.compter("positions") == 1
    assert core.get_projet("TEST-01")["archive_bifrost"] == ""


def test_historique_de_plus_d_un_an_part_sur_bifrost(lot, nas):
    historique = db_mongo._historique(donnees.CLE)
    assert historique.count_documents({}) > 0
    assert core.archiver_historique(nas) is None   # tout est récent
    historique.update_many({}, {"$set": {"le": db_mongo.maintenant() - dt.timedelta(days=400)}})
    chemin = core.archiver_historique(nas)
    assert chemin and historique.count_documents({}) == 0
    assert len(db_mongo.lire_archive(nas, chemin)) > 0


def test_place_occupee_compte_les_fiches(lot):
    place = core.place_occupee()
    assert place["par_table"]["projets"] == 1 and place["par_table"]["lots"] == 1
    if place["octets"] is not None:
        assert 0 <= place["part"] < 1
