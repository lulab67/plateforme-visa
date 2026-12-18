# Couche donnees.py (MongoDB, ici en mémoire) : règles du skill outils-streamlit.

import pytest
import db_mongo
import donnees


def test_fiche_complete_et_champs_vides_non_enregistres(base):
    numero = donnees.ajouter("chefs", {"code": "MD", "nom": "Marie Dupont", "email": ""})
    fiche = donnees.un("chefs", numero)
    assert fiche == {"id": numero, "code": "MD", "nom": "Marie Dupont", "email": "",
                     "telephone": "", "team_id": None}
    document = db_mongo.collection().find_one({"_id": numero})
    assert "email" not in document and document["t"] == "chefs" and document["version"] == 1


def test_modification_seulement_des_champs_changes_avec_historique(base):
    donnees.definir_auteur("m.dupont@solares-bauen.fr")
    numero = donnees.ajouter("chefs", {"code": "MD", "nom": "Marie", "email": "m@x.fr"})
    donnees.changer("chefs", numero, {"nom": "Marie DUPONT", "email": "m@x.fr", "telephone": ""})
    document = db_mongo.collection().find_one({"_id": numero})
    assert document["version"] == 2 and document["maj_par"] == "m.dupont@solares-bauen.fr"
    historique = list(db_mongo._historique("COLLECTION").find({"doc": numero}))
    assert [h["action"] for h in historique] == ["creation", "modification"]
    assert historique[1]["set"] == {"nom": "Marie DUPONT"}     # l'email n'a pas changé
    # Rien ne change : aucune écriture.
    donnees.changer("chefs", numero, {"nom": "Marie DUPONT"})
    assert db_mongo.collection().find_one({"_id": numero})["version"] == 2
    # Vider un champ le retire.
    donnees.changer("chefs", numero, {"email": ""})
    assert "email" not in db_mongo.collection().find_one({"_id": numero})
    donnees.definir_auteur(None)


def test_filtres_refuses_et_tables_separees(base):
    donnees.ajouter("chefs", {"code": "MD", "nom": "Marie"})
    donnees.ajouter("teams", {"nom": "Équipe Est"})
    with pytest.raises(ValueError):
        donnees.tous("chefs", {"code": {"$ne": None}})        # filtre déguisé
    with pytest.raises(ValueError):
        donnees.ajouter("chefs", {"cdoe": "X"})               # colonne inconnue
    assert len(donnees.tous("chefs")) == 1
    assert donnees.tous("chefs", {"code": donnees.Dans(["MD", "XX"])})[0]["nom"] == "Marie"
    assert donnees.tous("chefs", {"team_id": None})[0]["code"] == "MD"   # absent = vide


def test_suppression_notee_dans_l_historique(base):
    numero = donnees.ajouter("teams", {"nom": "Équipe Est"})
    donnees.supprimer("teams", numero)
    assert donnees.un("teams", numero) is None
    actions = [h["action"] for h in db_mongo._historique("COLLECTION").find({"doc": numero})]
    assert actions == ["creation", "suppression"]


def test_conflit_de_version(base):
    numero = donnees.ajouter("chefs", {"code": "MD", "nom": "Marie"})
    db_mongo.modifier(numero, "a@x.fr", 1, set={"nom": "Marie D."})
    with pytest.raises(db_mongo.ConflitDeVersion):
        db_mongo.modifier(numero, "b@x.fr", 1, set={"nom": "Marie DUPONT"})


def test_date_d_archivage_du_projet(lot):
    import datetime as dt
    import core
    projet, _ = lot
    core.set_projet_archive(projet["code"], 1)
    assert core.get_projet(projet["code"])["date_archive"] == dt.date.today().isoformat()
    assert core.get_projets() == [] and len(core.get_projets(archive=1)) == 1
    core.set_projet_archive(projet["code"], 0)
    assert core.get_projet(projet["code"])["date_archive"] == ""
