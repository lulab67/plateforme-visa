# « Déjà visé ailleurs » : un produit proposé (marque + type) a-t-il déjà été
# visé sur une autre position ? Rapprochement souple, visas émis seulement.
import core


def test_ressemblance_des_produits():
    assert core.ressemblance_produit("Wilo", "Stratos 25/1-8", "WILO", "stratos 25/1-8") == "identique"
    assert core.ressemblance_produit("Atlantic", "Alféa Extensa A.I. 8", "ATLANTIC", "Alfea Extensa AI 8") == "identique"
    # Type contenu dans l'autre, faute de frappe sur la marque ou le type : approchant.
    assert core.ressemblance_produit("Wilo", "Stratos 25/1-8", "Wilo", "Stratos 25/1-8 PN10") == "approchant"
    assert core.ressemblance_produit("Atlantic", "Alfea Excellia", "Atlantik", "Alfea Excellia") == "approchant"
    assert core.ressemblance_produit("Atlantic", "Alfea Excellia", "Atlantic", "Alféa Exellia") == "approchant"
    # Autre taille (nombres différents), autre marque, ou rien à comparer : pas rapprochés.
    assert core.ressemblance_produit("Wilo", "Stratos 25/1-8", "Wilo", "Stratos 30/1-8") == ""
    assert core.ressemblance_produit("Wilo", "Stratos 25/1-8", "Grundfos", "Stratos 25/1-8") == ""
    assert core.ressemblance_produit("Wilo", "", "Wilo", "Stratos 25/1-8") == ""


def _proposer(position_id, marque, type_):
    position = core.get_position(position_id)
    position["marque"], position["typeprop"] = marque, type_
    core.save_position(position)
    return core.get_position(position_id)


def test_visas_du_meme_produit(lot):
    projet, l = lot
    autre_lot = core.get_lot(core.add_lot("TEST-01", "06", "PLOMBERIE"))
    visee = _proposer(core.add_position("TEST-01", l["id"], "3.1", "Circulateur", "Autre document"),
                      "Wilo", "Stratos 25/1-8")
    visee["avis"], visee["rem"] = "VAOB", "Fournir la courbe"
    core.save_position(visee)
    pas_emise = _proposer(core.add_position("TEST-01", l["id"], "3.2", "Circulateur ECS", "Autre document",
                                            default_export=0), "Wilo", "Stratos 25/1-8")
    core.emettre_bordereau(projet, l, core.get_positions("TEST-01", l["id"]))
    nouvelle = _proposer(core.add_position("TEST-01", autre_lot["id"], "5.1", "Circulateur", "Autre document"),
                         "WILO", "Stratos 25/1-8 PN10")

    trouves = core.visas_du_meme_produit(nouvelle)
    assert len(trouves) == 1   # la position hors bordereau n'a pas de visa émis
    assert trouves[0]["avis"] == "VAOB" and trouves[0]["remarque"] == "Fournir la courbe"
    assert trouves[0]["ressemblance"] == "approchant" and trouves[0]["numero"] == "VISA N°01"
    assert trouves[0]["lot"] == "Lot 05 - CHAUFFAGE VENTILATION"
    # Responsable du visa précédent : chef de projet du projet (et son équipe s'il en a une).
    assert trouves[0]["chef"] == "Christian Mahler" and trouves[0]["equipe"] == ""

    # Les anciens visas de la position elle-même ne sont pas « ailleurs ».
    core.archive_position(visee["id"])
    assert core.visas_du_meme_produit(core.get_position(visee["id"])) == []
    # Une position sans marque ou sans type ne cherche rien.
    assert core.visas_du_meme_produit(core.get_position(pas_emise["id"]) | {"typeprop": ""}) == []


def test_avis_mq_ou_so_ne_juge_pas_le_produit(lot):
    projet, l = lot
    autre_lot = core.get_lot(core.add_lot("TEST-01", "06", "PLOMBERIE"))
    for reference, avis in (("3.1", "MQ"), ("3.2", "SO")):
        position = _proposer(core.add_position("TEST-01", l["id"], reference, "Circulateur", "Autre document"),
                             "Grundfos", "Magna3 D 40-120")
        position["avis"] = avis
        core.save_position(position)
    core.emettre_bordereau(projet, l, core.get_positions("TEST-01", l["id"]))
    nouvelle = _proposer(core.add_position("TEST-01", autre_lot["id"], "5.1", "Circulateur", "Autre document"),
                         "Grundfos", "Magna3 D 40-120")
    assert core.visas_du_meme_produit(nouvelle) == []
