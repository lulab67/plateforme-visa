# Données : chefs, projets, lots, positions, trames, archivage, suppressions.

import core
import donnees


def test_init_db_cree_les_trames_par_defaut(base):
    noms = core.trame_names()
    for nom in core.DEFAULT_TRAMES:
        assert nom in noms
    # Base neuve : les trames système + celles du tableau livré (templates/TRAMES_VISA.xlsx).
    assert len(noms) == len(core.DEFAULT_TRAMES) + len(core.trames_par_defaut())
    assert "PAC air/eau" in noms and "WC" in noms


def test_trame_par_defaut_renommee_ne_reapparait_pas(base):
    trame = core.get_trame_by_nom("PAC air/eau")
    assert core.save_trame(trame["id"], "PAC air-eau maison", ["Doc unique"], [], []) == (True, "")
    core.init_db()
    assert core.get_trame_by_nom("PAC air/eau") is None
    assert core.get_trame_by_nom("PAC air-eau maison")["docs"] == ["Doc unique"]


def test_trames_systeme_toujours_presentes_et_protegees(base):
    trame = core.get_trame_by_nom(core.TRAME_A_DEFINIR)
    ok, message = core.save_trame(trame["id"], "Autre nom", [], [], [])
    assert not ok and "ne peut pas être renommée" in message
    ok, message = core.delete_trame(trame["id"])
    assert not ok
    autre = core.get_trame_by_nom(core.TRAME_AUTRE)
    assert core.save_trame(autre["id"], core.TRAME_AUTRE, ["Doc"], [], []) == (True, "")


def test_code_chef_depuis_initiales_et_doublons(base):
    assert core.add_chef("Marie Dupont") == "MD"
    assert core.add_chef("Michel Durand") == "MD2"
    assert core.add_chef("") == "CP"


def test_chef_avec_coordonnees(base):
    code = core.add_chef("Marie Dupont", "m.dupont@solares-bauen.fr", "03 88 00 00 09")
    core.update_chef(code, "Marie DUPONT", "marie@solares-bauen.fr", "")
    chef = core.get_chef(code)
    del chef["id"]   # numéro de la fiche dans la base
    assert chef == {"code": "MD", "nom": "Marie DUPONT",
                                   "email": "marie@solares-bauen.fr", "telephone": "",
                                   "team_id": None}


def test_suppression_chef_refusee_si_projet(base):
    code = core.add_chef("Marie Dupont")
    core.add_projet("P1", "Projet", code, "MOA", "Adresse")
    ok, message = core.delete_chef(code)
    assert not ok and "1 projet" in message
    core.delete_projet("P1")
    assert core.delete_chef(code) == (True, "")


def test_creer_un_projet_existant_est_refuse(base):
    core.add_chef("Marie Dupont")
    core.add_chef("Paul Martin")
    assert core.add_projet("P1", "Projet de Marie", "MD", "MOA", "Adresse") == (True, "")
    ok, message = core.add_projet("P1", "Autre projet", "PM", "MOA 2", "Adresse 2")
    assert not ok and "déjà utilisé" in message
    assert core.get_projet("P1")["chef"] == "MD"
    assert core.get_projet("P1")["nom"] == "Projet de Marie"


def test_creer_un_projet_exige_moa_designation_adresse(base):
    core.add_chef("Marie Dupont")
    ok, message = core.add_projet("P1", "", "MD", "", "")
    assert not ok
    assert "maître d'ouvrage" in message and "désignation" in message and "adresse" in message
    assert core.get_projet("P1") is None


def test_modifier_un_projet(base):
    core.add_chef("Marie Dupont")
    core.add_chef("Paul Martin")
    core.add_projet("P1", "École", "MD", "Ville", "1 rue A\n67000 Strasbourg")
    assert core.update_projet("P1", "École primaire", "PM", "Eurométropole", "2 rue B") == (True, "")
    projet = core.get_projet("P1")
    assert (projet["nom"], projet["chef"], projet["moa"], projet["adresse"]) == (
        "École primaire", "PM", "Eurométropole", "2 rue B")
    assert core.update_projet("P1", "", "PM", "x", "y")[0] is False


def test_interlocuteur_est_le_chef_du_projet(lot):
    projet, l = lot
    assert core.interlocuteur(projet) == {"nom": "Christian Mahler",
                                          "email": "c.mahler@solares-bauen.fr",
                                          "telephone": "03 88 00 00 01"}


def test_interlocuteur_est_la_personne_connectee(lot):
    projet, l = lot
    core.add_chef("Marie Dupont", "m.dupont@solares-bauen.fr", "03 88 00 00 02")
    # Connue comme chef de projet (même adresse, majuscules ignorées) : sa fiche.
    assert core.interlocuteur(projet, "M.Dupont@solares-bauen.fr", "Dupont Marie") == {
        "nom": "Marie Dupont", "email": "m.dupont@solares-bauen.fr", "telephone": "03 88 00 00 02"}
    # Inconnue : nom du compte Microsoft, sinon déduit de l'adresse.
    assert core.interlocuteur(projet, "a.martin@solares-bauen.fr", "Antoine Martin") == {
        "nom": "Antoine Martin", "email": "a.martin@solares-bauen.fr", "telephone": ""}
    assert core.interlocuteur(projet, "jean.paul.klein@solares-bauen.fr")["nom"] == "Jean Paul KLEIN"


def test_archivage_projet(base):
    code = core.add_chef("Marie Dupont")
    core.add_projet("P1", "Projet", code, "MOA", "Adresse")
    core.set_projet_archive("P1", 1)
    assert core.get_projets(code) == []
    assert [p["code"] for p in core.get_projets(code, archive=1)] == ["P1"]


def test_lot_numero_denomination_et_titulaire(lot):
    projet, l = lot
    assert l["lot"] == "Lot 05 - CHAUFFAGE VENTILATION"
    assert (l["entreprise"], l["contact_nom"], l["contact_tel"]) == ("Thermi Est", "Thomas BERNARD", "06 12 34 56 78")
    assert l["delai_visa_sb"] == core.DELAI_VISA_SB
    l["lot_numero"], l["lot_denomination"], l["entreprise"] = "06", "PLOMBERIE", "Hydro Alsace"
    l["delai_visa_sb"] = 5
    core.save_lot(l)
    relu = core.get_lot(l["id"])
    assert (relu["lot"], relu["entreprise"], relu["delai_visa_sb"]) == ("Lot 06 - PLOMBERIE", "Hydro Alsace", 5)


def test_position_generee_depuis_la_trame(lot):
    projet, l = lot
    pid = core.add_position("TEST-01", l["id"], "3.1", "PAC air/eau", "PAC air/eau")
    p = core.get_position(pid)
    trame = core.get_trame_by_nom("PAC air/eau")
    assert [a["n"] for a in p["att"]] == trame["docs"]
    assert all(a["s"] == "Manquant" for a in p["att"])
    assert p["ctrl"][0] == {"n": trame["controles"][0]["n"], "v": 0, "so": 0, "c": ""}
    assert (p["avis"], p["relance"], p["ptype"]) == ("MQ", 1, "Matériel")


def test_save_position_aller_retour(lot):
    projet, l = lot
    pid = core.add_position("TEST-01", l["id"], "3.1", "PAC", "PAC air/eau")
    p = core.get_position(pid)
    p["avis"], p["marque"], p["rem_histo"] = "VSO", "Daikin", "note interne"
    p["att"][0]["s"], p["att"][0]["d"] = "Reçu et ok", "2026-10-01"
    core.save_position(p)
    relu = core.get_position(pid)
    assert (relu["avis"], relu["marque"], relu["rem_histo"]) == ("VSO", "Daikin", "note interne")
    assert relu["att"][0] == {"n": "Fiche technique", "s": "Reçu et ok", "d": "2026-10-01"}


def test_anciens_statuts_de_piece_convertis(lot):
    projet, l = lot
    pid = core.add_position("TEST-01", l["id"], "3.1", "PAC", core.TRAME_AUTRE)
    donnees.changer("positions", pid, {"attendus": [{"n": "Doc", "s": "Reçu", "d": ""}]})
    assert core.get_position(pid)["att"][0]["s"] == "Reçu et ok"


def test_apply_trame_ne_detruit_pas_les_attendus_saisis(lot):
    projet, l = lot
    pid = core.add_position("TEST-01", l["id"], "3.1", "CTA", core.TRAME_AUTRE)
    p = core.get_position(pid)
    p["att"][0]["s"] = "Reçu et ok"
    core.apply_trame(p, "Centrale de traitement d'air double flux")
    relu = core.get_position(pid)
    assert relu["att"] == [{"n": "Fiche technique", "s": "Reçu et ok", "d": ""}]
    assert relu["famille"] == "Centrale de traitement d'air double flux"
    trame = core.get_trame_by_nom("Centrale de traitement d'air double flux")
    assert len(relu["ctrl"]) == len(trame["controles"]) > 0


def test_archive_position_cree_une_copie_figee(lot):
    projet, l = lot
    pid = core.add_position("TEST-01", l["id"], "3.1", "PAC", "PAC air/eau")
    core.save_fichier(projet, l, core.get_position(pid), "fiche.pdf", b"%PDF")
    copie = core.archive_position(pid)
    assert copie != pid
    assert len(core.get_positions("TEST-01", l["id"])) == 1
    archives = core.get_positions("TEST-01", l["id"], archive=1)
    assert [a["id"] for a in archives] == [copie]
    assert archives[0]["relance"] == 0 and archives[0]["export"] == 0
    # Le fichier de l'ancien visa reste lisible (contenu partagé).
    assert core.read_fichier(core.get_fichiers(copie)[0]) == b"%PDF"
    assert core.archive_position(99999) is None


def test_relance_et_export_en_masse(lot):
    projet, l = lot
    for avis_cible in ("MQ", "VSO", "REF"):
        core.add_position("TEST-01", l["id"], "", avis_cible, core.TRAME_AUTRE)
    for p in core.get_positions("TEST-01", l["id"]):
        p["avis"] = p["des"]; core.save_position(p)
    core.set_relance_bulk("TEST-01", l["id"], None, 0)
    core.set_relance_bulk("TEST-01", l["id"], ["MQ", "REF"], 1)
    coches = {p["avis"]: p["relance"] for p in core.get_positions("TEST-01", l["id"])}
    assert coches == {"MQ": 1, "VSO": 0, "REF": 1}
    core.set_export_bulk("TEST-01", l["id"], 0)
    assert all(p["export"] == 0 for p in core.get_positions("TEST-01", l["id"]))


def test_suppression_projet_en_cascade(lot):
    projet, l = lot
    pid = core.add_position("TEST-01", l["id"], "3.1", "PAC", "PAC air/eau")
    core.save_fichier(projet, l, core.get_position(pid), "fiche.pdf", b"%PDF")
    core.log_relance("TEST-01", l["id"], 1, ["3.1"])
    core.delete_projet("TEST-01")
    for table in ("projets", "lots", "positions", "relances", "fichiers", "rappels_sb"):
        assert donnees.compter(table) == 0, table


def test_suppression_position_retire_son_rappel(lot):
    projet, l = lot
    pid = core.add_position("TEST-01", l["id"], "3.1", "PAC", "PAC air/eau")
    core.save_fichier(projet, l, core.get_position(pid), "fiche.pdf", b"%PDF")
    core.delete_position(pid)
    assert core.get_rappels_sb(lot_id=l["id"]) == []


def test_trames_creer_dupliquer_renommer_supprimer(lot):
    projet, l = lot
    assert core.add_trame("Ma trame") == "Ma trame"
    assert core.add_trame("Ma trame") == "Ma trame 2"
    trame = core.get_trame_by_nom("Ma trame")
    core.save_trame(trame["id"], "Ma trame", ["Doc"], [{"n": "Point"}], ["mot"])
    core.duplicate_trame(trame["id"])
    assert core.get_trame_by_nom("Ma trame (copie)")["docs"] == ["Doc"]
    # Renommage reporté sur les positions et l'historique d'association.
    pid = core.add_position("TEST-01", l["id"], "3.1", "Pompe", "Ma trame")
    core.record_assoc("Pompe", "Ma trame")
    assert core.save_trame(trame["id"], "Pompes", ["Doc"], [], []) == (True, "")
    assert core.get_position(pid)["famille"] == "Pompes"
    assert core.suggest_trame("Pompe") == "Pompes"
    # Nom déjà pris ou vide : refusé.
    assert core.save_trame(trame["id"], "Ma trame 2", [], [], [])[0] is False
    assert core.save_trame(trame["id"], " ", [], [], [])[0] is False
    assert core.delete_trame(trame["id"]) == (True, "")
    assert core.get_trame_by_nom("Pompes") is None


def test_suggestion_de_trame(base):
    assert core.suggest_trame("CTA double flux bureaux") == "Centrale de traitement d'air double flux"
    assert core.suggest_trame("Pompe à chaleur air/eau 120 kW") == "PAC air/eau"
    assert core.suggest_trame("Xyzzy") == core.TRAME_AUTRE
    core.record_assoc("Centrale de traitement d'air cuisine", core.TRAME_AUTRE)
    assert core.suggest_trame("Centrale de traitement d'air cuisine") == core.TRAME_AUTRE


def test_base_transversale(lot):
    projet, l = lot
    pid = core.add_position("TEST-01", l["id"], "3.1", "PAC", "PAC air/eau")
    core.add_position("TEST-01", l["id"], "", "Plan chaufferie", core.TRAME_AUTRE)
    core.archive_position(pid)
    core.log_relance("TEST-01", l["id"], 1, ["3.1"])
    core.log_relance("TEST-01", l["id"], 1, ["3.1"])
    lignes = core.db_visas()
    assert len(lignes) == 1  # le plan sans référence et la copie archivée sont exclus
    assert lignes[0]["Chef de projet"] == "Christian Mahler"
    assert lignes[0]["Lot"] == "Lot 05 - CHAUFFAGE VENTILATION"
    assert lignes[0]["Nb relances"] == 2
    assert lignes[0]["Nb itérations visa"] == 1


def test_annee_du_code_projet():
    assert core.annee_projet("2026008_GS_KUNHEIM") == "2026"
    assert core.annee_projet("2023022 39LGTS OPH BAR LE DUC") == "2023"
    assert core.annee_projet("2025010") == "2025"
    assert core.annee_projet("CPAM67-02") == ""
    assert core.annee_projet("12345") == ""   # pas une année
    assert core.annee_projet("") == ""


def test_recherche_sans_accents_ni_majuscules():
    assert core.contient_texte("Régulation GTB à revoir", "regulation")
    assert core.contient_texte("Régulation GTB à revoir", "A REVOIR")
    assert core.contient_texte("Débit (m3/h) [nominal]", "(m3/h) [")   # pas une expression régulière
    assert not core.contient_texte("Pompe à chaleur", "chaudière")
    assert not core.contient_texte(None, "pompe")
    assert core.contient_texte("n'importe quoi", "  ")                  # recherche vide


def test_base_transversale_annee(base):
    chef = core.add_chef("Christian Mahler")
    ok, message = core.add_projet("2026008_GS_KUNHEIM", "Groupe scolaire", chef, "Commune", "1 rue de la Mairie")
    assert ok, message
    lot_id = core.add_lot("2026008_GS_KUNHEIM", "05", "CHAUFFAGE")
    position_id = core.add_position("2026008_GS_KUNHEIM", lot_id, "3.1", "PAC", "PAC air/eau",
                                    marque_moe="ATLANTIC", type_moe="Alféa Extensa")
    position = core.get_position(position_id)
    position["marque"], position["typeprop"] = "DAIKIN", "Altherma 3"
    core.save_position(position)
    lignes = core.db_visas()
    assert lignes[0]["Année"] == "2026"
    assert (lignes[0]["Marque prescrite"], lignes[0]["Type prescrit"]) == ("ATLANTIC", "Alféa Extensa")
    assert (lignes[0]["Marque proposée"], lignes[0]["Type proposé"]) == ("DAIKIN", "Altherma 3")
