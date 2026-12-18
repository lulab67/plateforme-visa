# Portail entreprises (itération 1c.1) : fiches entreprises, rattachement des
# lots, compte du portail, chargés d'affaires, tables des dépôts.

import donnees
import core


def test_le_lot_est_rattache_a_sa_fiche(lot):
    projet, lot_cree = lot
    fiche = core.get_entreprise(lot_cree["entreprise_id"])
    assert fiche["nom"] == "Thermi Est"
    assert fiche["adresse"] == "12 rue du Rhin\n67000 Strasbourg"
    assert fiche["a_compte"] is False
    assert "mdp_hache" not in fiche


def test_meme_entreprise_ecrite_autrement_une_seule_fiche(lot):
    projet, lot_cree = lot
    autre = core.add_lot("TEST-01", "06", "PLOMBERIE", "  THERMI est ", "")
    assert core.get_lot(autre)["entreprise_id"] == lot_cree["entreprise_id"]
    entreprises = core.get_entreprises()
    assert len(entreprises) == 1
    assert entreprises[0]["nb_lots"] == 2


def test_lot_sans_titulaire_sans_fiche(lot):
    lot_id = core.add_lot("TEST-01", "07", "ÉLECTRICITÉ")
    assert core.get_lot(lot_id)["entreprise_id"] is None


def test_creer_modifier_supprimer_une_fiche(lot):
    projet, lot_cree = lot
    assert core.add_entreprise("thermi est") == (False, "L'entreprise « thermi est » existe déjà.")
    assert core.add_entreprise("")[0] is False
    ok, hydro = core.add_entreprise("Hydro Alsace", "3 rue\n68000 Colmar")
    assert ok
    assert core.update_entreprise(hydro, "Thermi Est")[0] is False
    # Changer l'adresse de la fiche la recopie dans ses lots (bordereau).
    fiche_id = lot_cree["entreprise_id"]
    assert core.update_entreprise(fiche_id, "Thermi Est SAS", "1 quai\n67000 Strasbourg") == (True, "")
    lot_relu = core.get_lot(lot_cree["id"])
    assert lot_relu["entreprise"] == "Thermi Est SAS"
    assert lot_relu["contact_adr"] == "1 quai\n67000 Strasbourg"
    # Une fiche encore utilisée par un lot ne se supprime pas.
    assert core.delete_entreprise(fiche_id)[0] is False
    assert core.delete_entreprise(hydro) == (True, "")


def test_choisir_le_titulaire_d_un_lot(lot):
    projet, lot_cree = lot
    ok, hydro = core.add_entreprise("Hydro Alsace", "3 rue\n68000 Colmar")
    core.set_lot_entreprise(lot_cree["id"], hydro)
    lot_relu = core.get_lot(lot_cree["id"])
    assert (lot_relu["entreprise_id"], lot_relu["entreprise"], lot_relu["contact_adr"]) == \
        (hydro, "Hydro Alsace", "3 rue\n68000 Colmar")


def test_lots_visibles_par_l_entreprise(lot):
    projet, lot_cree = lot
    chef = projet["chef"]
    core.add_projet("TEST-02", "Collège", chef, "CeA", "Adresse")
    autre = core.add_lot("TEST-02", "04", "VENTILATION", "Thermi Est")
    core.add_lot("TEST-02", "06", "PLOMBERIE", "Hydro Alsace")
    fiche_id = lot_cree["entreprise_id"]
    visibles = core.get_lots_entreprise(fiche_id)
    assert [l["id"] for l in visibles] == [lot_cree["id"], autre]
    assert visibles[0]["projet_nom"] == "Construction d'une école"
    core.set_projet_archive("TEST-02", 1)
    assert [l["id"] for l in core.get_lots_entreprise(fiche_id)] == [lot_cree["id"]]


def test_compte_du_portail(lot):
    projet, lot_cree = lot
    fiche_id = lot_cree["entreprise_id"]
    assert core.set_compte_entreprise(fiche_id, "thermi", "court")[0] is False
    assert core.set_compte_entreprise(fiche_id, " Thermi ", "motdepasse1") == (True, "")
    assert core.get_entreprise(fiche_id)["a_compte"] is True
    # Le mot de passe n'est jamais stocké en clair.
    hache = donnees.un("entreprises", fiche_id)["mdp_hache"]
    assert "motdepasse1" not in hache
    assert core.connexion_entreprise("THERMI", "motdepasse1")["id"] == fiche_id
    assert core.connexion_entreprise("thermi", "mauvais") is None
    assert core.connexion_entreprise("inconnu", "motdepasse1") is None
    # Identifiant déjà pris par une autre entreprise.
    ok, hydro = core.add_entreprise("Hydro Alsace")
    assert core.set_compte_entreprise(hydro, "thermi", "motdepasse2")[0] is False
    # Compte désactivé : plus de connexion.
    core.set_compte_actif(fiche_id, 0)
    assert core.connexion_entreprise("thermi", "motdepasse1") is None


def test_charges_d_affaires(lot):
    projet, lot_cree = lot
    fiche_id = lot_cree["entreprise_id"]
    core.retirer_contact(core.get_contact_lot(lot_cree["id"])["id"])   # celui créé avec le lot
    ok, thomas = core.add_contact(fiche_id, "Thomas BERNARD", "t.bernard@thermi-est.fr")
    assert ok
    assert core.add_contact(fiche_id, "Sophie MULLER", "pas-un-mail")[0] is False
    assert core.add_contact(fiche_id, "", "s.muller@thermi-est.fr")[0] is False
    assert core.add_contact(fiche_id, "Autre", "T.Bernard@thermi-est.fr")[0] is False
    ok, sophie = core.add_contact(fiche_id, "Sophie MULLER", "s.muller@thermi-est.fr")
    assert [c["nom"] for c in core.get_contacts(fiche_id)] == ["Sophie MULLER", "Thomas BERNARD"]
    core.retirer_contact(thomas)
    assert [c["nom"] for c in core.get_contacts(fiche_id)] == ["Sophie MULLER"]
    assert len(core.get_contacts(fiche_id, actifs_seulement=False)) == 3


def test_supprimer_le_lot_supprime_ses_depots(lot):
    projet, lot_cree = lot
    depot = donnees.ajouter("depots", {"entreprise_id": lot_cree["entreprise_id"], "projet": "TEST-01",
                                       "lot_id": lot_cree["id"], "date_envoi": "2026-10-30"})
    ligne = donnees.ajouter("depot_lignes", {"depot_id": depot, "position_id": 1})
    donnees.ajouter("depot_fichiers", {"depot_ligne_id": ligne, "nom": "a.pdf"})
    core.delete_lot(lot_cree["id"])
    for table in ("depots", "depot_lignes", "depot_fichiers"):
        assert donnees.compter(table) == 0
