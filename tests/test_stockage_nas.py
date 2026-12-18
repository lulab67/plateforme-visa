# Fichiers sur Bifrost (NAS Synology) : stockage.py avec un faux NAS en mémoire,
# qui se comporte comme synology_client (dépôt sans écrasement, types acceptés).

import io
import pytest
import core
import stockage
from synology_client import EXTENSIONS_PERMISES, TAILLE_MAX
from test_depots import envoi_simple, pdf_de, nb_pages, portail   # noqa: F401 (fixture)


class FauxNas:
    def __init__(self):
        self.fichiers = {}
        self.en_panne = False

    def deposer(self, dossier, nom, contenu, ecraser=False):
        if self.en_panne:
            raise ConnectionError("NAS injoignable")
        if "." + nom.rsplit(".", 1)[-1].lower() not in EXTENSIONS_PERMISES:
            raise ValueError(f"Type de fichier refusé : {nom!r}")
        chemin = "/".join([*dossier, nom])
        if chemin in self.fichiers and not ecraser:
            raise FileExistsError(chemin)
        self.fichiers[chemin] = bytes(contenu)
        return chemin

    def telecharger(self, chemin):
        if self.en_panne:
            raise ConnectionError("NAS injoignable")
        return self.fichiers[chemin]


@pytest.fixture
def nas():
    faux = FauxNas()
    stockage.utiliser_nas(faux, EXTENSIONS_PERMISES, TAILLE_MAX)
    yield faux
    stockage.utiliser_memoire()


def test_depot_interne_range_le_fichier_sur_le_nas(lot, nas):
    projet, l = lot
    p = core.get_position(core.add_position("TEST-01", l["id"], "3.1", "CTA", "CTA double flux"))
    resultat = core.save_fichier(projet, l, p, "FT CTA.pdf", b"%PDF-1.4 contenu")
    assert resultat["ok"]
    fichier = core.get_fichiers(p["id"])[0]
    assert isinstance(fichier["contenu_id"], str)
    assert fichier["contenu_id"].startswith("TEST-01/documents/") and fichier["contenu_id"].endswith(".pdf")
    assert nas.fichiers[fichier["contenu_id"]] == b"%PDF-1.4 contenu"
    assert core.read_fichier(fichier) == b"%PDF-1.4 contenu"
    # Rien gardé en mémoire.
    assert stockage._memoire == {}


def test_nas_en_panne_le_depot_est_refuse_proprement(lot, nas):
    projet, l = lot
    p = core.get_position(core.add_position("TEST-01", l["id"], "3.1", "CTA", "CTA double flux"))
    nas.en_panne = True
    resultat = core.save_fichier(projet, l, p, "FT CTA.pdf", b"%PDF")
    assert resultat["ok"] is False and "serveur de fichiers" in resultat["message"]
    assert core.get_fichiers(p["id"]) == []
    assert core.rappel_ouvert(p["id"]) is None
    # Lecture impossible : None, pas d'erreur technique.
    assert stockage.lire("TEST-01/documents/absent.pdf") is None


def test_envoi_du_portail_et_transfert_sur_le_nas(portail, nas):
    p = portail
    ok, _ = envoi_simple(p, p["cta1"])
    assert ok
    assert len(nas.fichiers) == 1 and next(iter(nas.fichiers)).startswith("TEST-01/depots/")
    ligne = core.get_depots_en_attente()[0]["lignes"][0]
    nom, contenu = core.lire_fichier_depot(ligne["fichiers"][0]["id"])
    assert nom == "FT_CTA.pdf" and nb_pages(contenu) == 2
    core.transferer_lignes([ligne["id"]])
    fichier = core.get_fichiers(p["cta1"])[0]
    assert nb_pages(core.read_fichier(fichier)) == 2


def test_pages_extraites_d_un_dossier_commun_rangees_sur_le_nas(portail, nas):
    p = portail
    communs = [{"nom": "Dossier CVC.pdf", "contenu": pdf_de(6)}]
    ok, _ = core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [
        {"position_id": p["cta1"], "pieces": ["Fiche technique"], "commentaire": "",
         "fichiers": [], "extraits": [{"nom": "Dossier CVC.pdf", "extrait": "2-4"}]},
        {"position_id": p["cta2"], "pieces": ["Fiche technique"], "commentaire": "",
         "fichiers": [], "extraits": [{"nom": "Dossier CVC.pdf", "extrait": "5"}]}], communs)
    assert ok
    assert len(nas.fichiers) == 1   # le dossier commun n'est déposé qu'une fois
    lignes = [l["id"] for d in core.get_depots_en_attente() for l in d["lignes"]]
    core.transferer_lignes(lignes)
    fichier = core.get_fichiers(p["cta1"])[0]
    assert fichier["nom"] == "Dossier CVC p.2-4.pdf"
    assert fichier["contenu_id"].startswith("TEST-01/documents/")
    assert nb_pages(core.read_fichier(fichier)) == 3


def test_envoi_refuse_entierement_si_le_nas_tombe(portail, nas):
    p = portail
    nas.en_panne = True
    ok, erreurs = envoi_simple(p, p["cta1"])
    assert ok is False and "serveur de fichiers" in erreurs[0]
    assert core.get_depots_en_attente() == []
    assert core.statut_miroir(p["cta1"])["etat"] == core.ETAT_A_FOURNIR


def test_types_acceptes_par_le_nas(nas):
    assert core._verifier_fichier("Plan.dwg", b"x") == ""
    assert core._verifier_fichier("Note.docx", b"x") == ""
    message = core._verifier_fichier("Ancien.doc", b"x")
    assert "non accepté" in message and "pdf" in message
    assert "non accepté" in core._verifier_fichier("Archive.rar", b"x")


def test_sans_nas_les_types_restent_libres():
    assert stockage.sur_nas() is False
    assert core._verifier_fichier("Ancien.doc", b"x") == ""
