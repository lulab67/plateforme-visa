# Soumission libre sur la Plateforme visa partenaires : document non prévu dans la liste, rattaché
# par Solares Bauen au transfert (nouvelle position ou position existante).
import core
from test_depots import pdf_de, portail  # noqa: F401 (fixture)


def _libre(type_libre, reference, designation, fichiers=None, pieces=None):
    return {"libre": {"type": type_libre, "pos": reference, "des": designation},
            "pieces": pieces or [], "commentaire": "",
            "fichiers": fichiers if fichiers is not None else [{"nom": "Doc.pdf", "contenu": pdf_de(1)}],
            "extraits": []}


def test_controles_de_la_soumission_libre(portail):
    p = portail
    ok, erreurs = core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [
        _libre(core.LIBRE_CCTP, "", "Pompe de relevage", fichiers=[]),
        _libre(core.LIBRE_PLAN, "", "", fichiers=[{"nom": "A.pdf", "contenu": pdf_de(1)},
                                                  {"nom": "B.pdf", "contenu": pdf_de(1)}]),
    ])
    assert not ok
    texte = " | ".join(erreurs)
    assert "indiquez la référence CCTP" in texte and "déposez au moins un fichier" in texte
    assert "indiquez sa désignation" in texte and "déposez un seul fichier" in texte
    assert core.get_depots_en_attente() == []


def test_soumission_libre_cctp_cree_une_position(portail):
    p = portail
    ok, depot_id = core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [
        _libre(core.LIBRE_CCTP, "3.9.1", "Pompe de relevage local technique", pieces=["Fiche technique"])])
    assert ok, depot_id
    ligne = core.get_depots_en_attente()[0]["lignes"][0]
    assert ligne["position"]["libre"] == core.LIBRE_CCTP and ligne["position"]["id"] is None
    assert ligne["visa_emis"] is None
    historique = core.get_historique_envois(p["entreprise_id"], p["lot"]["id"])
    assert historique[0]["libelle"] == "3.9.1 Pompe de relevage local technique (document non prévu)"
    # Rien n'entre dans la Plateforme visa interne avant le transfert.
    assert len(core.get_positions("TEST-01", p["lot"]["id"])) == 2

    compte_rendu = core.transferer_lignes([ligne["id"]], traite_par="CM",
                                          destinations={ligne["id"]: {"trame": "Pompes de circulation"}})
    assert compte_rendu[0]["erreur"] == "" and compte_rendu[0]["nouvelle"] is True
    nouvelle = [x for x in core.get_positions("TEST-01", p["lot"]["id"]) if x["pos"] == "3.9.1"][0]
    assert nouvelle["des"] == "Pompe de relevage local technique"
    assert nouvelle["famille"] == "Pompes de circulation"
    fiche = [x for x in nouvelle["att"] if x["n"] == "Fiche technique"][0]
    assert fiche["s"] == core.STATUT_A_VERIFIER
    assert [f["nom"] for f in core.get_fichiers(nouvelle["id"])] == ["Doc.pdf"]
    assert core.rappel_ouvert(nouvelle["id"]) is not None
    # L'entreprise voit la nouvelle ligne « En cours d'examen ».
    assert core.statut_miroir(nouvelle["id"])["etat"] == core.ETAT_EXAMEN
    historique = core.get_historique_envois(p["entreprise_id"], p["lot"]["id"])
    assert historique[0]["libelle"] == "3.9.1 Pompe de relevage local technique"


def test_soumission_libre_rattachee_a_une_position_existante(portail):
    p = portail
    core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [
        _libre(core.LIBRE_CCTP, "HC", "Variante CTA salles", pieces=["Note acoustique"])])
    ligne = core.get_depots_en_attente()[0]["lignes"][0]
    compte_rendu = core.transferer_lignes([ligne["id"]], destinations={ligne["id"]: {"position_id": p["cta1"]}})
    assert compte_rendu[0]["nouvelle"] is False and compte_rendu[0]["erreur"] == ""
    assert len(core.get_positions("TEST-01", p["lot"]["id"])) == 2
    position = core.get_position(p["cta1"])
    # La nature déclarée devient une pièce de la position, « À vérifier ».
    assert {"n": "Note acoustique", "s": core.STATUT_A_VERIFIER} == \
        {k: v for k, v in position["att"][-1].items() if k in ("n", "s")}


def test_soumission_libre_plan_et_refus(portail):
    p = portail
    ok, depot_id = core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [
        _libre(core.LIBRE_PLAN, "ignorée", "Plan de réservations R+1")])
    assert ok, depot_id
    ligne = core.get_depots_en_attente()[0]["lignes"][0]
    assert ligne["position"]["pos"] == ""   # un plan n'a pas de référence
    # Refus : rien n'est créé ; le mail cite le document.
    assert core.refuser_lignes([ligne["id"]], "Plan illisible.", "CM") == (True, 1)
    assert "Plan de réservations R+1" in core.build_eml_refus([ligne["id"]]).decode("utf-8")
    assert len(core.get_positions("TEST-01", p["lot"]["id"])) == 2


def test_soumission_libre_plan_transferee(portail):
    p = portail
    core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [_libre(core.LIBRE_PLAN, "", "Note de calcul VMC")])
    ligne = core.get_depots_en_attente()[0]["lignes"][0]
    core.transferer_lignes([ligne["id"]])
    plan = [x for x in core.get_positions("TEST-01", p["lot"]["id"]) if x["des"] == "Note de calcul VMC"][0]
    assert core.est_plan(plan) and plan["famille"] == core.TRAME_AUTRE


def test_rattachement_a_une_position_d_un_autre_lot_refuse(portail):
    p = portail
    autre_lot = core.add_lot("TEST-01", "06", "PLOMBERIE")
    etrangere = core.add_position("TEST-01", autre_lot, "4.1", "Ballon ECS", core.TRAME_AUTRE)
    core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [_libre(core.LIBRE_CCTP, "HC", "Ballon")])
    ligne = core.get_depots_en_attente()[0]["lignes"][0]
    compte_rendu = core.transferer_lignes([ligne["id"]], destinations={ligne["id"]: {"position_id": etrangere}})
    assert compte_rendu[0]["erreur"] == "La position choisie n'appartient pas à ce lot."
    assert core.nb_lignes_en_attente() == 1   # la ligne reste à traiter
