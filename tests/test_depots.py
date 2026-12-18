# Portail entreprises (itération 1c.2) : envoi, page « Dépôts reçus »,
# transfert vers la plateforme, refus avec motif, état miroir vu par l'entreprise.

import io
import datetime as dt
import donnees
import pytest
from pypdf import PdfReader, PdfWriter
import core


def pdf_de(nb_pages):
    """Un PDF de nb_pages pages blanches (octets)."""
    redacteur = PdfWriter()
    for _ in range(nb_pages):
        redacteur.add_blank_page(width=595, height=842)
    sortie = io.BytesIO()
    redacteur.write(sortie)
    return sortie.getvalue()


def nb_pages(contenu):
    return len(PdfReader(io.BytesIO(contenu)).pages)


def reculer_le_passe():
    """Les tests s'enchaînent dans la même seconde : on recule ce qui existe déjà
    (envois et transferts de 2 jours, bordereaux de 1 jour) pour retrouver
    l'ordre réel : envoi -> transfert -> bordereau -> nouvel envoi aujourd'hui."""
    def reculer(table, champ, jours):
        for fiche in donnees.tous(table):
            if fiche[champ]:
                texte = fiche[champ]
                if len(texte) == 10:
                    recule = (dt.date.fromisoformat(texte) - dt.timedelta(days=jours)).isoformat()
                else:
                    recule = (dt.datetime.fromisoformat(texte) - dt.timedelta(days=jours)).isoformat(timespec="seconds")
                donnees.changer(table, fiche["id"], {champ: recule})
    reculer("depots", "date_envoi", 2)
    reculer("depot_lignes", "date_traitement", 2)
    reculer("rappels_sb", "date_depot", 2)
    reculer("bordereaux", "date", 1)


@pytest.fixture
def portail(lot):
    """Le lot de test, sa fiche entreprise, un chargé d'affaires et deux positions CTA."""
    projet, lot_cree = lot
    entreprise_id = lot_cree["entreprise_id"]
    ok, contact_id = core.add_contact(entreprise_id, "Thomas BERNARD", "t.bernard@thermi-est.fr")
    assert core.set_lot_contact(lot_cree["id"], contact_id) == (True, "")
    cta1 = core.add_position("TEST-01", lot_cree["id"], "3.2.1", "CTA salles de classe",
                             "Centrale de traitement d'air double flux", ordre=1)
    cta2 = core.add_position("TEST-01", lot_cree["id"], "3.2.2", "CTA restauration",
                             "Centrale de traitement d'air double flux", ordre=2)
    return {"projet": projet, "lot": lot_cree, "entreprise_id": entreprise_id,
            "contact_id": contact_id, "cta1": cta1, "cta2": cta2}


def envoi_simple(p, position_id, pieces=("Fiche technique",)):
    """Envoi d'un fichier propre sur une position."""
    return core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [
        {"position_id": position_id, "pieces": list(pieces), "commentaire": "Version A",
         "fichiers": [{"nom": "FT_CTA.pdf", "contenu": pdf_de(2)}]}])


# ---------- pages ----------

def test_lecture_des_pages():
    assert core.pages_depuis_texte("12-14") == ([12, 13, 14], "")
    assert core.pages_depuis_texte("p. 5, 8-9") == ([5, 8, 9], "")
    assert core.pages_depuis_texte("3;3") == ([3], "")
    assert core.pages_depuis_texte("")[0] == []
    assert core.pages_depuis_texte("douze")[0] == []
    assert core.pages_depuis_texte("9-4")[0] == []
    assert core.pages_depuis_texte("8-12", nb_pages=10)[1] == "La page 12 n'existe pas (le fichier a 10 pages)."


def test_extraire_des_pages():
    extrait, erreur = core.extraire_pages(pdf_de(10), "2-4, 7")
    assert erreur == "" and nb_pages(extrait) == 4
    assert core.extraire_pages(b"pas un pdf", "1") == (None, "Le PDF est illisible.")


# ---------- envoi ----------

def test_envoi_refuse_si_incomplet(portail):
    p = portail
    commun = {"nom": "Dossier CVC.pdf", "contenu": pdf_de(20)}
    core.set_lot_contact(p["lot"]["id"], None)   # lot sans chargé d'affaires
    ok, erreurs = core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [
        {"position_id": p["cta1"], "pieces": ["Pièce inventée"], "extraits": [{"nom": "Dossier CVC.pdf"}]},
        {"position_id": p["cta2"], "pieces": [], "extraits": [{"nom": "Dossier CVC.pdf", "extrait": "15-30"}],
         "fichiers": [{"nom": "outil.exe", "contenu": b"MZ"}]},
    ], [commun, {"nom": "Inutile.zip", "contenu": b"PK"}])
    assert ok is False
    texte = "\n".join(erreurs)
    assert "Désignez le chargé d'affaires du lot" in texte
    assert "« Pièce inventée » ne fait pas partie des pièces attendues" in texte
    assert "3.2.1 CTA salles de classe : indiquez les pages de « Dossier CVC.pdf »" in texte
    assert "La page 30 n'existe pas" in texte
    assert "3.2.2 CTA restauration : choisissez au moins une pièce" in texte
    assert "« outil.exe » : ce type de fichier est interdit" in texte
    assert "« Inutile.zip » n'est rattaché à aucune ligne" in texte
    assert core.get_depots_en_attente() == []


def test_envoi_sur_un_lot_d_une_autre_entreprise(portail):
    ok, autre = core.add_entreprise("Hydro Alsace")
    ok, erreurs = core.enregistrer_envoi(autre, portail["lot"]["id"], [])
    assert (ok, erreurs) == (False, ["Ce lot n'est pas accessible à votre entreprise."])


def test_envoi_accepte_tous_types_de_fichiers(portail):
    p = portail
    ok, depot_id = core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [
        {"position_id": p["cta1"], "pieces": ["Plan d'implantation côté"],
         "fichiers": [{"nom": "Selection.xlsx", "contenu": b"xlsx"}, {"nom": "Plan.DWG", "contenu": b"dwg"},
                      {"nom": "Note.docx", "contenu": b"docx"}]}])
    assert ok, depot_id
    noms = [f["nom"] for f in core.get_depots_en_attente()[0]["lignes"][0]["fichiers"]]
    assert noms == ["Selection.xlsx", "Plan.dwg", "Note.docx"]


def test_envoi_avec_dossier_commun_et_etat_transmis(portail):
    p = portail
    ok, depot_id = core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [
        {"position_id": p["cta1"], "pieces": ["Fiche technique", "Plan d'implantation côté"],
         "extraits": [{"nom": "Dossier CVC.pdf", "extrait": "2-4"}, {"nom": "Debits.xlsx", "extrait": "ignoré"}]},
        {"position_id": p["cta2"], "pieces": ["Fiche technique"],
         "extraits": [{"nom": "Dossier CVC.pdf", "extrait": "5-6"}]},
    ], [{"nom": "Dossier CVC.pdf", "contenu": pdf_de(8)}, {"nom": "Debits.xlsx", "contenu": b"xlsx"}])
    assert ok, depot_id
    depots = core.get_depots_en_attente()
    assert len(depots) == 1
    depot = depots[0]
    assert depot["entreprise"] == "Thermi Est" and depot["contact_nom"] == "M. Thomas BERNARD"
    assert depot["echeance"] > depot["date_envoi"][:10]
    premiere = depot["lignes"][0]
    assert premiere["position"]["pos"] == "3.2.1" and premiere["visa_emis"] is None
    assert [(f["nom"], f["extrait"], f["commun"]) for f in premiere["fichiers"]] == \
        [("Dossier CVC.pdf", "2-4", 1), ("Debits.xlsx", "", 1)]
    # Le gros PDF commun n'est stocké qu'une fois.
    assert premiere["fichiers"][0]["contenu_id"] == depot["lignes"][1]["fichiers"][0]["contenu_id"]
    # Côté entreprise : « transmis » ; pas de nouveau dépôt possible sur ces lignes.
    statut = core.statut_miroir(p["cta1"])
    assert statut["etat"] == core.ETAT_TRANSMIS and not core.peut_deposer(statut)
    ok, erreurs = envoi_simple(p, p["cta1"])
    assert ok is False and "déjà transmis ou en cours d'examen" in erreurs[0]


def test_filtre_par_chef_de_projet(portail):
    envoi_simple(portail, portail["cta1"])
    chef = portail["projet"]["chef"]
    assert core.nb_lignes_en_attente() == 1
    assert core.nb_lignes_en_attente([chef]) == 1
    assert core.nb_lignes_en_attente(["XX"]) == 0


# ---------- transfert ----------

def test_transfert_sans_visa_emis(portail):
    p = portail
    core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [
        {"position_id": p["cta1"], "pieces": ["Fiche technique"],
         "extraits": [{"nom": "Dossier CVC.pdf", "extrait": "2-4"}]},
        {"position_id": p["cta2"], "pieces": ["Fiche technique"],
         "extraits": [{"nom": "Dossier CVC.pdf", "extrait": "5"}]},
    ], [{"nom": "Dossier CVC.pdf", "contenu": pdf_de(8)}])
    depot = core.get_depots_en_attente()[0]
    date_envoi = depot["date_envoi"][:10]
    compte_rendu = core.transferer_lignes([depot["lignes"][0]["id"]], traite_par="CM")
    assert compte_rendu[0]["archive"] is False and compte_rendu[0]["nb_fichiers"] == 1
    # Seules les pages indiquées rejoignent la position.
    fichiers = core.get_fichiers(p["cta1"])
    assert fichiers[0]["nom"] == "Dossier CVC p.2-4.pdf"
    assert nb_pages(core.read_fichier(fichiers[0])) == 3
    # Pièce « À vérifier » datée de l'envoi ; rappel SB démarré à la date d'envoi.
    position = core.get_position(p["cta1"])
    fiche = [x for x in position["att"] if x["n"] == "Fiche technique"][0]
    assert (fiche["s"], fiche["d"]) == (core.STATUT_A_VERIFIER, date_envoi)
    assert core.rappel_ouvert(p["cta1"])["date_depot"] == date_envoi
    assert core.get_positions("TEST-01", p["lot"]["id"], archive=1) == []
    assert core.statut_miroir(p["cta1"])["etat"] == core.ETAT_EXAMEN
    # L'autre ligne du même envoi reste à traiter ; une ligne ne se transfère qu'une fois.
    assert core.nb_lignes_en_attente() == 1
    assert core.transferer_lignes([depot["lignes"][0]["id"]])[0]["erreur"] != ""


def test_cycle_complet_avec_ancien_visa(portail):
    p = portail
    projet, lot_cree = p["projet"], p["lot"]
    # 1er cycle : envoi, transfert, bordereau VAOB.
    envoi_simple(p, p["cta1"])
    core.transferer_lignes([core.get_depots_en_attente()[0]["lignes"][0]["id"]])
    position = core.get_position(p["cta1"])
    position["avis"] = "VAOB"
    position["rem"] = "Débit de reprise insuffisant."
    position["datevisa"] = "2026-10-14"
    core.save_position(position)
    core.emettre_bordereau(projet, lot_cree, [position])
    reculer_le_passe()
    statut = core.statut_miroir(p["cta1"])
    assert statut["etat"] == core.ETAT_VISE and core.peut_deposer(statut)
    assert (statut["avis"], statut["bordereau"], statut["observations"]) == \
        ("VAOB", "VISA N°01", "Débit de reprise insuffisant.")
    # 2e cycle : le visa émis passe dans « Anciens visas ».
    envoi_simple(p, p["cta1"])
    ligne = core.get_depots_en_attente()[0]["lignes"][0]
    assert ligne["visa_emis"]["libelle"] == "VISA N°01"
    compte_rendu = core.transferer_lignes([ligne["id"]])
    assert compte_rendu[0]["archive"] is True and compte_rendu[0]["bordereau"] == "VISA N°01"
    anciens = core.get_positions("TEST-01", lot_cree["id"], archive=1)
    assert len(anciens) == 1 and anciens[0]["avis"] == "VAOB" and anciens[0]["datevisa"] == "2026-10-14"
    assert core.get_position(p["cta1"])["datevisa"] == ""
    # Deux versions du même fichier sur la position.
    assert [f["version"] for f in core.get_fichiers(p["cta1"])] == [2, 1]
    assert core.statut_miroir(p["cta1"])["etat"] == core.ETAT_EXAMEN


# ---------- refus ----------

def test_refus_avec_motif_et_mail(portail):
    p = portail
    envoi_simple(p, p["cta1"])
    envoi_simple(p, p["cta2"])
    lignes = [d["lignes"][0]["id"] for d in core.get_depots_en_attente()]
    assert core.refuser_lignes(lignes[:1], "  ") == (False, "Le motif du refus est obligatoire.")
    assert core.refuser_lignes(lignes[:1], "PV d'un autre produit.", "CM") == (True, 1)
    assert core.refuser_lignes(lignes[:1], "deux fois") == (True, 0)
    # Rien n'est entré dans la plateforme.
    assert core.get_fichiers(p["cta1"]) == []
    assert core.rappel_ouvert(p["cta1"]) is None
    # Côté entreprise : à fournir, avec le motif ; nouveau dépôt possible.
    statut = core.statut_miroir(p["cta1"])
    assert statut["etat"] == core.ETAT_A_FOURNIR and core.peut_deposer(statut)
    assert (statut["refus"]["motif"], statut["refus"]["contact"]) == ("PV d'un autre produit.", "M. Thomas BERNARD")
    assert core.nb_lignes_en_attente() == 1
    # Brouillon de mail au seul chargé d'affaires (personne en copie), sans politesse.
    mail = core.build_eml_refus(lignes[:1]).decode("utf-8")
    assert "To: t.bernard@thermi-est.fr\r\nSubject:" in mail
    assert "Cc:" not in mail
    assert "Subject: Construction d'une école — Lot 05 - CHAUFFAGE VENTILATION — Documents non acquis" in mail
    assert "Bonjour M. Thomas BERNARD," in mail
    assert "   •  3.2.1 CTA salles de classe" in mail
    assert "Motif : PV d'un autre produit." in mail
    assert "Cordialement" not in mail
    # Après un nouvel envoi, le refus n'est plus affiché.
    envoi_simple(p, p["cta1"])
    assert core.statut_miroir(p["cta1"])["refus"] is None


def test_historique_et_journal(portail):
    p = portail
    envoi_simple(p, p["cta1"])
    envoi_simple(p, p["cta2"])
    lignes = [d["lignes"][0]["id"] for d in core.get_depots_en_attente()]
    core.transferer_lignes(lignes[:1], "CM")
    core.refuser_lignes(lignes[1:], "Pas le bon produit.", "CM")
    historique = core.get_historique_envois(p["entreprise_id"], p["lot"]["id"])
    assert sorted((h["libelle"], h["statut"], h["nb_fichiers"]) for h in historique) == [
        ("3.2.1 CTA salles de classe", core.LIGNE_TRANSFEREE, 1),
        ("3.2.2 CTA restauration", core.LIGNE_REFUSEE, 1)]
    journal = core.get_journal_depots()
    assert {j["statut"] for j in journal} == {core.LIGNE_TRANSFEREE, core.LIGNE_REFUSEE}
    assert journal[0]["entreprise"] == "Thermi Est"
    assert core.get_journal_depots(["XX"]) == []


def test_demo_du_portail(base):
    import demo
    assert demo.charger_demo()
    envois = core.get_depots_en_attente()
    assert sorted(e["entreprise"] for e in envois) == ["Clim'Est", "Clim'Est", "Thermi Est"]
    # Dont un document non prévu (soumission libre), sans position.
    libres = [l for e in envois for l in e["lignes"] if l["position"].get("libre")]
    assert [l["position"]["des"] for l in libres] == ["Rideau d'air chaud du hall d'entrée"]
    assert core.connexion_entreprise("thermi-est", demo.COMPTES_DEMO["Thermi Est"][1]) is not None
    assert len(core.get_journal_depots()) == 1   # l'envoi refusé
    assert demo.ajouter_portail_demo() is False  # une seule fois


def test_miroir_du_lot(portail):
    envoi_simple(portail, portail["cta2"])
    miroir = core.get_miroir_lot(portail["lot"]["id"])
    assert [(x["pos"], x["miroir"]["etat"]) for x in miroir] == \
        [("3.2.1", core.ETAT_A_FOURNIR), ("3.2.2", core.ETAT_TRANSMIS)]


# ---------- itération 1d ----------

def test_charge_d_affaires_par_lot(portail):
    p = portail
    lot_id = p["lot"]["id"]
    # Le chargé d'affaires du lot est recopié comme interlocuteur titulaire (bordereau, relances).
    lot = core.get_lot(lot_id)
    assert (lot["contact_nom"], lot["contact_email"]) == ("Thomas BERNARD", "t.bernard@thermi-est.fr")
    # Un deuxième lot de la même entreprise peut avoir un autre chargé d'affaires.
    autre_lot = core.add_lot("TEST-01", "07", "PLOMBERIE", "Thermi Est")
    ok, sophie = core.add_contact(p["entreprise_id"], "Sophie MULLER", "s.muller@thermi-est.fr", "Mme", "06 00")
    assert core.set_lot_contact(autre_lot, sophie) == (True, "")
    assert core.get_contact_lot(autre_lot)["nom"] == "Sophie MULLER"
    assert core.get_contact_lot(lot_id)["nom"] == "Thomas BERNARD"
    # Une modification du contact (SB ou entreprise) est recopiée dans ses lots.
    assert core.update_contact(sophie, "Sophie MULLER-KLEIN", "s.muller@thermi-est.fr", "Mme", "06 01")[0]
    assert (core.get_lot(autre_lot)["contact_nom"], core.get_lot(autre_lot)["contact_tel"]) == \
        ("Sophie MULLER-KLEIN", "06 01")
    # Contact d'une autre entreprise : refusé.
    ok, hydro = core.add_entreprise("Hydro Alsace")
    ok, intrus = core.add_contact(hydro, "Paul KIEFFER", "p.kieffer@hydro.fr")
    assert core.set_lot_contact(lot_id, intrus)[0] is False
    # Contact retiré : le lot attend un nouveau chargé d'affaires.
    core.retirer_contact(sophie)
    assert core.get_contact_lot(autre_lot) is None and core.get_lot(autre_lot)["contact_nom"] == ""


def test_interlocuteur_saisi_devient_charge_d_affaires(lot):
    projet, lot_cree = lot
    # À la création du lot, l'interlocuteur saisi en texte devient un contact.
    contact = core.get_contact_lot(lot_cree["id"])
    assert (contact["nom"], contact["email"], contact["telephone"]) == \
        ("Thomas BERNARD", "t.bernard@example.com", "06 12 34 56 78")
    core.save_lot(core.get_lot(lot_cree["id"]))
    assert len(core.get_contacts(lot_cree["entreprise_id"])) == 1


def test_piece_autre_devient_une_piece_de_la_position(portail):
    p = portail
    ligne = {"position_id": p["cta1"], "pieces": ["Fiche technique", core.PIECE_AUTRE],
             "fichiers": [{"nom": "PV.pdf", "contenu": pdf_de(1)}]}
    ok, erreurs = core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [ligne])
    assert ok is False and "précisez la pièce « Autre »" in erreurs[0]
    ligne["autre"] = "PV d'essai en usine"
    ok, depot_id = core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [ligne])
    assert ok, depot_id
    envoi = core.get_depots_en_attente()[0]
    assert envoi["lignes"][0]["pieces"] == ["Fiche technique", "PV d'essai en usine"]
    core.transferer_lignes([envoi["lignes"][0]["id"]])
    pieces = {x["n"]: x["s"] for x in core.get_position(p["cta1"])["att"]}
    assert pieces["PV d'essai en usine"] == core.STATUT_A_VERIFIER


def test_plan_un_seul_fichier_sans_piece(portail):
    p = portail
    plan = core.add_position("TEST-01", p["lot"]["id"], "", "Plan EXE RDC", core.TRAME_A_DEFINIR)
    deux = [{"nom": "A.pdf", "contenu": pdf_de(1)}, {"nom": "B.pdf", "contenu": pdf_de(1)}]
    ok, erreurs = core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"],
                                         [{"position_id": plan, "pieces": [], "fichiers": deux}])
    assert ok is False and "déposez un seul fichier" in erreurs[0]
    # Plan sans pièce attendue (trame « À définir ») : accepté sans choisir de pièce.
    ok, depot_id = core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"],
                                          [{"position_id": plan, "pieces": [], "fichiers": deux[:1]}])
    assert ok, depot_id


def test_numero_du_visa_actuel_et_des_anciens(portail):
    p = portail
    projet, lot_cree = p["projet"], p["lot"]
    # Visa en cours : pas encore de n°.
    assert core.visa_actuel(p["cta1"], lot_cree["id"]) is None
    # Bordereau n°1 sans la position 3.2.1, puis n°2 avec : trous possibles.
    core.emettre_bordereau(projet, lot_cree, [core.get_position(p["cta2"])])
    core.emettre_bordereau(projet, lot_cree, [core.get_position(p["cta1"])])
    assert core.visa_actuel(p["cta1"], lot_cree["id"])["libelle"] == "VISA N°02"
    # « Nouveau visa » : l'ancien garde son n°, le visa actuel redevient « en cours ».
    copie = core.archive_position(p["cta1"])
    assert core.get_position(copie)["visa_bordereau_id"] is not None
    assert core.visa_actuel(p["cta1"], lot_cree["id"]) is None
    # Un second « Nouveau visa » sans bordereau entre-temps : ancien visa sans n°.
    copie2 = core.archive_position(p["cta1"])
    assert core.get_position(copie2)["visa_bordereau_id"] is None


# ---------- compteur de visa SB dès le dépôt ----------

def test_compteur_demarre_au_depot_et_garde_sa_date_au_transfert(portail):
    p = portail
    envoi_simple(p, p["cta1"])
    envoi = core.get_depots_en_attente()[0]
    rappel = core.rappel_ouvert(p["cta1"])
    assert rappel["avant_transfert"] is True
    assert rappel["date_depot"] == envoi["date_envoi"][:10]
    assert rappel["echeance"] == envoi["echeance"]
    assert rappel["id"] is None and rappel["fichiers"] != []
    # Le transfert ne redémarre pas le compteur.
    core.transferer_lignes([envoi["lignes"][0]["id"]])
    apres = core.rappel_ouvert(p["cta1"])
    assert apres["avant_transfert"] is False and apres["id"] is not None
    assert (apres["date_depot"], apres["echeance"]) == (rappel["date_depot"], rappel["echeance"])
    assert len(core.get_rappels_sb(lot_id=p["lot"]["id"])) == 1


def test_refus_arrete_le_compteur_et_nouvel_envoi_repart_de_zero(portail):
    p = portail
    envoi_simple(p, p["cta1"])
    ligne = core.get_depots_en_attente()[0]["lignes"][0]
    core.refuser_lignes([ligne["id"]], "Mauvais document.")
    assert core.rappel_ouvert(p["cta1"]) is None
    assert core.get_rappels_sb(lot_id=p["lot"]["id"]) == []
    donnees.changer_tous("depots", {}, {"date_envoi": "2026-01-05"})
    envoi_simple(p, p["cta1"])
    assert core.rappel_ouvert(p["cta1"])["date_depot"] == core.get_depots_en_attente()[0]["date_envoi"][:10]
    assert core.rappel_ouvert(p["cta1"])["date_depot"] != "2026-01-05"


def test_refus_garde_le_rappel_du_document_deja_recu(portail):
    p = portail
    envoi_simple(p, p["cta1"])
    # Pendant l'attente, SB dépose lui-même un document sur la position.
    core.save_fichier(p["projet"], p["lot"], core.get_position(p["cta1"]), "Note.pdf", b"%PDF")
    donnees.changer_tous("rappels_sb", {}, {"date_depot": "2026-01-05", "echeance": "2026-01-19"})
    # Pas de deuxième compteur, l'échéance en cours n'est pas repoussée.
    assert len(core.get_rappels_sb(position_id=p["cta1"])) == 1
    core.refuser_lignes([core.get_depots_en_attente()[0]["lignes"][0]["id"]], "Mauvais document.")
    assert core.rappel_ouvert(p["cta1"])["echeance"] == "2026-01-19"


def test_document_non_prevu_compte_sans_position(portail):
    p = portail
    fichier = {"nom": "Note.pdf", "contenu": pdf_de(1)}
    ligne = {"libre": {"type": core.LIBRE_PLAN, "pos": "P9", "des": "Plan chaufferie"},
             "pieces": [], "commentaire": "", "fichiers": [fichier], "extraits": []}
    ok, _ = core.enregistrer_envoi(p["entreprise_id"], p["lot"]["id"], [ligne])
    assert ok
    rappels = core.get_rappels_sb(lot_id=p["lot"]["id"])
    assert len(rappels) == 1 and rappels[0]["position_id"] is None
    assert (rappels[0]["pos"], rappels[0]["des"], rappels[0]["ptype"]) == ("", "Plan chaufferie", core.LIBRE_PLAN)
