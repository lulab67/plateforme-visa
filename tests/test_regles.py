# Règles « pures » : libellés, adresses, composition du bordereau, jours ouvrés.

import datetime as dt
import calendrier
import core


def test_type_of():
    assert core.type_of("Plan d'exécution") == "Plan"
    assert core.type_of("Note de calcul") == "NdC"
    assert core.type_of("Autre document") == "Document"
    assert core.type_of("Centrale de traitement d'air double flux") == "Matériel"


def test_lignes_adresse():
    assert core.lignes_adresse("5 rue des Lilas\n67000 Strasbourg") == ("5 rue des Lilas", "67000 Strasbourg")
    assert core.lignes_adresse("  Bâtiment B\n\n5 rue X\n67000 Strasbourg ") == (
        "Bâtiment B", "5 rue X 67000 Strasbourg")
    assert core.lignes_adresse("") == ("", "")


def test_libelle_lot():
    assert core.libelle_lot({"lot_numero": "05", "lot_denomination": "CVC"}) == "Lot 05 - CVC"
    assert core.libelle_lot({"lot_numero": "05", "lot_denomination": ""}) == "Lot 05"
    assert core.libelle_lot({"lot": "Lot 06 - Plomberie (ancien)"}) == "Lot 06 - Plomberie (ancien)"


def test_compose_attendus():
    pieces = [{"n": "Fiche technique", "s": "Reçu et ok"},
              {"n": "Courbe pompe", "s": "Manquant"},
              {"n": "Note acoustique", "s": "MAJ attendue"}]
    assert core.compose_attendus(pieces) == (
        "[reçu] Fiche technique · [manquant] Courbe pompe · [MAJ attendue] Note acoustique")
    assert core.compose_attendus([]) == "—"


def test_last_recu_prend_la_date_la_plus_recente():
    pieces = [{"n": "a", "s": "Reçu et ok", "d": "2026-03-01"},
              {"n": "b", "s": "Reçu et ok", "d": "2026-05-10"},
              {"n": "c", "s": "Manquant", "d": "2026-09-01"}]
    assert core.last_recu(pieces) == "2026-05-10"
    assert core.last_recu([{"n": "a", "s": "Manquant", "d": ""}]) == ""


def test_norm_supprime_accents_et_majuscules():
    assert core._norm("Régulation GTB Économe") == "regulation gtb econome"


def test_date_iso_vers_date():
    assert core._date("2026-07-08").day == 8
    assert core._date("") is None
    assert core._date("pas une date") is None


def test_noms_de_fichiers_assainis():
    assert core._san('CTA: "R+1" / niveau?') == "CTA_ _R+1_ _ niveau_"
    assert core._san("") == "SANS-REF"
    assert core._san_file("Fiche*CTA.PDF") == "Fiche_CTA.pdf"


# ---- calendrier d'Alsace-Moselle ----

def test_paques():
    assert calendrier.paques(2026) == dt.date(2026, 4, 5)
    assert calendrier.paques(2027) == dt.date(2027, 3, 28)


def test_jours_feries_alsace_moselle():
    feries = calendrier.jours_feries(2026)
    assert dt.date(2026, 4, 3) in feries     # Vendredi saint
    assert dt.date(2026, 12, 26) in feries   # Saint-Étienne
    assert dt.date(2026, 5, 14) in feries    # Ascension
    assert dt.date(2026, 5, 25) in feries    # Lundi de Pentecôte
    assert len(feries) == 13


def test_ajouter_jours_ouvres_saute_week_end_et_feries():
    vendredi = dt.date(2026, 10, 30)
    assert calendrier.ajouter_jours_ouvres(vendredi, 1) == dt.date(2026, 11, 2)
    # 10 jours ouvrés après le vendredi 30/10/2026 : 2-6/11 (5), 9-10/11 (7),
    # 11/11 férié, 12-13/11 (9) -> lundi 16/11.
    assert calendrier.ajouter_jours_ouvres(vendredi, 10) == dt.date(2026, 11, 16)
    # Noël 2026 : vendredi 25 et samedi 26 -> le jeudi 24 + 1 = lundi 28.
    assert calendrier.ajouter_jours_ouvres(dt.date(2026, 12, 24), 1) == dt.date(2026, 12, 28)


def test_jours_ouvres_restants():
    lundi = dt.date(2026, 11, 2)
    assert calendrier.jours_ouvres_restants(lundi, dt.date(2026, 11, 6)) == 4
    assert calendrier.jours_ouvres_restants(lundi, lundi) == 0
    assert calendrier.jours_ouvres_restants(dt.date(2026, 11, 9), dt.date(2026, 11, 6)) == -1


def test_marquer_a_verifier_toutes_les_pieces_non_ok():
    position = {"att": [{"n": "Fiche technique", "s": "Reçu et ok", "d": "2026-03-01"},
                        {"n": "PV feu", "s": "Manquant", "d": ""},
                        {"n": "Note de calcul", "s": "MAJ attendue", "d": ""}]}
    core.marquer_a_verifier(position)
    statuts = [piece["s"] for piece in position["att"]]
    assert statuts == ["Reçu et ok", core.STATUT_A_VERIFIER, core.STATUT_A_VERIFIER]
    assert position["att"][0]["d"] == "2026-03-01"
    assert position["att"][1]["d"] != ""


def test_marquer_a_verifier_pieces_choisies():
    position = {"att": [{"n": "Fiche technique", "s": "Reçu et ok", "d": "2026-03-01"},
                        {"n": "PV feu", "s": "Manquant", "d": ""},
                        {"n": "Note de calcul", "s": "Manquant", "d": ""}]}
    core.marquer_a_verifier(position, ["PV feu", "Fiche technique"])
    statuts = [piece["s"] for piece in position["att"]]
    # Une pièce « Reçu et ok » n'est jamais rétrogradée.
    assert statuts == ["Reçu et ok", core.STATUT_A_VERIFIER, "Manquant"]
