# Registre des bordereaux émis : numérotation par lot, renumérotation,
# suppression, réexport à l'identique (n° en ligne 19).

import io
from openpyxl import load_workbook
import core


def _positions(lot_id):
    core.add_position("TEST-01", lot_id, "3.1", "PAC air/eau", "PAC air/eau")
    core.add_position("TEST-01", lot_id, "3.2", "Hors bordereau", "PAC air/eau", default_export=0)
    return core.get_positions("TEST-01", lot_id)


def test_numerotation_par_lot(lot):
    projet, l = lot
    autre_lot = core.get_lot(core.add_lot("TEST-01", "06", "PLOMBERIE"))
    positions = _positions(l["id"])
    assert core.prochain_numero(l["id"]) == 1
    premier = core.emettre_bordereau(projet, l, positions)
    second = core.emettre_bordereau(projet, l, positions)
    assert (premier["numero"], second["libelle"]) == (1, "VISA N°02")
    # Chaque lot a sa propre numérotation.
    assert core.emettre_bordereau(projet, autre_lot, [])["numero"] == 1
    assert [b["numero"] for b in core.get_bordereaux(l["id"])] == [2, 1]
    # Seules les positions cochées « Au bordereau » sont photographiées.
    assert [p["pos"] for p in premier["contenu"]["positions"]] == ["3.1"]


def test_renumerotation(lot):
    projet, l = lot
    premier = core.emettre_bordereau(projet, l, [])
    second = core.emettre_bordereau(projet, l, [])
    ok, message = core.set_numero_bordereau(second["id"], 1)
    assert not ok and "déjà utilisé" in message
    assert core.set_numero_bordereau(second["id"], "x")[0] is False
    assert core.set_numero_bordereau(second["id"], 0)[0] is False
    assert core.set_numero_bordereau(second["id"], 7) == (True, "")
    # La numérotation reprend au dernier bordereau émis.
    assert core.prochain_numero(l["id"]) == 8
    assert core.get_bordereau(premier["id"])["numero"] == 1


def test_reprise_apres_suppression(lot):
    projet, l = lot
    core.emettre_bordereau(projet, l, [])
    second = core.emettre_bordereau(projet, l, [])
    core.delete_bordereau(second["id"])
    assert core.get_bordereau(second["id"]) is None
    assert core.prochain_numero(l["id"]) == 2


def test_reexport_ligne_19(lot, gabarit):
    projet, l = lot
    bordereau = core.emettre_bordereau(projet, l, _positions(l["id"]))
    core.set_numero_bordereau(bordereau["id"], 4)
    # La photo ne bouge pas si le lot change ensuite.
    l["entreprise"] = "Autre titulaire"
    core.save_lot(l)
    fichier = core.export_bordereau(core.get_bordereau(bordereau["id"]), gabarit)
    feuille = load_workbook(io.BytesIO(fichier))["VISA MATERIEL"]
    assert feuille["A19"].value == "VISA N°04"
    assert feuille["E7"].value == "Thermi Est"


def test_emission_clot_les_rappels_de_visa_sb(lot):
    projet, l = lot
    positions = _positions(l["id"])
    for position in positions:
        core.save_fichier(projet, l, position, "fiche.pdf", b"%PDF")
    exportee, hors_bordereau = positions[0]["id"], positions[1]["id"]
    assert core.rappel_ouvert(exportee) and core.rappel_ouvert(hors_bordereau)
    core.emettre_bordereau(projet, l, core.get_positions("TEST-01", l["id"]))
    # Le visa part chez l'entreprise : rappel clos ; la position non exportée garde le sien.
    assert core.rappel_ouvert(exportee) is None
    assert core.rappel_ouvert(hors_bordereau) is not None


def test_trame_autre_document_attend_une_fiche_technique(lot):
    trame = core.get_trame_by_nom(core.TRAME_AUTRE)
    assert trame["docs"] == ["Fiche technique"]
