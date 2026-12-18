# Trames lues dans un tableau Excel (colonnes A-D) : tableau livré, import,
# remplacement de toutes les trames.
import io
from openpyxl import Workbook
import core


def _tableau(lignes):
    """Contenu d'un classeur : onglet « Trames », une ligne d'en-tête puis les lignes données."""
    classeur = Workbook()
    onglet = classeur.active
    onglet.title = "Trames"
    onglet.append(["Nom de la trame", "Documents attendus", "Points de contrôle", "Mots-clés", "Famille (aide)"])
    for ligne in lignes:
        onglet.append(ligne)
    sortie = io.BytesIO()
    classeur.save(sortie)
    return sortie.getvalue()


def test_tableau_livre():
    trames = core.trames_par_defaut()
    assert len(trames) == 181
    assert trames[0]["nom"] == "Chaudière gaz à condensation"
    assert trames[0]["docs"] == ["Fiche technique"]
    assert "chaudière gaz" in trames[0]["kw"]
    noms = [t["nom"] for t in trames]
    assert "Hotte d'extraction" in noms   # espace final retiré
    froid = trames[noms.index("Production de froid")]
    assert froid["docs"] == ["Fiche technique"]   # ligne vide de la cellule ignorée


def test_lecture_colonnes_a_d():
    contenu = _tableau([
        ["Pompe  ", "Fiche technique\nNote de calcul \n", "Débit\nHMT", "pompe\ncirculateur", "Hydraulique"],
        [None, "Fiche technique", "", "", ""],                 # sans nom : ignorée
        ["Pompe", "Autre", "", "", ""],                        # nom déjà lu : ignorée
        ["Vanne", None, None, None, None],
    ])
    trames = core.lire_trames_excel(contenu)
    assert trames == [
        {"nom": "Pompe", "docs": ["Fiche technique", "Note de calcul"], "ctrl": ["Débit", "HMT"],
         "kw": ["pompe", "circulateur"]},
        {"nom": "Vanne", "docs": [], "ctrl": [], "kw": []},
    ]


def test_remplacer_toutes_les_trames(lot):
    projet, l = lot
    position_id = core.add_position("TEST-01", l["id"], "3.1", "PAC", "PAC air/eau")
    core.record_assoc("Pompe à chaleur air/eau 80 kW", "PAC air/eau")
    avant = core.get_position(position_id)

    nombre = core.remplacer_trames(core.lire_trames_excel(_tableau([
        ["Pompe", "Fiche technique", "Débit", "pompe"],
        [core.TRAME_AUTRE, "Ne remplace pas la trame système", "", ""],
    ])))
    assert nombre == 1
    assert core.trame_names() == sorted([core.TRAME_A_DEFINIR, core.TRAME_AUTRE, "Pompe"])
    assert core.get_trame_by_nom(core.TRAME_AUTRE)["docs"] == ["Fiche technique"]
    # La position garde ses listes et le nom de son ancienne trame.
    apres = core.get_position(position_id)
    assert apres["famille"] == "PAC air/eau" and apres["att"] == avant["att"] and apres["ctrl"] == avant["ctrl"]
    # L'historique ne propose plus une trame disparue.
    assert core.suggest_trame("Pompe à chaleur air/eau 80 kW") != "PAC air/eau"
    # Un tableau vide ne supprime rien.
    assert core.remplacer_trames([]) == 0
    assert "Pompe" in core.trame_names()
