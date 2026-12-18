# Imports / exports Excel, conversion PDF et fichiers déposés.

import io
import pytest
from openpyxl import Workbook, load_workbook
import core


# Trame de matériel à 5 pièces attendues : la hauteur des lignes du bordereau
# (et donc la mise en page testée) ne dépend pas des trames livrées.
TRAME_CINQ_PIECES = "Matériel à 5 pièces"


def _trame_cinq_pieces():
    if core.get_trame_by_nom(TRAME_CINQ_PIECES) is None:
        trame = core.get_trame_by_nom(core.add_trame(TRAME_CINQ_PIECES))
        core.save_trame(trame["id"], TRAME_CINQ_PIECES,
                        ["Fiche technique réf. exacte", "Courbe + point de fonctionnement",
                         "NdC pertes de charge", "Schéma frigorifique/hydraulique",
                         "Connectivité Modbus/BACnet"], [], [])
    return TRAME_CINQ_PIECES


def _ajouter(lot_id, nb_materiel, nb_plans):
    for rang in range(nb_materiel):
        core.add_position("TEST-01", lot_id, f"3.{rang + 1}", f"Matériel {rang + 1}", _trame_cinq_pieces())
    for rang in range(nb_plans):
        core.add_position("TEST-01", lot_id, "", f"Plan {rang + 1}", core.TRAME_AUTRE)
    return core.get_positions("TEST-01", lot_id)


def test_import_dpgf_filtre_les_titres(base):
    classeur = Workbook()
    feuille = classeur.active
    feuille.append(["Réf.", "Désignation", "Marque soum.", "Type soum.", "Marque MOE", "Type MOE"])
    feuille.append(["CHAPITRE", "Chauffage"])
    feuille.append(["3.1", "Production de chaleur"])
    feuille.append(["3.1.1", "PAC air/eau", "X", "Y", "Daikin", "EWYT-CZ"])
    feuille.append([None, "Texte libre"])
    tampon = io.BytesIO()
    classeur.save(tampon)
    assert core.import_dpgf(tampon.getvalue()) == [
        ("3.1", "Production de chaleur", "", ""),
        ("3.1.1", "PAC air/eau", "Daikin", "EWYT-CZ"),
    ]


def test_import_dpgf_ecarte_un_titre_numerote(base):
    # « CHAPITRE 3 » contient un chiffre mais n'est pas une numérotation :
    # il est écarté, et listé à part pour l'aperçu avant import.
    classeur = Workbook()
    classeur.active.append(["CHAPITRE 3", "Chauffage"])
    classeur.active.append(["3.1.2a", "Circulateur", None, None, "Grundfos", "Magna3"])
    classeur.active.append(["Lot 5", "Plomberie"])
    tampon = io.BytesIO()
    classeur.save(tampon)
    retenues, ecartees = core.lire_dpgf(tampon.getvalue())
    assert retenues == [("3.1.2a", "Circulateur", "Grundfos", "Magna3")]
    assert ecartees == [("CHAPITRE 3", "Chauffage"), ("Lot 5", "Plomberie")]
    assert core.import_dpgf(tampon.getvalue()) == retenues


def test_feuilles_dpgf_retire_les_sous_titres(base):
    lignes = [("3", "Chauffage", "", ""), ("3.1", "Production", "", ""),
              ("3.1.1", "PAC", "Daikin", ""), ("3.2", "Émission", "", ""), ("30", "Divers", "", "")]
    assert [l[0] for l in core.feuilles_dpgf(lignes)] == ["3.1.1", "3.2", "30"]


def test_bordereau_entete(lot, gabarit):
    projet, l = lot
    l["visa_no"], l["indice"] = "VISA N°03", "rev1"
    classeur = load_workbook(io.BytesIO(core.export_visa(projet, l, [], gabarit)))
    f = classeur["VISA MATERIEL"]
    # Votre interlocuteur : chef de projet du projet.
    assert f["A7"].value == "Christian Mahler - c.mahler@solares-bauen.fr"
    assert f["A8"].value == "Tél. 03 88 00 00 01"
    # Destinataire : entreprise titulaire, adresse sur 2 lignes, interlocuteur.
    assert (f["E7"].value, f["E8"].value, f["E9"].value) == ("Thermi Est", "12 rue du Rhin", "67000 Strasbourg")
    assert f["E12"].value == "M. Thomas BERNARD"
    # Maître d'ouvrage / opération.
    assert (f["A12"].value, f["A13"].value) == ("Eurométropole de Strasbourg", "Construction d'une école")
    assert (f["A14"].value, f["A15"].value) == ("1 parc de l'Étoile", "67076 Strasbourg Cedex")
    # Lot, n° de visa, indice.
    assert f["A18"].value == "Lot 05 - CHAUFFAGE VENTILATION"
    assert f["A19"].value == "VISA N°03"
    assert f["A20"].value == "Indice de révision : rev1"
    # Aucun plan : l'onglet Plans est retiré (plus de page vide dans le PDF).
    assert classeur.sheetnames == ["VISA MATERIEL"]


def test_bordereau_onglets_retires_et_entete_des_plans(lot, gabarit):
    projet, l = lot
    l["visa_no"] = "VISA N°02"
    # Que des plans : l'onglet matériel est retiré, l'en-tête des plans est en valeurs, en noir.
    classeur = load_workbook(io.BytesIO(core.export_visa(projet, l, _ajouter(l["id"], 0, 1), gabarit)))
    assert classeur.sheetnames == ["VISA PLANS - NDC"]
    plans = classeur["VISA PLANS - NDC"]
    assert plans["A7"].value == "Christian Mahler - c.mahler@solares-bauen.fr"
    assert plans["I7"].value == "Thermi Est" and plans["I12"].value == "M. Thomas BERNARD"
    assert plans["A18"].value == "Lot 05 - CHAUFFAGE VENTILATION" and plans["A19"].value == "VISA N°02"
    assert plans["A7"].font.color.rgb.endswith("1E1E1E")   # gris foncé, plus de rouge
    # Les deux : les deux onglets restent.
    classeur = load_workbook(io.BytesIO(core.export_visa(projet, l, _ajouter(l["id"], 1, 1), gabarit)))
    assert classeur.sheetnames == ["VISA MATERIEL", "VISA PLANS - NDC"]


def test_bordereau_mise_en_page(lot, gabarit):
    projet, l = lot
    positions = _ajouter(l["id"], 10, 0)  # 3 lignes de plus que le gabarit
    feuille = load_workbook(io.BytesIO(core.export_visa(projet, l, positions, gabarit)))["VISA MATERIEL"]
    # Couleurs des avis sur toutes les lignes, pas seulement les 7 du gabarit.
    assert [str(m.sqref) for m in feuille.conditional_formatting] == ["F24:F33"]
    # Zone d'impression descendue avec la légende ; la légende (ligne 36) n'est
    # jamais coupée : ici elle ne tient plus sur la page, un saut la précède.
    assert feuille.print_area.endswith("$A$1:$I$45")
    assert feuille["A36"].value.startswith("*L")
    assert [saut.id for saut in feuille.row_breaks.brk] == [35]
    # Marge haute et titres du tableau répétés sur chaque page.
    assert feuille.page_margins.top == core.MARGE_HAUTE_BORDEREAU
    assert feuille.print_title_rows == "$22:$23"
    # Pied de page sur une ligne (le retour à la ligne sortait en « _x000a_ »).
    assert "\n" not in feuille.oddFooter.left.text and "&F" in feuille.oddFooter.left.text


def test_bordereau_routage_des_positions(lot, gabarit):
    projet, l = lot
    positions = _ajouter(l["id"], 2, 1)
    positions[0]["avis"], positions[0]["marque"], positions[0]["datevisa"] = "VSO", "Daikin", "2026-10-01"
    classeur = load_workbook(io.BytesIO(core.export_visa(projet, l, positions, gabarit)))
    materiel = classeur["VISA MATERIEL"]
    assert [materiel.cell(24, c).value for c in (1, 2, 4, 6)] == ["3.1", "Matériel 1", "Daikin", "VSO"]
    assert materiel.cell(24, 9).value.date().isoformat() == "2026-10-01"
    assert materiel.cell(25, 1).value == "3.2"
    assert materiel.cell(26, 1).value is None  # ligne du gabarit vidée
    plans = classeur["VISA PLANS - NDC"]
    assert plans.cell(23, 1).value == "Plan 1"
    assert plans.cell(23, 10).value == "MQ"


def test_bordereau_seulement_les_positions_cochees(lot, gabarit):
    projet, l = lot
    positions = _ajouter(l["id"], 2, 0)
    positions[0]["export"] = 0
    classeur = load_workbook(io.BytesIO(core.export_visa(projet, l, positions, gabarit)))
    assert classeur["VISA MATERIEL"].cell(24, 1).value == "3.2"


def test_bordereau_insere_des_lignes_au_dela_du_gabarit(lot, gabarit):
    projet, l = lot
    lignes_gabarit = load_workbook(io.BytesIO(gabarit))["VISA MATERIEL"].max_row
    positions = _ajouter(l["id"], 10, 0)  # le gabarit n'a que 7 lignes de données
    feuille = load_workbook(io.BytesIO(core.export_visa(projet, l, positions, gabarit)))["VISA MATERIEL"]
    assert [feuille.cell(24 + rang, 1).value for rang in range(10)] == [f"3.{n}" for n in range(1, 11)]
    assert feuille.max_row == lignes_gabarit + 3
    # La 8e position (ligne 31) n'est plus avalée par la fusion « + TOUTE AUTRE FICHE »,
    # qui descend avec la légende, hauteurs comprises.
    fusions = {str(f) for f in feuille.merged_cells.ranges}
    assert "A31:I31" not in fusions and "A34:I34" in fusions and "B39:I39" in fusions
    assert feuille.cell(34, 1).value.startswith("+ TOUTE AUTRE FICHE")
    assert feuille.row_dimensions[39].height == 33.6   # ligne « VAO » de la légende


def test_bordereau_plans_lignes_ajoutees_avec_fusions(lot, gabarit):
    projet, l = lot
    positions = _ajouter(l["id"], 0, 10)  # le gabarit n'a que 8 lignes de plans
    feuille = load_workbook(io.BytesIO(core.export_visa(projet, l, positions, gabarit)))["VISA PLANS - NDC"]
    fusions = {str(f) for f in feuille.merged_cells.ranges}
    for ligne in (31, 32):
        assert {f"A{ligne}:C{ligne}", f"H{ligne}:I{ligne}", f"K{ligne}:M{ligne}"} <= fusions
    assert feuille["A32"].value == "Plan 10"
    assert feuille["A34"].value == "*Légende: " and "B37:N37" in fusions


def test_bordereau_colonnes_date_toujours_au_format_date(lot, gabarit):
    # Le gabarit mélange « Date » et « Standard » selon les lignes : l'export uniformise.
    projet, l = lot
    positions = _ajouter(l["id"], 7, 8)
    for p in positions:
        p["datevisa"] = "2026-10-20"
    classeur = load_workbook(io.BytesIO(core.export_visa(projet, l, positions, gabarit)))
    materiel = classeur["VISA MATERIEL"]
    for ligne in range(24, 31):
        assert materiel.cell(ligne, 3).number_format == core.FORMAT_DATE_EXCEL
        assert materiel.cell(ligne, 9).number_format == core.FORMAT_DATE_EXCEL
    plans = classeur["VISA PLANS - NDC"]
    for ligne in range(23, 31):
        for colonne in (6, 7, 14):
            assert plans.cell(ligne, colonne).number_format == core.FORMAT_DATE_EXCEL


def test_bordereau_hauteur_adaptee_au_texte(lot, gabarit):
    projet, l = lot
    positions = _ajouter(l["id"], 2, 1)
    positions[0]["rem"] = "\n".join(f"Observation n°{n} : à reprendre selon le CCTP." for n in range(1, 7))
    positions[1]["att"] = []   # position courte : aucune pièce attendue listée
    positions[2]["rem"] = "Remarque longue " * 30
    classeur = load_workbook(io.BytesIO(core.export_visa(projet, l, positions, gabarit)))
    materiel = classeur["VISA MATERIEL"]
    # 6 lignes de remarque -> au moins 6 lignes de texte ; une ligne courte garde 30,75.
    assert materiel.row_dimensions[24].height >= 6 * core.HAUTEUR_LIGNE_TEXTE
    assert materiel.row_dimensions[25].height == core.HAUTEUR_MINI_BORDEREAU
    assert materiel["H24"].alignment.wrap_text
    plans = classeur["VISA PLANS - NDC"]
    assert plans.row_dimensions[23].height > core.HAUTEUR_MINI_BORDEREAU


def test_pdf_sans_libreoffice(monkeypatch):
    monkeypatch.setattr(core, "chemin_libreoffice", lambda: None)
    pdf, message = core.convertir_en_pdf(b"xlsx")
    assert pdf is None and "LibreOffice" in message


@pytest.mark.skipif(core.chemin_libreoffice() is None, reason="LibreOffice non installé")
def test_pdf_avec_libreoffice(lot, gabarit):
    projet, l = lot
    pdf, message = core.convertir_en_pdf(core.export_visa(projet, l, _ajouter(l["id"], 2, 1), gabarit))
    assert message == "" and pdf.startswith(b"%PDF")


def test_export_statut_visas(lot):
    projet, l = lot
    positions = _ajouter(l["id"], 2, 1)
    positions[0]["avis"], positions[0]["datevisa"], positions[0]["rem"] = "VSO", "2026-10-01", "RAS"
    positions[1]["avis"] = "REF"
    core.save_fichier(projet, l, positions[1], "fiche.pdf", b"%PDF")
    feuille = load_workbook(io.BytesIO(core.export_statut_visas(projet, l, positions))).active
    assert feuille.title == "Statut des visas"
    assert feuille["A1"].value.startswith("STATUT DES VISAS — Construction d'une école — Lot 05")
    entetes = [feuille.cell(4, c).value for c in range(1, 11)]
    assert "Avis" in entetes and "À viser par SB avant le" in entetes
    assert not any("%" in (e or "") or "avancement" in (e or "").lower() for e in entetes)
    assert [feuille.cell(5, c).value for c in (1, 5, 9)] == ["3.1", "VSO", "RAS"]
    assert feuille.cell(5, 8).value.date().isoformat() == "2026-10-01"
    assert feuille.cell(6, 10).value is not None   # échéance du rappel SB
    assert feuille.cell(7, 1).value == "—"          # plan sans référence


def test_depot_pdf_stocke_en_base_et_versionne(lot, base):
    projet, l = lot
    position = _ajouter(l["id"], 1, 0)[0]
    premier = core.save_fichier(projet, l, position, "fiche.pdf", b"%PDF-1")
    second = core.save_fichier(projet, l, position, "fiche.pdf", b"%PDF-2")
    assert (premier["version"], second["version"]) == (1, 2)
    assert not (base / "fichiers").exists()  # plus rien sur le disque
    fichiers = core.get_fichiers(position["id"])
    assert [f["courant"] for f in fichiers] == [1, 0]
    assert core.read_fichier(fichiers[0]) == b"%PDF-2"
    assert core.read_fichier(fichiers[1]) == b"%PDF-1"
    core.delete_fichier(fichiers[0]["id"])
    assert len(core.get_fichiers(position["id"])) == 1




def test_bordereau_habille_sans_toucher_la_structure(lot, gabarit):
    projet, l = lot
    positions = _ajouter(l["id"], 2, 0)
    positions[0]["avis"] = "REF"
    modele = load_workbook(io.BytesIO(gabarit))["VISA MATERIEL"]
    feuille = load_workbook(io.BytesIO(core.export_visa(projet, l, positions, gabarit)))["VISA MATERIEL"]
    # Structure du gabarit intacte : mêmes fusions, mêmes textes fixes.
    assert {str(f) for f in feuille.merged_cells.ranges} == {str(f) for f in modele.merged_cells.ranges}
    for coordonnee in ("A17", "A22", "B22", "F22", "A31", "B36", "A42"):
        assert feuille[coordonnee].value == modele[coordonnee].value
    # Habillage : bandeau rouge du titre, titres de colonnes anthracite, quadrillage masqué.
    assert feuille["A17"].fill.fgColor.rgb.endswith(core.ROUGE_SB)
    assert feuille["B22"].fill.fgColor.rgb.endswith(core.ANTHRACITE)
    assert feuille.sheet_view.showGridLines is False
    # Couleurs d'avis : une règle par avis sur la colonne F, celles de l'application.
    regles = [r for m in feuille.conditional_formatting for r in m.rules]
    assert len(regles) == len(core.AVIS)
    assert any(r.formula == ['TRIM(F24)="REF"'] and r.dxf.fill.fgColor.rgb.endswith(core.AVIS_FILL["REF"])
               for r in regles)
    # Lignes du gabarit non utilisées : vides et masquées.
    assert feuille["A26"].value is None and feuille.row_dimensions[26].hidden
    assert not feuille.row_dimensions[25].hidden
