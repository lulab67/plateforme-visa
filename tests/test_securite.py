# Audit de sécurité (itération 1f) : blocage des connexions au portail côté
# serveur, en-têtes des brouillons de mail, fichiers interdits (ZIP compris),
# textes jamais transformés en formules dans les exports Excel / CSV.

import io
import datetime as dt
import donnees
import zipfile
from openpyxl import load_workbook
import core


def _entreprise_avec_compte(lot):
    projet, l = lot
    assert core.set_compte_entreprise(l["entreprise_id"], "thermi-est", "mot-de-passe-1")[0]
    return l["entreprise_id"]


def _vieillir_les_echecs(minutes):
    for echec in donnees.tous("connexions_echouees"):
        date = dt.datetime.fromisoformat(echec["date"]) - dt.timedelta(minutes=minutes)
        donnees.changer("connexions_echouees", echec["id"], {"date": date.isoformat(timespec="seconds")})


def test_connexion_bloquee_cote_serveur_apres_5_echecs(lot):
    _entreprise_avec_compte(lot)
    for _ in range(core.MAX_ECHECS_CONNEXION):
        assert core.connexion_entreprise("thermi-est", "faux") is None
    # Bloqué : même le bon mot de passe est refusé, quelle que soit la session.
    assert core.minutes_de_blocage("Thermi-Est ") > 0
    assert core.connexion_entreprise("thermi-est", "mot-de-passe-1") is None
    # Passé le délai, la connexion redevient possible.
    _vieillir_les_echecs(core.DUREE_BLOCAGE_MINUTES + 1)
    assert core.minutes_de_blocage("thermi-est") == 0
    assert core.connexion_entreprise("thermi-est", "mot-de-passe-1") is not None


def test_connexion_reussie_efface_les_echecs(lot):
    _entreprise_avec_compte(lot)
    for _ in range(core.MAX_ECHECS_CONNEXION - 1):
        core.connexion_entreprise("thermi-est", "faux")
    assert core.connexion_entreprise("thermi-est", "mot-de-passe-1") is not None
    core.connexion_entreprise("thermi-est", "faux")
    assert core.minutes_de_blocage("thermi-est") == 0


def test_identifiant_inconnu_compte_aussi_comme_echec(base):
    for _ in range(core.MAX_ECHECS_CONNEXION):
        assert core.connexion_entreprise("personne", "x") is None
    assert core.minutes_de_blocage("personne") > 0


def test_mail_avec_retour_a_la_ligne_refuse(lot):
    projet, l = lot
    ok, message = core.add_contact(l["entreprise_id"], "Pirate", "a@b.fr\nBcc: espion@exemple.fr")
    assert not ok and "pas une adresse mail valide" in message
    # « $ » acceptait un retour à la ligne final : « \Z » non.
    assert core.FORME_EMAIL.match("a@b.fr\n") is None


def test_entetes_du_brouillon_sur_une_seule_ligne(lot):
    projet, l = lot
    l["contact_email"] = "t.bernard@example.com\r\nBcc: espion@exemple.fr"
    projet["nom"] = "École\nX-Autre: 1"
    contenu = core.build_eml(projet, l, []).decode("utf-8")
    entetes = contenu.split("\r\n\r\n", 1)[0].split("\r\n")
    assert [e.split(":", 1)[0] for e in entetes] == ["To", "Subject", "X-Unsent", "Content-Type"]


def _zip(*noms):
    tampon = io.BytesIO()
    with zipfile.ZipFile(tampon, "w") as archive:
        for nom in noms:
            archive.writestr(nom, b"contenu")
    return tampon.getvalue()


def test_fichiers_interdits_y_compris_dans_un_zip():
    assert "interdit" in core._verifier_fichier("outil.exe.", b"MZ")      # point final ignoré, comme Windows
    assert "interdit" in core._verifier_fichier("lien.LNK ", b"x")
    assert "interdit" in core._verifier_fichier("dossier.zip", _zip("plans/A.pdf", "setup.exe"))
    assert "pas un ZIP lisible" in core._verifier_fichier("dossier.zip", b"pas un zip")
    assert core._verifier_fichier("dossier.zip", _zip("plans/A.pdf", "notes.xlsx")) == ""
    assert core._verifier_fichier("FT.pdf", b"%PDF") == ""


def test_texte_saisi_jamais_formule_dans_le_bordereau(lot, gabarit):
    projet, l = lot
    l["contact_nom"] = "=HYPERLINK(\"http://exemple.fr\",\"clic\")"
    core.add_position("TEST-01", l["id"], "3.1", "=1+1", "PAC air/eau")
    positions = core.get_positions("TEST-01", l["id"])
    feuille = load_workbook(io.BytesIO(core.export_visa(projet, l, positions, gabarit)))["VISA MATERIEL"]
    assert feuille["B24"].value == "=1+1" and feuille["B24"].data_type == "s"
    assert feuille["E12"].data_type == "s"
    # La formule du gabarit (date d'édition) reste une formule.
    assert feuille["E15"].data_type == "f"


def test_export_csv_neutralise_les_formules():
    assert core.texte_sur_pour_tableur("=CMD()") == "'=CMD()"
    assert core.texte_sur_pour_tableur("@SUM(A1)") == "'@SUM(A1)"
    assert core.texte_sur_pour_tableur("Pompe") == "Pompe"
    assert core.texte_sur_pour_tableur(12) == 12
