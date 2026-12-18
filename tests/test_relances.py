# Relances titulaire : état « à faire / prochaine », journal, mail .eml groupé.

import datetime as dt
import email
import core


def _positions(lot_id, avis_liste):
    for rang, avis in enumerate(avis_liste):
        core.add_position("TEST-01", lot_id, f"3.{rang}", f"Position {avis}", "PAC air/eau")
    positions = core.get_positions("TEST-01", lot_id)
    for p, avis in zip(positions, avis_liste):
        p["avis"] = avis
        core.save_position(p)
    return core.get_positions("TEST-01", lot_id)


def _dater_derniere_relance(lot_id, il_y_a):
    core.update_last_relance_date(lot_id, (dt.date.today() - dt.timedelta(days=il_y_a)).isoformat())


def test_rien_a_relancer(lot):
    projet, l = lot
    positions = _positions(l["id"], ["VSO", "VAO", "SO"])
    assert core.relance_status("TEST-01", l, positions) == (False, None, None, 0)


def test_jamais_relance_donc_a_faire(lot):
    projet, l = lot
    positions = _positions(l["id"], ["VSO", "MQ", "REF"])
    assert core.relance_status("TEST-01", l, positions) == (True, None, None, 2)
    assert [p["avis"] for p in core.positions_a_relancer(positions)] == ["MQ", "REF"]


def test_relance_due_apres_la_frequence(lot):
    projet, l = lot
    positions = _positions(l["id"], ["VAOB"])
    core.log_relance("TEST-01", l["id"], 1, ["3.0"])
    _dater_derniere_relance(l["id"], 20)
    a_faire, derniere, prochaine, nb = core.relance_status("TEST-01", l, positions)
    assert a_faire and nb == 1
    assert prochaine == (dt.date.fromisoformat(derniere) + dt.timedelta(days=14)).isoformat()


def test_relance_pas_encore_due(lot):
    projet, l = lot
    positions = _positions(l["id"], ["MQ"])
    core.log_relance("TEST-01", l["id"], 1, ["3.0"])
    _dater_derniere_relance(l["id"], 5)
    assert core.relance_status("TEST-01", l, positions)[0] is False


def test_frequence_du_lot_respectee(lot):
    projet, l = lot
    positions = _positions(l["id"], ["MQ"])
    core.log_relance("TEST-01", l["id"], 1, ["3.0"])
    _dater_derniere_relance(l["id"], 5)
    l["freq_jours"] = 3
    core.save_lot(l)
    assert core.relance_status("TEST-01", core.get_lot(l["id"]), positions)[0] is True


def test_journal_le_plus_recent_en_premier(lot):
    projet, l = lot
    core.log_relance("TEST-01", l["id"], 1, ["a"])
    _dater_derniere_relance(l["id"], 30)
    core.log_relance("TEST-01", l["id"], 1, ["a", "b"])
    journal = core.get_relances("TEST-01", l["id"])
    assert [r["nb_positions"] for r in journal] == [2, 1]


def test_mail_de_relance_groupe_par_avis(lot):
    projet, l = lot
    positions = _positions(l["id"], ["MQ", "VAOB", "REF", "VSO"])
    positions[1]["rem"] = "Débit insuffisant"
    positions[3]["relance"] = 0
    contenu = core.build_eml(projet, l, positions).decode("utf-8")
    message = email.message_from_string(contenu)
    assert message["To"] == "t.bernard@example.com"
    assert message["X-Unsent"] == "1"
    assert "Lot 05 - CHAUFFAGE VENTILATION" in message["Subject"]
    corps = message.get_payload()
    assert corps.startswith(
        "Bonjour M. BERNARD,\n\nDans le cadre du suivi des visas du Lot 05 - CHAUFFAGE VENTILATION "
        "de l'opération Construction d'une école, nous attirons votre attention sur les positions suivantes :")
    assert "1. PIÈCES MANQUANTES À FOURNIR (avis MQ)" in corps
    assert "3.0 — Position MQ : Fiche technique" in corps
    assert "3.1 — Position VAOB : Débit insuffisant" in corps
    assert "3.2 — Position REF : document refusé" in corps
    assert "Position VSO" not in corps
    # Ni formule de politesse ni signature : Outlook ajoute celle de l'utilisateur.
    assert corps.rstrip().endswith("Nous vous remercions de nous transmettre ces éléments dans les meilleurs délais.")
    assert "salutations" not in corps and "Christian Mahler" not in corps


def test_mail_sans_section_vide(lot):
    projet, l = lot
    positions = _positions(l["id"], ["MQ"])
    corps = core.build_eml(projet, l, positions).decode("utf-8")
    assert "VAOB" not in corps.split("\r\n\r\n", 1)[1]


def test_relance_dashboard_toutes_les_positions_a_relancer(lot):
    projet, l = lot
    positions = _positions(l["id"], ["MQ", "VSO", "REF"])
    # La case « Relance » enregistrée est ignorée par le bouton du Dashboard.
    positions[0]["relance"] = 0
    positions[1]["relance"] = 1
    copies = core.copies_pour_relance(positions)
    assert [c["relance"] for c in copies] == [1, 0, 1]
    assert positions[0]["relance"] == 0
    corps = email.message_from_bytes(core.build_eml(projet, l, copies)).get_payload(decode=True).decode("utf-8")
    assert "Position MQ" in corps and "Position REF" in corps
    assert "Position VSO" not in corps


def test_relance_mq_ignore_les_pieces_a_verifier(lot):
    projet, l = lot
    positions = _positions(l["id"], ["MQ"])
    positions[0]["att"] = [{"n": "Fiche technique", "s": core.STATUT_A_VERIFIER, "d": ""},
                           {"n": "PV feu", "s": "Manquant", "d": ""}]
    corps = email.message_from_bytes(core.build_eml(projet, l, positions)).get_payload(decode=True).decode("utf-8")
    assert "PV feu" in corps and "Fiche technique" not in corps
