# Délais de visa de Solares Bauen (Dashboard « Solares ») : du dépôt au visa,
# en jours ouvrés d'Alsace-Moselle.
import core


def _viser(rappel_id, date_visa):
    """Clôt un rappel à une date choisie (à l'écran : émission du bordereau)."""
    core.cloturer_rappel_sb(rappel_id, date_visa)


def test_delais_de_visa_en_jours_ouvres(lot):
    projet, l = lot
    rapide = core.add_position("TEST-01", l["id"], "3.1", "PAC", "PAC air/eau")
    lente = core.add_position("TEST-01", l["id"], "3.2", "Ballon ECS", "Autre document")
    en_attente = core.add_position("TEST-01", l["id"], "3.3", "Vase", "Autre document")
    # Dépôts du lundi 5/10/2026 : échéance à 10 jours ouvrés = lundi 19/10.
    _viser(core.ouvrir_rappel_sb("TEST-01", l, rapide, ["a.pdf"], "2026-10-05"), "2026-10-09")
    _viser(core.ouvrir_rappel_sb("TEST-01", l, lente, ["b.pdf"], "2026-10-05"), "2026-10-26")
    core.ouvrir_rappel_sb("TEST-01", l, en_attente, ["c.pdf"], "2026-10-05")   # pas encore visé : ignoré

    delais = core.delais_de_visa()
    assert [d["delai"] for d in delais] == [4, 15]
    assert [d["dans_le_delai"] for d in delais] == [True, False]
    assert delais[0]["chef_nom"] == "Christian Mahler" and delais[0]["mois"] == "2026-10"

    stats = core.statistiques_delais(delais)
    assert stats["nb"] == 2 and stats["moyenne"] == 9.5 and stats["mediane"] == 9.5
    assert stats["pct_dans_delai"] == 50 and stats["nb_retard"] == 1


def test_statistiques_sans_visa():
    stats = core.statistiques_delais([])
    assert stats["nb"] == 0 and stats["moyenne"] is None and stats["pct_dans_delai"] is None


def test_mediane_impaire():
    delais = [{"delai": d, "dans_le_delai": True} for d in (8, 1, 3)]
    assert core.statistiques_delais(delais)["mediane"] == 3
