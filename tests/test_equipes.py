# Équipes : création, renommage, rattachement des chefs, projets d'une équipe.

import core


def test_creer_et_renommer_une_equipe(base):
    ok, equipe_id = core.add_team("  Équipe Nord ")
    assert ok
    assert core.add_team("Équipe Nord") == (False, "L'équipe « Équipe Nord » existe déjà.")
    assert core.add_team("")[0] is False
    ok, autre_id = core.add_team("Équipe Sud")
    assert core.rename_team(autre_id, "Équipe Nord")[0] is False
    assert core.rename_team(autre_id, "Équipe Est") == (True, "")
    assert [e["nom"] for e in core.get_teams()] == ["Équipe Est", "Équipe Nord"]


def test_chefs_et_projets_d_une_equipe(base):
    ok, equipe_id = core.add_team("Équipe Nord")
    marie = core.add_chef("Marie Dupont")
    paul = core.add_chef("Paul Martin")
    core.add_chef("Julie Klein")
    core.set_chef_team(marie, equipe_id)
    core.set_chef_team(paul, equipe_id)
    core.add_projet("P1", "Projet de Marie", marie, "MOA", "Adresse")
    core.add_projet("P2", "Projet de Paul", paul, "MOA", "Adresse")
    core.add_projet("P3", "Projet de Julie", "JK", "MOA", "Adresse")
    assert core.get_teams()[0]["chefs"] == [marie, paul]
    assert core.get_chef(marie)["team_id"] == equipe_id
    assert [p["code"] for p in core.get_projets_team(equipe_id)] == ["P1", "P2"]
    core.set_projet_archive("P2", 1)
    assert [p["code"] for p in core.get_projets_team(equipe_id)] == ["P1"]


def test_supprimer_une_equipe_garde_les_chefs(base):
    ok, equipe_id = core.add_team("Équipe Nord")
    marie = core.add_chef("Marie Dupont")
    core.set_chef_team(marie, equipe_id)
    core.delete_team(equipe_id)
    assert core.get_teams() == []
    assert core.get_chef(marie)["team_id"] is None
