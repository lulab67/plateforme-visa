# Préparation commune des tests : chaque test travaille sur une base MongoDB
# neuve en mémoire (mongomock) et des fichiers gardés en mémoire.

import os
import pytest
import base_memoire
import core
import db_mongo
import donnees
import stockage

GABARIT = os.path.join(os.path.dirname(os.path.dirname(__file__)), "templates", "VISA_TYPE.xlsx")


@pytest.fixture
def base(tmp_path, monkeypatch):
    """Base vide initialisée (trames par défaut présentes)."""
    monkeypatch.chdir(tmp_path)
    stockage.vider_memoire()
    # Données MongoDB : base neuve en mémoire (remise en état après le test).
    monkeypatch.setattr(db_mongo, "collection", db_mongo.collection)
    monkeypatch.setattr(db_mongo, "_historique", db_mongo._historique)
    monkeypatch.setattr(donnees, "_db", None)
    base_memoire.brancher(base_memoire.nouvelle_base())
    core.init_db()
    return tmp_path


@pytest.fixture
def lot(base):
    """Un chef, un projet et un lot prêts à recevoir des positions.
    Renvoie (projet, lot) sous forme de dictionnaires."""
    chef = core.add_chef("Christian Mahler", "c.mahler@solares-bauen.fr", "03 88 00 00 01")
    ok, message = core.add_projet("TEST-01", "Construction d'une école", chef,
                                  "Eurométropole de Strasbourg", "1 parc de l'Étoile\n67076 Strasbourg Cedex")
    assert ok, message
    lot_id = core.add_lot("TEST-01", "05", "CHAUFFAGE VENTILATION", "Thermi Est",
                          "12 rue du Rhin\n67000 Strasbourg", "M.", "Thomas BERNARD",
                          "t.bernard@example.com", "06 12 34 56 78")
    return core.get_projet("TEST-01"), core.get_lot(lot_id)


@pytest.fixture
def gabarit():
    with open(GABARIT, "rb") as f:
        return f.read()
