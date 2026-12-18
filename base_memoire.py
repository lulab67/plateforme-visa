# ============================================================================
#  base_memoire.py — base MongoDB EN MÉMOIRE (mongomock) pour les démos en
#  ligne et les tests : mêmes règles que la production (db_mongo.inserer,
#  modifier, historique), mais rien n'est envoyé à MongoDB Atlas et tout
#  disparaît quand l'appli s'arrête.
# ============================================================================

import mongomock

import db_mongo
import donnees


def nouvelle_base():
    """Une base vide, en mémoire."""
    return mongomock.MongoClient()["visa"]


def brancher(base):
    """Fait travailler db_mongo et donnees sur cette base en mémoire.
    Les collections y portent le nom de leur clé (COLLECTION…), sans secrets."""
    db_mongo.collection = lambda cle="COLLECTION": base[cle]
    db_mongo._historique = lambda cle: base[f"{cle}_historique"]
    donnees.brancher(db_mongo)
