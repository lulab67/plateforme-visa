# Messages clairs (ui/erreurs.py) : un conflit de version, un refus de Bifrost ou
# un enregistrement trop gros s'affichent en message, jamais en trace Python.


def _page(genre):
    import db_mongo
    import stockage
    from ui.erreurs import messages_clairs
    erreurs = {"conflit": db_mongo.ConflitDeVersion("conflit"),
               "nas": stockage.ErreurStockage("« a.pdf » n'a pas pu être rangé sur le serveur de fichiers."),
               "taille": ValueError("Modification trop grosse")}
    with messages_clairs():
        raise erreurs[genre]


def test_messages_clairs():
    from streamlit.testing.v1 import AppTest
    for genre, attendu in (("conflit", "Quelqu'un d'autre"), ("nas", "serveur de fichiers"),
                           ("taille", "Enregistrement refusé")):
        at = AppTest.from_function(_page, args=(genre,), default_timeout=30)
        at.run()
        assert not at.exception, genre
        messages = [m.value for m in at.warning] + [m.value for m in at.error]
        assert any(attendu in m for m in messages), (genre, messages)
