# ============================================================================
#  donnees.py — ACCÈS AUX DONNÉES DANS MONGODB (production : MongoDB Atlas)
# ----------------------------------------------------------------------------
#  core.py range ses données ici, « table » par « table », comme avant avec
#  SQLite. Chaque fiche est un document de la collection principale (secret
#  COLLECTION) avec :
#    - _id : un numéro entier unique (donné par le document « compteur ») ;
#    - t   : le nom de la table (« chefs », « teams »…) ;
#    - les champs de la fiche ; un champ vide n'est pas enregistré.
#  core.py reçoit des dictionnaires avec toutes les colonnes de la table (une
#  colonne absente vaut sa valeur par défaut, souvent None) et « id » = _id.
#
#  Les écritures passent par db_mongo.py (copié du skill outils-streamlit) :
#  inserer() et modifier(), qui tiennent l'historique « qui a fait quoi ».
#  Ce module n'importe pas Streamlit : l'appli lui donne db_mongo au
#  démarrage (brancher). Tests et démos : une base en mémoire (mongomock).
#
#  Une valeur tapée par l'utilisateur n'entre dans un filtre que comme valeur
#  simple (texte, nombre) ; « parmi une liste » s'écrit Dans([...]) dans le code.
# ============================================================================

import threading

from pymongo import ReturnDocument

CLE = "COLLECTION"          # clé des secrets qui donne le nom de la collection
ID_COMPTEUR = "compteur"    # document qui donne le prochain numéro de fiche
CHAMPS_TECHNIQUES = ("_id", "t", "version", "cree_le", "maj_le", "maj_par")

# Colonnes de chaque table, avec leur valeur par défaut quand le champ est
# absent : "" pour un texte (un texte vide n'est pas enregistré), None pour un
# numéro. Une colonne inconnue est refusée (faute de frappe).
TABLES = {
    "chefs": {"code": "", "nom": "", "email": "", "telephone": "", "team_id": None},
    "teams": {"nom": ""},
    # docs, controles ([{n}]) et keywords : de vraies listes.
    "trames": {"nom": "", "docs": [], "controles": [], "keywords": []},
    # Mémoire des validations de trame (les 500 dernières seulement).
    "assoc": {"des": "", "trame": "", "date": ""},
    # Portail : fiche entreprise (compte : identifiant + mot de passe haché bcrypt).
    "entreprises": {"nom": "", "adresse": "", "identifiant": "", "mdp_hache": "", "actif": 1},
    "contacts_entreprise": {"entreprise_id": None, "civ": "", "nom": "", "email": "",
                            "telephone": "", "actif": 1},
    # Projet (repéré par son code) ; date_archive = date du passage en « archivé »
    # (le projet part en archive sur Bifrost deux ans après).
    "projets": {"code": "", "nom": "", "chef": "", "moa": "", "operation": "", "adresse": "",
                "archive": 0, "date_archive": "",
                # Contenu parti sur Bifrost (chemin de l'archive) : voir core.archiver_projet.
                "archive_bifrost": ""},
    # Lot : titulaire et chargé d'affaires recopiés (bordereau, relances).
    "lots": {"projet": "", "lot": "", "lot_numero": "", "lot_denomination": "",
             "entreprise": "", "entreprise_id": None, "contact_id": None, "contact_civ": "",
             "contact_nom": "", "contact_email": "", "contact_tel": "", "contact_adr": "",
             "visa_no": "", "indice": "", "freq_jours": 14, "delai_visa_sb": 10},
    # Position (attendus = [{n, s, d}], controles = [{n, v, so, c}]) ; archive=1 :
    # copie « Anciens visas » (visa_bordereau_id = son bordereau, origine_id = position).
    "positions": {"projet": "", "lot_id": None, "ordre": 999, "pos": "", "des": "", "ptype": "",
                  "famille": "", "marque": "", "typeprop": "", "avis": "", "relance": 0,
                  "datevisa": "", "intitule": "", "rem": "", "attendus": [], "export": 1,
                  "archive": 0, "rem_histo": "", "controles": [], "marque_moe": "",
                  "type_moe": "", "mt_verrou": 0, "visa_bordereau_id": None, "origine_id": None},
    # Document d'une position : contenu_id = référence stockage.py (chemin sur Bifrost) ;
    # indice = n° de version du fichier ("version" est réservé par db_mongo).
    "fichiers": {"position_id": None, "attendu": "", "nom": "", "chemin": "", "indice": 1,
                 "courant": 1, "date_upload": "", "taille": 0, "contenu_id": None},
    "rappels_sb": {"projet": "", "lot_id": None, "position_id": None, "date_depot": "",
                   "echeance": "", "fichiers": [], "cloture": 0, "date_cloture": ""},
    "relances": {"projet": "", "lot_id": None, "date": "", "niveau": 0, "nb_positions": 0,
                 "positions": []},
    # Bordereau émis : sa photo complète (projet, lot, signataire, positions) est un
    # fichier JSON sur Bifrost (photo = référence stockage.py).
    "bordereaux": {"projet": "", "lot_id": None, "numero": 1, "date": "", "photo": None,
                   "nb_positions": 0},
    # Un visa émis = une position dans un bordereau (avis, observations, produit) :
    # sert au n° de visa, à l'état miroir, à « Déjà visé ailleurs » ; reste dans
    # Mongo quand le projet part en archive.
    "visas": {"bordereau_id": None, "projet": "", "lot_id": None, "position_id": None,
              "pos": "", "avis": "", "rem": "", "marque": "", "typeprop": ""},
    # Portail : un envoi, ses lignes (une par position) et leurs fichiers.
    "depots": {"entreprise_id": None, "projet": "", "lot_id": None, "contact_id": None,
               "contact_nom": "", "contact_email": "", "date_envoi": ""},
    "depot_lignes": {"depot_id": None, "position_id": None, "pieces": [], "commentaire": "",
                     "statut": "transmis", "date_traitement": "", "traite_par": "",
                     "motif_refus": "", "libre_type": "", "libre_pos": "", "libre_des": ""},
    "depot_fichiers": {"depot_ligne_id": None, "nom": "", "taille": 0, "contenu_id": None,
                       "extrait": "", "commun": 0},
    # Échecs de connexion au portail (blocage) : gardés un jour au plus.
    "connexions_echouees": {"identifiant": "", "date": ""},
}

_db = None                       # module db_mongo branché par l'appli (ou les tests)
_auteur = threading.local()      # adresse de l'utilisateur de l'exécution en cours


class Dans:
    """Filtre « la valeur est parmi cette liste », écrit dans le code :
    tous("chefs", {"code": Dans(["CM", "MD"])})."""

    def __init__(self, valeurs):
        self.valeurs = list(valeurs)


# ---------- Branchement ----------

def brancher(module_db):
    """Donne le module db_mongo à utiliser (appelé une fois par l'appli ou les tests)."""
    global _db
    _db = module_db


def debrancher():
    global _db
    _db = None


def branche():
    """Vrai si une base est branchée."""
    return _db is not None


def definir_auteur(adresse):
    """Auteur des modifications de l'exécution en cours (une par session Streamlit) :
    l'adresse Microsoft de l'utilisateur, ou « entreprise:<identifiant> » sur le portail."""
    _auteur.adresse = adresse


def auteur():
    return getattr(_auteur, "adresse", None) or "systeme"


def _base():
    if _db is None:
        raise RuntimeError("Base de données non branchée (donnees.brancher)")
    return _db


# ---------- Outils internes ----------

def _colonnes(table):
    if table not in TABLES:
        raise ValueError(f"Table inconnue : {table!r}")
    return TABLES[table]


def _vide(valeur):
    """Vrai pour une valeur qui ne s'enregistre pas (None, texte ou liste vide)."""
    if valeur is None:
        return True
    if isinstance(valeur, (str, list, dict)) and len(valeur) == 0:
        return True
    return False


def _filtre(table, filtre):
    """Filtre Mongo d'une table. Une valeur vide cherche un champ absent."""
    colonnes = _colonnes(table)
    requete = {"t": table}
    for champ, valeur in (filtre or {}).items():
        if champ != "id" and champ not in colonnes:
            raise ValueError(f"Colonne inconnue dans {table} : {champ!r}")
        nom = "_id" if champ == "id" else champ
        if isinstance(valeur, Dans):
            requete[nom] = {"$in": valeur.valeurs}
        elif isinstance(valeur, (dict, list, tuple, set)):
            raise ValueError("Filtre refusé : une valeur simple est attendue")
        elif _vide(valeur):
            requete[nom] = None          # absent (ou nul)
        else:
            requete[nom] = valeur
    return requete


def _fiche(table, document):
    """Document Mongo -> dictionnaire avec toutes les colonnes de la table."""
    fiche = {"id": document["_id"]}
    for colonne, defaut in _colonnes(table).items():
        if isinstance(defaut, list):
            defaut = []      # une liste neuve à chaque fois (jamais partagée)
        fiche[colonne] = document.get(colonne, defaut)
    return fiche


def _cle_de_tri(valeur):
    # Les valeurs absentes en premier, comme SQLite avec ORDER BY.
    return (valeur is not None, valeur if valeur is not None else 0)


def _numero():
    """Prochain numéro de fiche (compteur unique pour toutes les tables).
    Document technique : seul cas d'écriture hors de db_mongo.modifier."""
    compteur = _base().collection(CLE).find_one_and_update(
        {"_id": ID_COMPTEUR}, {"$inc": {"n": 1}}, upsert=True,
        return_document=ReturnDocument.AFTER)
    return compteur["n"]


# ---------- Lecture ----------

def tous(table, filtre=None, tri=None):
    """Fiches de la table qui répondent au filtre ({colonne: valeur}).
    tri : nom de colonne, ou tuple de colonnes (ordre croissant)."""
    resultat = []
    for document in _base().collection(CLE).find(_filtre(table, filtre)):
        resultat.append(_fiche(table, document))
    if tri:
        colonnes_tri = (tri,) if isinstance(tri, str) else tuple(tri)
        resultat.sort(key=lambda fiche: tuple(_cle_de_tri(fiche[c]) for c in colonnes_tri))
    return resultat


def un(table, identifiant):
    """Une fiche par son numéro, ou None."""
    if _vide(identifiant):
        return None
    document = _base().collection(CLE).find_one(_filtre(table, {"id": identifiant}))
    if document is None:
        return None
    return _fiche(table, document)


def premier(table, filtre, tri=None):
    """Première fiche qui répond au filtre, ou None."""
    fiches = tous(table, filtre, tri)
    if fiches:
        return fiches[0]
    return None


def compter(table, filtre=None):
    return _base().collection(CLE).count_documents(_filtre(table, filtre))


def existe(table, filtre):
    return _base().collection(CLE).count_documents(_filtre(table, filtre), limit=1) > 0


# ---------- Écriture ----------

def ajouter(table, champs):
    """Crée une fiche. Renvoie son numéro."""
    colonnes = _colonnes(table)
    document = {}
    for champ, valeur in champs.items():
        if champ not in colonnes:
            raise ValueError(f"Colonne inconnue dans {table} : {champ!r}")
        if not _vide(valeur):
            document[champ] = valeur
    numero = _numero()
    _base().inserer({"_id": numero, "t": table, **document}, auteur(), cle=CLE)
    return numero


def changer(table, identifiant, champs):
    """Modifie seulement les champs donnés qui changent (un champ vidé est retiré).
    Renvoie False si la fiche n'existe pas."""
    colonnes = _colonnes(table)
    document = _base().collection(CLE).find_one(_filtre(table, {"id": identifiant}))
    if document is None:
        return False
    a_mettre = {}
    a_retirer = []
    for champ, valeur in champs.items():
        if champ not in colonnes:
            raise ValueError(f"Colonne inconnue dans {table} : {champ!r}")
        if _vide(valeur):
            if champ in document:
                a_retirer.append(champ)
        elif document.get(champ) != valeur:
            a_mettre[champ] = valeur
    if a_mettre or a_retirer:
        _base().modifier(identifiant, auteur(), document["version"],
                         set=a_mettre, unset=a_retirer, cle=CLE)
    return True


def changer_tous(table, filtre, champs):
    """Même modification sur toutes les fiches qui répondent au filtre."""
    for fiche in tous(table, filtre):
        changer(table, fiche["id"], champs)


def supprimer(table, identifiant):
    """Supprime une fiche (notée dans l'historique)."""
    resultat = _base().collection(CLE).delete_one(_filtre(table, {"id": identifiant}))
    if resultat.deleted_count:
        _base()._historique(CLE).insert_one({"doc": identifiant, "le": _base().maintenant(),
                                             "par": auteur(), "action": "suppression"})


def supprimer_tous(table, filtre):
    for fiche in tous(table, filtre):
        supprimer(table, fiche["id"])


# ---------- Place occupée et archivage (page Administration) ----------

def taille():
    """Place occupée par la base : {donnees, index, documents} en octets, ou None
    si le serveur ne la donne pas (voir db_mongo.taille_base)."""
    return _base().taille_base()


def archiver_fiches(identifiants, fs, nom):
    """Déplace les fiches données dans une archive sur Bifrost (fichier JSON
    compressé, relisible avec db_mongo.lire_archive), puis les retire de la base.
    fs : client du NAS. Rien n'est retiré si le dépôt échoue.
    Renvoie le chemin de l'archive (None s'il n'y avait rien)."""
    identifiants = [int(identifiant) for identifiant in identifiants]
    if not identifiants:
        return None
    return _base().archiver({"_id": {"$in": identifiants}}, fs, cle=CLE, nom=nom)


def archiver_historique(fs, plus_vieux_que_jours):
    """Déplace sur Bifrost l'historique des modifications plus ancien que le
    nombre de jours donné. Renvoie le chemin de l'archive (None s'il n'y avait rien)."""
    return _base().archiver_historique(fs, plus_vieux_que_jours, cle=CLE)
