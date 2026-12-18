# ============================================================================
#  stockage.py — STOCKAGE DU CONTENU DES FICHIERS (PDF, ZIP, plans déposés)
# ----------------------------------------------------------------------------
#  Couche unique qui sait où vit le contenu binaire d'un fichier.
#  - Production : sur Bifrost, le NAS Synology du bureau, dans le dossier de
#    l'appli (BDD/<COLLECTION>), par synology_client.py (copié du skill
#    outils-streamlit). L'appli l'active au démarrage avec utiliser_nas().
#  - Essais en local avant Bifrost : dans un dossier du poste (secret
#    DOSSIER_FICHIERS_LOCAL), par la classe DossierLocal ci-dessous, qui imite
#    le client du NAS (mêmes méthodes deposer / telecharger).
#  - Démos en ligne et tests : en mémoire (perdu quand l'appli s'arrête,
#    comme la base de démo).
#
#  Le reste du code ne manipule qu'une "référence" renvoyée par enregistrer()
#  et relue par lire() :
#    - un nombre entier = contenu gardé en mémoire (démos, tests) ;
#    - un texte = chemin du fichier sur le NAS, relatif au dossier de l'appli
#      (ex. "2026008_GS_KUNHEIM/documents/3f9c0a1e7b2d4c58.pdf").
#
#  Ce module n'importe pas Streamlit : le client du NAS est fourni par l'appli.
#  Règle du NAS : déposer le fichier d'abord, puis enregistrer sa référence en
#  base. Si la base échoue ensuite, il reste un fichier orphelin sans effet.
# ============================================================================

import logging
import os
import re
import uuid

journal = logging.getLogger(__name__)

# Client du NAS (SynologyFileStation) ; None = contenu gardé en mémoire.
_nas = None
# Types et taille acceptés par le NAS (synology_client.EXTENSIONS_PERMISES et
# TAILLE_MAX), donnés par l'appli avec le client ; None = pas de limite ici.
_extensions_nas = None
_taille_max_nas = None

# Caractères refusés dans un nom de dossier sur le NAS (comme Windows).
_CARACTERES_INTERDITS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')

# Contenus gardés en mémoire (démos et tests) : {numéro: octets}.
_memoire = {}


class ErreurStockage(Exception):
    """Le fichier n'a pas pu être rangé : message prêt à afficher à l'utilisateur."""


class DossierLocal:
    """Remplaçant provisoire du NAS pour les essais en local : range les fichiers
    dans un dossier du poste, avec les mêmes méthodes que le client Synology
    (deposer, telecharger). Les références restent des chemins texte relatifs,
    comme sur le NAS ; les noms ne sont pas chiffrés (dossier d'essai)."""

    def __init__(self, racine, extensions_permises=None, taille_max=None):
        self.racine = os.path.abspath(racine)
        self.extensions_permises = extensions_permises
        self.taille_max = taille_max

    def chemin_complet(self, chemin):
        """Chemin sur le disque d'une référence ; refuse de sortir de la racine."""
        complet = os.path.abspath(os.path.join(self.racine, str(chemin)))
        if os.path.commonpath([complet, self.racine]) != self.racine:
            raise ValueError(f"Chemin hors du dossier de l'appli : {chemin!r}")
        return complet

    def deposer(self, dossier, nom, contenu, ecraser=False):
        """Dépose un fichier dans un sous-dossier (créé s'il manque) et rend son
        chemin relatif (séparateur « / »). Ne remplace jamais un fichier sans ecraser=True."""
        extension = os.path.splitext(str(nom))[1].lower()
        if self.extensions_permises is not None and extension not in self.extensions_permises:
            raise ValueError(f"Type de fichier refusé : {nom!r}")
        if self.taille_max is not None and len(contenu) > self.taille_max:
            raise ValueError(f"Fichier trop gros ({len(contenu)} octets) : {nom!r}")
        parties = []
        for partie in dossier:
            parties.append(_dossier_propre(partie))
        relatif = "/".join(parties + [_dossier_propre(nom)])
        complet = self.chemin_complet(relatif)
        if os.path.exists(complet) and not ecraser:
            raise FileExistsError(f"Le fichier existe déjà : {relatif}")
        os.makedirs(os.path.dirname(complet), exist_ok=True)
        with open(complet, "wb") as fichier:
            fichier.write(bytes(contenu))
        return relatif

    def telecharger(self, chemin):
        """Contenu d'un fichier (octets)."""
        with open(self.chemin_complet(chemin), "rb") as fichier:
            return fichier.read()


def utiliser_nas(client, extensions_permises, taille_max):
    """Range désormais les nouveaux fichiers sur le NAS (appelé par l'appli au démarrage).
    - client : synology_client.client_synology() ;
    - extensions_permises : ensemble des extensions acceptées (« .pdf », « .zip »…) ;
    - taille_max : taille maximale d'un fichier, en octets."""
    global _nas, _extensions_nas, _taille_max_nas
    _nas = client
    _extensions_nas = set(extensions_permises)
    _taille_max_nas = taille_max


def utiliser_memoire():
    """Revient au rangement en mémoire (tests)."""
    global _nas, _extensions_nas, _taille_max_nas
    _nas = None
    _extensions_nas = None
    _taille_max_nas = None


def client_nas():
    """Client du NAS (pour les archives de la base), ou None hors production."""
    return _nas


def sur_nas():
    """Vrai si les nouveaux fichiers vont sur le NAS."""
    return _nas is not None


def extensions_acceptees():
    """Extensions acceptées par le stockage (« .pdf »…), ou None s'il n'y a pas de liste."""
    if _extensions_nas is None:
        return None
    return set(_extensions_nas)


def taille_maximale():
    """Taille maximale d'un fichier pour le stockage, en octets, ou None."""
    return _taille_max_nas


def _dossier_propre(partie):
    """Un nom de dossier sans caractère refusé par le NAS (ex. un code projet)."""
    propre = _CARACTERES_INTERDITS.sub("_", str(partie)).strip().strip(".").strip()
    if propre == "":
        propre = "sans_nom"
    return propre


def vider_memoire():
    """Oublie les contenus gardés en mémoire (tests)."""
    _memoire.clear()


def enregistrer(contenu, nom="fichier", dossier=()):
    """Enregistre le contenu (octets) et renvoie sa référence.
    - nom : nom d'origine du fichier ; seule son extension est gardée sur le NAS,
      le fichier y prend un nom unique (le vrai nom reste en base) ;
    - dossier : rangement sur le NAS, ex. (code du projet, "documents").
    Lève ErreurStockage si le NAS refuse le fichier."""
    if _nas is None:
        numero = len(_memoire) + 1
        _memoire[numero] = bytes(contenu)
        return numero
    extension = os.path.splitext(str(nom))[1].lower()
    nom_unique = uuid.uuid4().hex[:16] + extension
    parties = []
    for partie in dossier:
        parties.append(_dossier_propre(partie))
    try:
        return _nas.deposer(parties, nom_unique, contenu)
    except Exception:
        # Le détail (chemins, codes du NAS) va dans le journal de l'appli, pas à l'écran.
        journal.exception("Dépôt sur le NAS refusé : %s", nom)
        raise ErreurStockage(f"« {nom} » n'a pas pu être rangé sur le serveur de fichiers. "
                             "Réessayez ; si le problème continue, prévenez l'administrateur.")


def lire(reference):
    """Renvoie le contenu (octets) correspondant à la référence, ou None
    (référence vide, fichier absent, ou NAS injoignable : voir le journal)."""
    if reference is None or reference == "":
        return None
    if isinstance(reference, str):
        if _nas is None:
            journal.error("Fichier sur le NAS, mais le NAS n'est pas configuré : %s", reference)
            return None
        try:
            return _nas.telecharger(reference)
        except Exception:
            journal.exception("Lecture sur le NAS impossible : %s", reference)
            return None
    return _memoire.get(reference)
