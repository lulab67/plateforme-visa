"""
Accès MongoDB d'une application Streamlit. Tout le paramétrage est dans les secrets,
rien dans le code, avec les mêmes noms dans toutes les apps du bureau :

    MONGO_URI = "mongodb+srv://<db_username>:<db_password>@cluster0.xxxxx.mongodb.net/"
    MONGO_USERNAME = "<compte de service>"
    MONGO_PASSWORD = "<mot de passe>"
    DB_NAME = "<base de l'app>"
    COLLECTION = "<collection principale>"
    # autres collections, appelées par leur clé : COLLECTION_USAGE = "usage"

MONGO_URI est l'adresse copiée depuis Atlas telle quelle : <db_username> et <db_password> y
sont remplacés ici par MONGO_USERNAME et MONGO_PASSWORD, échappés (un mot de passe avec @, :
ou / ne casse pas l'adresse).

Règle contre les écrasements entre deux utilisateurs : on ne lit jamais un document pour
le réécrire en entier. On passe par modifier(), qui ne touche que les champs donnés
($set, $push, $inc) et refuse la modification si quelqu'un d'autre a changé le document
entre-temps (champ « version »).

Règle de place : toutes les apps du bureau partagent les 512 Mo de l'offre gratuite. Mongo
ne garde que les données vivantes, en documents petits (16 Ko au plus, contrôlé ici).
L'ancien historique et les fiches closes partent en archive compressée sur le NAS
(archiver, archiver_historique), qui a la place. Détail : references/donnees.md.

Avec Synology, toujours déposer le fichier d'abord, puis enregistrer son chemin relatif ici.
"""

import gzip
from datetime import datetime, timedelta, timezone
from urllib.parse import quote_plus

import bson
import pandas as pd
import streamlit as st
from bson import json_util
from pymongo import MongoClient, ReturnDocument
from pymongoarrow.api import find_pandas_all

# Champs tenus par ce module, jamais modifiés à la main. L'auteur de la création n'est
# gardé que dans l'historique, pour ne pas répéter une adresse dans chaque fiche.
CHAMPS_GERES = {"_id", "version", "cree_le", "maj_le", "maj_par"}

TAILLE_MAX_DOC = 16 * 1024  # octets, une fiche plus grosse cache un fichier ou un texte
TAILLE_MAX_MODIF = 8 * 1024  # octets, pour un seul appel à modifier()


class ConflitDeVersion(Exception):
    """Le document a été modifié par quelqu'un d'autre depuis sa lecture."""


def construire_uri(modele, utilisateur, mot_de_passe):
    """Adresse de connexion : remplace <db_username> et <db_password> dans l'adresse
    copiée depuis Atlas, en les échappant."""
    if "<db_username>" not in modele or "<db_password>" not in modele:
        raise ValueError("MONGO_URI doit contenir <db_username> et <db_password>, comme "
                         "l'adresse copiée depuis Atlas, sans compte ni mot de passe réels")
    return (modele.replace("<db_username>", quote_plus(utilisateur))
                  .replace("<db_password>", quote_plus(mot_de_passe)))


@st.cache_resource(show_spinner=False)
def _client():
    # Un seul client pour toute l'appli : il gère lui-même son pool de connexions
    uri = construire_uri(st.secrets["MONGO_URI"], st.secrets["MONGO_USERNAME"],
                         st.secrets["MONGO_PASSWORD"])
    return MongoClient(uri, serverSelectionTimeoutMS=10_000, tz_aware=True)


def _base():
    return _client()[st.secrets["DB_NAME"]]


def collection(cle="COLLECTION"):
    """Collection dont le nom est dans st.secrets[cle]."""
    return _base()[st.secrets[cle]]


def _historique(cle):
    return _base()[f"{st.secrets[cle]}_historique"]


def maintenant():
    return datetime.now(timezone.utc)


def _taille(valeur):
    return len(bson.encode({"x": valeur}))


def _identifiant(valeur):
    """Refuse un identifiant qui serait un filtre déguisé ({"$ne": None} lirait tout)."""
    if isinstance(valeur, (dict, list, tuple, set)):
        raise ValueError("Identifiant refusé : une valeur simple est attendue")
    return valeur


def _sans_vide(champs):
    """Retire les champs vides : un champ absent ne coûte rien, un champ vide si."""
    return {k: v for k, v in champs.items()
            if v is not None and not (isinstance(v, (str, list, dict)) and len(v) == 0)}


# Lecture

def lire_df(filtre=None, cle="COLLECTION", tri=None, garder_id=False):
    """Documents de la collection en DataFrame (vide si aucun document).

    Le filtre est écrit dans le code. Une valeur tapée par l'utilisateur n'y entre que
    comme valeur simple (texte, nombre), jamais comme dictionnaire : {"statut": choix}.
    """
    df = find_pandas_all(collection(cle), filtre or {})
    if df.empty:
        return df
    if not garder_id:
        df = df.drop(columns=["_id"], errors="ignore")
    if tri and tri in df.columns:
        df = df.sort_values(by=tri, ascending=True)
    return df.reset_index(drop=True)


def lire(identifiant, cle="COLLECTION"):
    """Un document par son _id, ou None."""
    return collection(cle).find_one({"_id": _identifiant(identifiant)})


# Écriture

def inserer(document, utilisateur, cle="COLLECTION"):
    """Ajoute un document. Rend son _id. Les champs vides ne sont pas enregistrés."""
    interdits = CHAMPS_GERES & set(document) - {"_id"}
    if interdits:
        raise ValueError(f"Champs gérés par le module : {sorted(interdits)}")
    instant = maintenant()
    doc = {**_sans_vide(document), "version": 1, "cree_le": instant, "maj_le": instant,
           "maj_par": utilisateur}
    if _taille(doc) > TAILLE_MAX_DOC:
        raise ValueError(f"Fiche trop grosse ({_taille(doc)} octets, {TAILLE_MAX_DOC} au "
                         "plus) : mettre les textes longs et les fichiers sur le NAS")
    resultat = collection(cle).insert_one(doc)
    _historique(cle).insert_one({"doc": resultat.inserted_id, "le": instant,
                                 "par": utilisateur, "action": "creation"})
    return resultat.inserted_id


def modifier(identifiant, utilisateur, version_lue, set=None, push=None, inc=None,
             unset=None, cle="COLLECTION"):
    """Modifie seulement les champs donnés, si le document est encore à version_lue.

    Exemple : modifier(doc_id, utilisateur, doc["version"],
                       set={"statut": "relance"}, push={"relances": relance})
    unset : liste de champs à retirer (vider un champ en le retirant, plutôt qu'en le
    mettant à "" ou None, qui prennent de la place).

    Lève ConflitDeVersion si quelqu'un a modifié le document depuis sa lecture : il
    faut alors le relire et montrer la nouvelle version à l'utilisateur.
    Rend le document après modification.
    """
    _identifiant(identifiant)
    set, push, inc, unset = set or {}, push or {}, inc or {}, list(unset or [])
    if not (set or push or inc or unset):
        raise ValueError("Aucune modification demandée")
    for nom, champs in (("set", set), ("push", push), ("inc", inc), ("unset", unset)):
        interdits = CHAMPS_GERES & {c.split(".")[0] for c in champs}
        if interdits:
            raise ValueError(f"{nom} touche des champs gérés : {sorted(interdits)}")
    changement = _sans_vide({"set": set, "push": push, "inc": inc, "unset": unset})
    if _taille(changement) > TAILLE_MAX_MODIF:
        raise ValueError(f"Modification trop grosse ({_taille(changement)} octets) : "
                         "mettre les textes longs et les fichiers sur le NAS")

    instant = maintenant()
    operation = {
        "$set": {**set, "maj_le": instant, "maj_par": utilisateur},
        "$inc": {**inc, "version": 1},
    }
    if push:
        operation["$push"] = push
    if unset:
        operation["$unset"] = {c: "" for c in unset}

    apres = collection(cle).find_one_and_update(
        {"_id": identifiant, "version": version_lue},
        operation,
        return_document=ReturnDocument.AFTER,
    )
    if apres is None:
        if collection(cle).count_documents({"_id": identifiant}, limit=1) == 0:
            raise KeyError(f"Document introuvable : {identifiant!r}")
        raise ConflitDeVersion(
            "Ce document a été modifié par quelqu'un d'autre. Rechargez-le avant de "
            "recommencer."
        )
    if _taille(apres) > TAILLE_MAX_DOC:
        # La modification est passée : on ne la défait pas, mais on prévient
        st.warning("Cette fiche devient très grosse : vérifier qu'aucun texte long ni "
                   "fichier n'y est rangé.")
    _historique(cle).insert_one({"doc": identifiant, "le": instant, "par": utilisateur,
                                 "action": "modification", **changement})
    return apres


def compter_usage(evenement, utilisateur, cle="COLLECTION_USAGE"):
    """Compte un usage de l'app : un seul document par jour, événement et utilisateur,
    dont le compteur augmente. Jamais un document par clic."""
    jour = maintenant().strftime("%Y-%m-%d")
    collection(cle).update_one(
        {"_id": f"{jour}|{evenement}|{utilisateur}"},
        {"$inc": {"n": 1}, "$setOnInsert": {"jour": jour, "evenement": evenement,
                                             "par": utilisateur}},
        upsert=True,
    )


# Archives sur le NAS

def _vers_nas(documents, fs, dossier, nom):
    texte = "\n".join(json_util.dumps(d, json_options=json_util.RELAXED_JSON_OPTIONS)
                      for d in documents)
    return fs.deposer(dossier, nom, gzip.compress(texte.encode("utf-8")))


def archiver(filtre, fs, cle="COLLECTION", dossier=("archives",), nom=None):
    """Déplace sur le NAS les documents qui répondent au filtre (fiches closes, années
    passées), puis les retire de Mongo. fs : client de synology_client.

    L'archive est un fichier JSON compressé (une ligne par document), relisible avec
    lire_archive. Rien n'est retiré de Mongo si le dépôt sur le NAS échoue. Rend le
    chemin de l'archive, ou None s'il n'y avait rien à archiver.
    """
    documents = list(collection(cle).find(filtre))
    if not documents:
        return None
    nom = nom or f"{st.secrets[cle]}_{maintenant():%Y-%m-%d_%H%M%S}.jsonl.gz"
    chemin = _vers_nas(documents, fs, list(dossier), nom)
    collection(cle).delete_many({"_id": {"$in": [d["_id"] for d in documents]}})
    return chemin


def archiver_historique(fs, plus_vieux_que_jours=365, cle="COLLECTION",
                        dossier=("archives",)):
    """Déplace sur le NAS l'historique plus ancien que le nombre de jours donné."""
    limite = maintenant() - timedelta(days=plus_vieux_que_jours)
    documents = list(_historique(cle).find({"le": {"$lt": limite}}))
    if not documents:
        return None
    nom = f"{st.secrets[cle]}_historique_{maintenant():%Y-%m-%d_%H%M%S}.jsonl.gz"
    chemin = _vers_nas(documents, fs, list(dossier), nom)
    _historique(cle).delete_many({"_id": {"$in": [d["_id"] for d in documents]}})
    return chemin


def lire_archive(fs, chemin):
    """Documents d'une archive faite par archiver ou archiver_historique."""
    texte = gzip.decompress(fs.telecharger(chemin)).decode("utf-8")
    return [json_util.loads(ligne) for ligne in texte.splitlines() if ligne]


# Place occupée

def taille_base():
    """Place occupée par la base de l'app, en octets : données et index, non compressés.

    À afficher dans une page réservée à l'administrateur. Rend None si l'offre gratuite
    refuse la commande.
    """
    try:
        stats = _base().command("dbstats")
    except Exception:
        return None
    return {"donnees": int(stats.get("dataSize", 0)),
            "index": int(stats.get("indexSize", 0)),
            "documents": int(stats.get("objects", 0))}


# Reprise d'une base existante

def initialiser_versions(cle="COLLECTION"):
    """À lancer une fois sur une collection créée avant ce module.

    Donne version = 1 aux documents qui n'ont pas encore de champ « version », sans quoi
    modifier() les refuserait. Ne touche pas aux autres champs. Rend le nombre de documents
    mis à jour. Sans effet si on la relance.
    """
    resultat = collection(cle).update_many({"version": {"$exists": False}},
                                           {"$set": {"version": 1}})
    return resultat.modified_count


def convertir_dates(champs, cle="COLLECTION", format=None):
    """À lancer une fois sur une collection qui range ses dates en texte (« 2026-12-15T10:03 »).

    Remplace le texte par une vraie date, plus petite et triable. Les valeurs illisibles
    restent telles quelles. Rend le nombre de documents modifiés. Sans effet si on la relance.
    """
    modifies = 0
    for doc in collection(cle).find({"$or": [{c: {"$type": "string"}} for c in champs]},
                                    {c: 1 for c in champs}):
        dates = {}
        for c in champs:
            valeur = doc.get(c)
            if isinstance(valeur, str):
                date = pd.to_datetime(valeur, format=format, errors="coerce", utc=True)
                if not pd.isna(date):
                    dates[c] = date.to_pydatetime()
        if dates:
            collection(cle).update_one({"_id": doc["_id"]}, {"$set": dates})
            modifies += 1
    return modifies


# Fonctions de l'ancien module, gardées pour le code qui les appelle déjà

def fetch_df_from_monitor():
    return lire_df(cle="COLLECTION", tri="Date")


def monitor_usage(log_content):
    """Ancienne fonction : un document par usage, qui remplit la base au fil des années.
    À remplacer par compter_usage lors de la reprise de l'app."""
    collection("COLLECTION").insert_one({
        "Date": pd.Timestamp.now().isoformat(),
        "Log": log_content,
    })
