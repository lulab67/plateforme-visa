"""
Client de l'API File Station de Synology, limité au dossier d'une seule application.

Toutes les opérations se font sous une racine fixée dans les secrets, par exemple
/Sources/Bureautique-Logiciels/Outils_python/BDD/<application>. Les chemins donnés aux
méthodes sont relatifs à cette racine et vérifiés : impossible d'en sortir, même avec un
nom de fichier tapé ou envoyé par un utilisateur.

Le dossier d'une appli porte le nom de sa collection Mongo principale :
BDD/<COLLECTION>. Il est déduit des secrets, jamais écrit à la main.

Noms chiffrés : si [synology] cle_noms est rempli, chaque nom de dossier et de fichier sous
la racine est chiffré sur le NAS (AES-SIV, toujours le même résultat pour un même nom). Une
personne qui parcourt le NAS ne voit que des noms illisibles comme « k3x9...q2.pdf ». L'appli,
elle, ne manipule que les noms en clair : le chiffrement est fait ici, à l'aller et au retour.
L'extension reste lisible. Le contenu des fichiers n'est pas chiffré. Perdre la clé rend les
noms illisibles pour de bon (les chemins en clair restent dans Mongo).

Connexion avec un compte de service dédié, sans double authentification. La session est
ouverte une fois et partagée par tous les utilisateurs de l'appli (st.cache_resource), puis
rouverte d'elle-même si le NAS l'a fermée.

Secrets attendus (.streamlit/secrets.toml ou réglages de l'appli sur Streamlit Cloud) :

    [synology]
    host = "nas.exemple.fr"
    port = 443
    user = "<compte de service>"
    password = "<mot de passe>"
    cle_noms = "<clé de 64 octets en base64, propre à cette appli>"

    COLLECTION = "<collection principale Mongo>"   # donne aussi le nom du dossier sur le NAS

Clé : python -c "import base64, secrets; print(base64.b64encode(secrets.token_bytes(64)).decode())"

Avec MongoDB, toujours déposer le fichier d'abord, puis enregistrer son chemin relatif dans
la base. Si l'écriture dans Mongo échoue, il reste un fichier orphelin sans conséquence.
Dans l'autre ordre, la base pointerait sur un fichier absent.

Doc officielle : Synology_File_Station_API_Guide.pdf
"""

import base64
import binascii
import fnmatch
import json
import re
import threading
import time

import requests

try:
    from cryptography.exceptions import InvalidTag
    from cryptography.hazmat.primitives.ciphers.aead import AESSIV
except ImportError:  # seulement nécessaire avec cle_noms
    AESSIV = None

try:
    import streamlit as st
except ImportError:  # le client reste utilisable et testable sans Streamlit
    st = None


# Codes d'erreur de l'API (guide File Station, codes communs)
ERREURS_SESSION = {106, 107, 119}  # session expirée, interrompue, SID inconnu
ERREUR_EXISTE = 414  # le fichier existe déjà

# Dossier de toutes les bases. Un seul compte de service y a accès en lecture et écriture :
# la séparation entre applis repose donc sur ce code. La racine d'une appli doit être
# exactement BASE_BDD/<appli>, jamais BASE_BDD lui-même ni un dossier plus bas.
BASE_BDD = "/Sources/Bureautique-Logiciels/Outils_python/BDD"

# Types de fichiers acceptés au dépôt. Jamais d'exécutable, de script ni d'Office à macros :
# les collègues ouvriront ces fichiers depuis Bifrost.
EXTENSIONS_PERMISES = {
    ".pdf", ".docx", ".xlsx", ".pptx", ".csv", ".txt", ".json",
    ".png", ".jpg", ".jpeg", ".dwg", ".dxf", ".zip", ".gz",
}
TAILLE_MAX = 200 * 1024 * 1024  # 200 Mo, la limite par défaut de st.file_uploader

_CARACTERES_INTERDITS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


class ErreurSynology(Exception):
    def __init__(self, code, message=""):
        self.code = code
        super().__init__(f"Synology, erreur {code} {message}".strip())


class FichierExisteDeja(ErreurSynology):
    pass


def nom_sur(nom):
    """Nettoie un nom de fichier ou de dossier venu d'un utilisateur.

    Remplace les caractères interdits par « _ », retire les points et espaces en tête et
    en fin (fichiers cachés, noms refusés par Windows). Refuse un nom vide ou trop long.
    """
    propre = _CARACTERES_INTERDITS.sub("_", str(nom)).strip().strip(".").strip()
    if not propre:
        raise ValueError(f"Nom refusé : {nom!r}")
    if len(propre) > 200:
        raise ValueError(f"Nom trop long ({len(propre)} caractères) : {nom!r}")
    return propre


def _segments(chemin_relatif):
    """Découpe un chemin relatif à la racine et refuse tout ce qui pourrait en sortir."""
    if isinstance(chemin_relatif, (list, tuple)):
        parties = [str(p) for p in chemin_relatif]
    else:
        texte = str(chemin_relatif)
        if texte.startswith("/") or "\\" in texte:
            raise ValueError(f"Chemin refusé (absolu ou avec \\) : {texte!r}")
        parties = texte.split("/") if texte else []
    for partie in parties:
        if partie != nom_sur(partie):
            raise ValueError(f"Élément de chemin refusé : {partie!r}")
    return parties


_EXTENSION = re.compile(r"^(.+?)(\.[A-Za-z0-9]{1,5})$")
LONGUEUR_MAX_CHIFFREE = 120  # octets avant chiffrement, pour rester sous 255 caractères


class SynologyFileStation:
    def __init__(self, host, port, utilisateur, mot_de_passe, racine,
                 verify_ssl=True, timeout=60, cle_noms=None):
        self.base_url = f"https://{host}:{port}/webapi"
        racine = "/" + str(racine).strip("/")
        appli = racine[len(BASE_BDD) + 1:] if racine.startswith(BASE_BDD + "/") else ""
        if not appli or "/" in appli or appli != nom_sur(appli):
            raise ValueError(f"Racine refusée, attendu {BASE_BDD}/<appli> : {racine!r}")
        self.racine = racine
        self.utilisateur = utilisateur
        self._mot_de_passe = mot_de_passe
        self.timeout = timeout
        self.sid = None
        self.session = requests.Session()
        self.session.verify = verify_ssl  # garder True : un vrai certificat sur le NAS
        self._verrou = threading.Lock()
        self._siv = None
        if cle_noms:
            if AESSIV is None:
                raise RuntimeError("cle_noms demande le paquet cryptography")
            try:
                cle = base64.b64decode(cle_noms, validate=True)
            except (binascii.Error, ValueError):
                raise ValueError("cle_noms n'est pas du base64 valide") from None
            if len(cle) != 64:
                raise ValueError("cle_noms doit faire 64 octets (512 bits)")
            self._siv = AESSIV(cle)

    @classmethod
    def depuis_secrets(cls, secrets):
        s = secrets["synology"]
        racine = f"{BASE_BDD}/{secrets['COLLECTION']}"
        if s.get("racine") and "/" + str(s["racine"]).strip("/") != racine:
            raise ValueError(f"[synology] racine doit être {racine} (nom de la collection "
                             "Mongo) ou être retirée des secrets")
        return cls(
            host=s["host"],
            port=int(s.get("port", 443)),
            utilisateur=s["user"],
            mot_de_passe=s["password"],
            racine=racine,
            cle_noms=s.get("cle_noms") or None,
        )

    # Noms chiffrés

    @property
    def chiffre(self):
        return self._siv is not None

    def _chiffrer(self, nom):
        if self._siv is None:
            return nom
        m = _EXTENSION.match(nom)
        base, extension = (m.group(1), m.group(2).lower()) if m else (nom, "")
        donnees = base.encode("utf-8")
        if len(donnees) > LONGUEUR_MAX_CHIFFREE:
            raise ValueError(f"Nom trop long pour être chiffré ({len(donnees)} octets, "
                             f"{LONGUEUR_MAX_CHIFFREE} au plus) : {nom!r}")
        # base32 : lettres et chiffres seulement, sans distinction de casse (SMB, Windows)
        code = base64.b32encode(self._siv.encrypt(donnees, None)).decode("ascii")
        return code.rstrip("=").lower() + extension

    def _dechiffrer(self, nom):
        """Nom en clair, ou None si ce nom n'a pas été chiffré avec cette clé."""
        if self._siv is None:
            return nom
        m = _EXTENSION.match(nom)
        base, extension = (m.group(1), m.group(2)) if m else (nom, "")
        try:
            code = base.upper() + "=" * (-len(base) % 8)
            return self._siv.decrypt(base64.b32decode(code), None).decode("utf-8") + extension
        except (binascii.Error, ValueError, InvalidTag, UnicodeDecodeError):
            return None

    # Chemins

    def chemin_complet(self, chemin_relatif=""):
        """Chemin sur le NAS d'un chemin relatif à la racine, après vérification."""
        parties = [self._chiffrer(p) for p in _segments(chemin_relatif)]
        return "/".join([self.racine, *parties]) if parties else self.racine

    def chemin_relatif(self, chemin_complet):
        """Inverse de chemin_complet, pour ranger dans Mongo un chemin rendu par le NAS."""
        prefixe = self.racine + "/"
        if chemin_complet == self.racine:
            return ""
        if not chemin_complet.startswith(prefixe):
            raise ValueError(f"Chemin hors de la racine : {chemin_complet!r}")
        parties = chemin_complet[len(prefixe):].split("/")
        return "/".join(self._dechiffrer(p) or p for p in parties)

    # Session

    def connexion(self):
        # POST : le mot de passe ne passe pas dans l'adresse, donc pas dans les journaux
        with self._verrou:
            r = self.session.post(
                f"{self.base_url}/auth.cgi",
                data={
                    "api": "SYNO.API.Auth",
                    "version": 6,
                    "method": "login",
                    "account": self.utilisateur,
                    "passwd": self._mot_de_passe,
                    "session": "FileStation",
                    "format": "sid",
                },
                timeout=self.timeout,
            )
            r.raise_for_status()
            data = r.json()
            if not data.get("success"):
                code = data.get("error", {}).get("code")
                raise ErreurSynology(code, "à la connexion (compte, mot de passe ou droits)")
            self.sid = data["data"]["sid"]
            return self.sid

    def deconnexion(self):
        if self.sid is None:
            return
        try:
            self.session.get(
                f"{self.base_url}/auth.cgi",
                params={"api": "SYNO.API.Auth", "version": 6, "method": "logout",
                        "session": "FileStation", "_sid": self.sid},
                timeout=self.timeout,
            )
        finally:
            self.sid = None

    def _appel(self, api, method, version, post=False, fichiers=None, **params):
        """Appel de l'API, avec une reconnexion si la session a expiré."""
        for essai in (1, 2):
            if self.sid is None:
                self.connexion()
            champs = {"api": api, "version": version, "method": method, **params}
            url = f"{self.base_url}/entry.cgi"
            if post:
                # requests place les champs avant le fichier, comme l'exige l'API
                r = self.session.post(url, params={"_sid": self.sid}, data=champs,
                                      files=fichiers, timeout=self.timeout)
            else:
                r = self.session.get(url, params={**champs, "_sid": self.sid},
                                     timeout=self.timeout)
            r.raise_for_status()
            data = r.json()
            if data.get("success"):
                return data.get("data", {})
            code = data.get("error", {}).get("code")
            if code in ERREURS_SESSION and essai == 1:
                self.sid = None
                continue
            if code == ERREUR_EXISTE:
                raise FichierExisteDeja(code, "le fichier existe déjà")
            raise ErreurSynology(code, f"({api}.{method}) {data.get('error')}")

    # Fichiers

    def lister(self, dossier=""):
        """Contenu d'un dossier. Chaque élément : nom, chemin relatif, dossier ou non,
        taille en octets, date de modification (horodatage Unix)."""
        data = self._appel("SYNO.FileStation.List", "list", 2,
                           folder_path=self.chemin_complet(dossier),
                           additional='["size","time"]', limit=0)
        return [
            {
                "nom": self._dechiffrer(f["name"]) or f["name"],
                "lisible": self._dechiffrer(f["name"]) is not None,
                "chemin": self.chemin_relatif(f["path"]),
                "dossier": f.get("isdir", False),
                "taille": f.get("additional", {}).get("size"),
                "modifie_le": f.get("additional", {}).get("time", {}).get("mtime"),
            }
            for f in data.get("files", [])
        ]

    def telecharger(self, chemin):
        """Contenu d'un fichier, en mémoire (bytes)."""
        chemin_nas = self.chemin_complet(chemin)
        for essai in (1, 2):
            if self.sid is None:
                self.connexion()
            r = self.session.get(
                f"{self.base_url}/entry.cgi",
                params={"api": "SYNO.FileStation.Download", "version": 2,
                        "method": "download", "path": chemin_nas, "mode": "download",
                        "_sid": self.sid},
                timeout=self.timeout,
            )
            r.raise_for_status()
            # En cas d'erreur, le NAS répond 200 avec un JSON {"success": false, ...}
            if r.headers.get("Content-Type", "").startswith("application/json"):
                try:
                    data = r.json()
                except ValueError:
                    data = None
                if isinstance(data, dict) and data.get("success") is False:
                    code = data.get("error", {}).get("code")
                    if code in ERREURS_SESSION and essai == 1:
                        self.sid = None
                        continue
                    raise ErreurSynology(code, f"au téléchargement de {chemin!r}")
            return r.content

    def deposer(self, dossier, nom, contenu, ecraser=False):
        """Dépose un fichier dans un dossier relatif à la racine (créé s'il manque).

        Le nom est nettoyé par nom_sur et doit avoir une extension permise. Sans
        ecraser=True, un fichier du même nom n'est jamais remplacé : FichierExisteDeja.
        Rend le chemin relatif à enregistrer dans Mongo.
        """
        nom = nom_sur(nom)
        extension = ("." + nom.rsplit(".", 1)[-1].lower()) if "." in nom else ""
        if extension not in EXTENSIONS_PERMISES:
            raise ValueError(f"Type de fichier refusé : {nom!r}")
        if len(contenu) > TAILLE_MAX:
            raise ValueError(f"Fichier trop gros ({len(contenu)} octets) : {nom!r}")

        champs = {"path": self.chemin_complet(dossier), "create_parents": "true"}
        if ecraser:
            champs["overwrite"] = "true"
        # Sans « overwrite », le NAS refuse un fichier qui existe déjà (erreur 414).
        # À vérifier sur votre version de DSM avant la mise en service.
        self._appel("SYNO.FileStation.Upload", "upload", 2, post=True,
                    fichiers={"file": (self._chiffrer(nom), contenu,
                                       "application/octet-stream")},
                    **champs)
        parties = _segments(dossier)
        return "/".join([*parties, nom])

    def rechercher(self, dossier="", motif=None, extension=None, recursif=True,
                   delai_max=60, intervalle=0.5):
        """Recherche par motif glob (« *.pdf », « DOC-12* », plusieurs motifs séparés
        par des virgules) ou par extension (« pdf,docx »). Rend des chemins relatifs.

        Avec les noms chiffrés, le NAS ne peut pas chercher dans les noms : on parcourt les
        dossiers et on compare les noms en clair ici.
        """
        if self.chiffre:
            return self._rechercher_en_clair(dossier, motif, extension, recursif)
        params = {"folder_path": json.dumps([self.chemin_complet(dossier)]),
                  "recursive": "true" if recursif else "false", "filetype": "file"}
        if motif:
            params["pattern"] = motif
        if extension:
            params["extension"] = extension
        tache = self._appel("SYNO.FileStation.Search", "start", 2, **params)["taskid"]
        try:
            fin = time.monotonic() + delai_max
            while True:
                data = self._appel("SYNO.FileStation.Search", "list", 2,
                                   taskid=tache, limit=-1)
                if data.get("finished"):
                    break
                if time.monotonic() > fin:
                    raise TimeoutError(f"Recherche trop longue (plus de {delai_max} s)")
                time.sleep(intervalle)
        finally:
            try:
                self._appel("SYNO.FileStation.Search", "clean", 1, taskid=tache)
            except ErreurSynology:
                pass
        return [self.chemin_relatif(f["path"]) for f in data.get("files", [])]


    def _rechercher_en_clair(self, dossier, motif, extension, recursif):
        motifs = [m.strip() for m in (motif or "*").split(",") if m.strip()]
        extensions = {"." + e.strip().lower().lstrip(".")
                      for e in (extension or "").split(",") if e.strip()}
        trouves, a_voir = [], [dossier]
        while a_voir:
            for f in self.lister(a_voir.pop()):
                if f["dossier"]:
                    if recursif:
                        a_voir.append(f["chemin"])
                    continue
                if extensions and not any(f["nom"].lower().endswith(e) for e in extensions):
                    continue
                if any(fnmatch.fnmatch(f["nom"].lower(), m.lower()) for m in motifs):
                    trouves.append(f["chemin"])
        return trouves


if st is not None:
    @st.cache_resource(show_spinner=False)
    def client_synology():
        """Client partagé par toutes les sessions de l'appli : une seule connexion au NAS."""
        return SynologyFileStation.depuis_secrets(st.secrets)
