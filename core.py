# ============================================================================
#  core.py — LOGIQUE MÉTIER de la plateforme de suivi des visas
# ----------------------------------------------------------------------------
#  Ce fichier ne contient AUCUN élément d'interface : uniquement la base de
#  données SQLite, les règles métier (avis, relances, rappels de visa),
#  les imports/exports Excel/PDF et la gestion des fichiers déposés.
#  L'interface (app.py et ui/) appelle les fonctions définies ici.
#
#  Organisation du fichier (dans l'ordre) :
#    1. Constantes métier (avis, statuts, trames par défaut)
#    2. Connexion et initialisation de la base (avec migrations)
#    3. Chefs de projet et équipes (créer / modifier / supprimer / lister)
#    4. Projets           (créer / modifier / archiver / supprimer / lister)
#    5. Lots              (créer / modifier / supprimer / lister)
#   5b. Entreprises       (fiche, compte du portail, chargés d'affaires)
#    6. Trames de visa    (référentiel configurable)
#    7. Positions         (lecture / écriture / archives "anciens visas")
#    8. Association automatique position -> trame (avec apprentissage)
#    9. Relances titulaire (journal, fréquence, mail groupé .eml)
#   10. Rappels de visa Solares Bauen (à viser avant J + N jours ouvrés)
#   11. Import DPGF       (annexe marque/type du CCTP)
#   12. Fichiers PDF      (contenu stocké via stockage.py)
#   13. Exports           (bordereau Excel + PDF, statut des visas)
#   14. Registre des bordereaux émis (numérotation par lot)
#   15. Base de données   (vue transversale pour les statistiques)
#   16. Portail entreprises : envois, transfert, refus, état miroir
# ============================================================================

import json             # Les listes (attendus, contrôles...) sont stockées en JSON.
import io               # Manipulation de fichiers en mémoire (exports Excel).
import os               # Chemins (conversion PDF, anciens fichiers sur disque).
import re               # Nettoyage des noms de fichiers (caractères interdits).
import pathlib          # Adresse du profil LibreOffice (file:///...).
import shutil           # Recherche du programme LibreOffice.
import subprocess       # Lancement de LibreOffice pour la conversion PDF.
import tempfile         # Dossier de travail temporaire pour la conversion PDF.
import unicodedata      # Suppression des accents pour comparer des textes.
import difflib          # Mesure de ressemblance entre deux textes (association).
import textwrap         # Découpage du texte en lignes (hauteur des lignes du bordereau).
import datetime as dt   # Dates (visa, relances, rappels).
import zipfile          # Contrôle du contenu des ZIP déposés sur le portail.
import bcrypt           # Hachage des mots de passe des comptes entreprises.
from pypdf import PdfReader, PdfWriter                           # Extraits de pages PDF.
from openpyxl import load_workbook, Workbook                      # Lecture/écriture Excel.
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.formatting import ConditionalFormattingList  # Couleurs des avis.
from openpyxl.worksheet.pagebreak import Break, RowBreak             # Sauts de page.
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.formatting.rule import Rule                            # Couleurs des avis
from openpyxl.styles.differential import DifferentialStyle           # (mise en forme conditionnelle).

import calendrier       # Jours ouvrés d'Alsace-Moselle.
import stockage         # Où vit le contenu des fichiers déposés.
import donnees          # Données dans MongoDB (tables migrées une à une depuis SQLite).

# ============================================================================
#  1. CONSTANTES MÉTIER
# ============================================================================


# Les six avis possibles sur un document, dans l'ordre d'affichage.
AVIS = ["VSO", "VAO", "VAOB", "REF", "MQ", "SO"]

# Les statuts possibles d'une pièce attendue. « À vérifier » est posé
# automatiquement quand un document est déposé : la pièce est arrivée mais
# n'a pas encore été contrôlée.
STATUT_A_VERIFIER = "À vérifier"
STATUTS = ["Reçu et ok", STATUT_A_VERIFIER, "MAJ attendue", "Manquant"]

# Statuts qui signifient « la pièce a été fournie » (date de réception, relances).
STATUTS_FOURNIS = ("Reçu et ok", STATUT_A_VERIFIER)

# Anciens libellés de statut -> nouveaux (conversion à la lecture).
STATUT_MIGRATION = {"Reçu": "Reçu et ok", "En attente": "MAJ attendue"}

# Étiquette courte écrite dans le bordereau exporté, devant chaque pièce.
TAG = {"Reçu et ok": "[reçu]", STATUT_A_VERIFIER: "[à vérifier]",
       "MAJ attendue": "[MAJ attendue]", "Manquant": "[manquant]"}

# Forme d'une référence de position CCTP/DPGF : une numérotation, éventuellement
# suivie d'une lettre. Exemples acceptés : "3", "3.1", "3.1.2", "03.01", "3.1.2a".
# Exemples refusés : "CHAPITRE 3", "Lot 05", "Article 3.1" (titres, pas des positions).
REF_POSITION = re.compile(r"^\d+(?:[.\-]\d+)*[a-zA-Z]?\.?$")

# Délai par défaut pour viser un document déposé (jours ouvrés).
DELAI_VISA_SB = 10

# Fréquence par défaut des relances au titulaire (jours calendaires).
FREQ_RELANCE = 14

# Trames indispensables au fonctionnement : toujours présentes, non renommables.
TRAME_A_DEFINIR = "À définir (aucun attendu)"
TRAME_AUTRE = "Autre document"
TRAMES_SYSTEME = (TRAME_A_DEFINIR, TRAME_AUTRE)

# ----------------------------------------------------------------------------
# Trames installées dans une base neuve :
#   - les deux trames système ci-dessous ;
#   - toutes celles du tableau templates/TRAMES_VISA.xlsx (CVC et sanitaire,
#     voir lire_trames_excel), une trame par type de position du CCTP.
# Chaque trame contient :
#   "docs" : les documents attendus pour viser (exportés au bordereau)
#   "ctrl" : points de contrôle (checklist interne, jamais exportée)
#   "kw"   : mots-clés servant à présélectionner la trame automatiquement
# Elles ne sont installées qu'une fois (base vide) : l'utilisateur peut
# ensuite les renommer, les modifier, les supprimer, ou toutes les remplacer
# par un autre tableau (page « Trames de visa »).
# ----------------------------------------------------------------------------
DEFAULT_TRAMES = {
    TRAME_A_DEFINIR: {"docs": [], "ctrl": [], "kw": []},
    TRAME_AUTRE: {"docs": ["Fiche technique"], "ctrl": [], "kw": []},
}
TRAMES_FICHIER = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates", "TRAMES_VISA.xlsx")

# Correspondance trame -> type de document (information affichée).
TYPE_PAR_TRAME = {
    "Plan d'exécution": "Plan",
    "Note de calcul": "NdC",
    TRAME_AUTRE: "Document",
}


def type_of(nom_trame):
    """Renvoie le type de document ("Plan", "NdC", "Document" ou "Matériel")
    correspondant à une trame. Par défaut : "Matériel"."""
    if nom_trame in TYPE_PAR_TRAME:
        return TYPE_PAR_TRAME[nom_trame]
    return "Matériel"


def lignes_adresse(texte):
    """Découpe une adresse saisie sur plusieurs lignes en (ligne 1, ligne 2).
    La ligne 2 regroupe tout ce qui suit (ex. "67000 Strasbourg").
    Exemple : "5 rue des Lilas\\n67000 Strasbourg" -> ("5 rue des Lilas", "67000 Strasbourg")."""
    lignes = []
    for ligne in (texte or "").splitlines():
        if ligne.strip():
            lignes.append(ligne.strip())
    if len(lignes) == 0:
        return "", ""
    return lignes[0], " ".join(lignes[1:])


# ============================================================================
#  2. INITIALISATION DE LA BASE (MongoDB, voir donnees.py)
# ============================================================================

def init_db():
    """Prépare une base neuve (à appeler au démarrage, une fois la base MongoDB
    branchée : voir donnees.py). Seules les trames sont installées."""
    # --- Trames (MongoDB) : les trames système toujours présentes ; les trames
    #     livrées seulement dans une base neuve, pour qu'une trame renommée ou
    #     supprimée par l'utilisateur ne réapparaisse pas. ---
    base_neuve = not donnees.existe("trames", {})
    systeme_presentes = []
    for trame in donnees.tous("trames", {"nom": donnees.Dans(list(DEFAULT_TRAMES))}):
        systeme_presentes.append(trame["nom"])
    for nom_trame in DEFAULT_TRAMES:
        if nom_trame not in systeme_presentes:
            contenu = DEFAULT_TRAMES[nom_trame]
            _inserer_trame(nom_trame, contenu["docs"], contenu["ctrl"], contenu["kw"])
    if base_neuve:
        for trame in trames_par_defaut():
            if trame["nom"] not in TRAMES_SYSTEME:
                _inserer_trame(trame["nom"], trame["docs"], trame["ctrl"], trame["kw"])


# ============================================================================
#  3. CHEFS DE PROJET
# ============================================================================

def get_chefs():
    """Renvoie la liste des chefs de projet, triée par nom.
    Chaque élément est un dictionnaire {id, code, nom, email, telephone, team_id}."""
    return donnees.tous("chefs", tri="nom")


def get_chef(code):
    """Renvoie un chef de projet (dictionnaire) à partir de son code, ou None."""
    if not code:
        return None
    return donnees.premier("chefs", {"code": code})


def add_chef(nom_complet, email="", telephone=""):
    """Ajoute un chef de projet. Le code est généré à partir des initiales
    (ex. "Marie Dupont" -> "MD") ; un chiffre est ajouté en cas de doublon.
    Renvoie le code créé."""
    # Construction des initiales : première lettre de chaque mot du nom.
    initiales = ""
    for mot in nom_complet.split():
        if mot:
            initiales = initiales + mot[0].upper()
    initiales = initiales[:3]
    if initiales == "":
        initiales = "CP"
    # Recherche d'un code libre (MD, puis MD2, MD3...).
    code = initiales
    numero = 1
    while donnees.existe("chefs", {"code": code}):
        numero = numero + 1
        code = f"{initiales}{numero}"
    donnees.ajouter("chefs", {"code": code, "nom": nom_complet, "email": email,
                              "telephone": telephone})
    return code


def update_chef(code, nom, email="", telephone=""):
    """Modifie le nom, l'email et le téléphone d'un chef (le code ne change pas)."""
    chef = get_chef(code)
    if chef is not None:
        donnees.changer("chefs", chef["id"], {"nom": nom, "email": email, "telephone": telephone})


def delete_chef(code):
    """Supprime un chef de projet, UNIQUEMENT s'il n'a plus de projet rattaché.
    Renvoie (True, "") en cas de succès, sinon (False, message d'explication)."""
    nb_projets = donnees.compter("projets", {"chef": code})
    if nb_projets > 0:
        return False, f"{nb_projets} projet(s) rattaché(s) — réaffectez ou supprimez-les d'abord."
    chef = get_chef(code)
    if chef is not None:
        donnees.supprimer("chefs", chef["id"])
    return True, ""


def set_chef_team(code, team_id):
    """Rattache un chef de projet à une équipe (team_id=None : aucune équipe)."""
    chef = get_chef(code)
    if chef is not None:
        donnees.changer("chefs", chef["id"], {"team_id": team_id})


def get_teams():
    """Liste des équipes, triées par nom. Chaque équipe : {id, nom, chefs}
    où chefs est la liste des codes des chefs de projet rattachés."""
    equipes = []
    for equipe in donnees.tous("teams", tri="nom"):
        equipe["chefs"] = []
        for chef in donnees.tous("chefs", {"team_id": equipe["id"]}, tri="nom"):
            equipe["chefs"].append(chef["code"])
        equipes.append(equipe)
    return equipes


def add_team(nom):
    """Crée une équipe. Renvoie (True, id) ou (False, message)."""
    nom = (nom or "").strip()
    if nom == "":
        return False, "Le nom de l'équipe est obligatoire."
    if donnees.existe("teams", {"nom": nom}):
        return False, f"L'équipe « {nom} » existe déjà."
    return True, donnees.ajouter("teams", {"nom": nom})


def rename_team(team_id, nom):
    """Renomme une équipe. Renvoie (True, "") ou (False, message)."""
    nom = (nom or "").strip()
    if nom == "":
        return False, "Le nom de l'équipe est obligatoire."
    homonyme = donnees.premier("teams", {"nom": nom})
    if homonyme is not None and homonyme["id"] != team_id:
        return False, f"L'équipe « {nom} » existe déjà."
    donnees.changer("teams", team_id, {"nom": nom})
    return True, ""


def delete_team(team_id):
    """Supprime une équipe ; ses chefs de projet restent, sans équipe."""
    donnees.changer_tous("chefs", {"team_id": team_id}, {"team_id": None})
    donnees.supprimer("teams", team_id)


def get_projets_team(team_id, archive=0):
    """Projets de tous les chefs de projet d'une équipe."""
    codes_chefs = []
    for chef in donnees.tous("chefs", {"team_id": team_id}):
        codes_chefs.append(chef["code"])
    resultat = []
    for projet in get_projets(archive=archive):
        if projet["chef"] in codes_chefs:
            resultat.append(projet)
    return resultat


def _nom_depuis_adresse(adresse):
    """« prenom.nom@solares-bauen.fr » -> « Prenom NOM » (faute de mieux)."""
    morceaux = (adresse or "").split("@")[0].replace("_", ".").split(".")
    morceaux = [morceau for morceau in morceaux if morceau]
    if not morceaux:
        return ""
    if len(morceaux) == 1:
        return morceaux[0].capitalize()
    return " ".join([morceau.capitalize() for morceau in morceaux[:-1]] + [morceaux[-1].upper()])


def interlocuteur(projet, utilisateur=None, nom_du_compte=""):
    """Interlocuteur Solares Bauen écrit dans le bordereau (« Votre interlocuteur »).
    - utilisateur = adresse Microsoft de la personne connectée : c'est elle.
      Si elle figure parmi les chefs de projet (même adresse), sa fiche donne
      le nom et le téléphone ; sinon, le nom de son compte Microsoft
      (nom_du_compte), ou à défaut celui déduit de l'adresse, sans téléphone.
    - sans utilisateur (démos) : le chef de projet du projet.
    Renvoie {nom, email, telephone} (valeurs vides si inconnu)."""
    adresse = (utilisateur or "").strip().lower()
    if adresse:
        for chef in get_chefs():
            if (chef.get("email") or "").strip().lower() == adresse:
                return {"nom": chef.get("nom") or "", "email": chef.get("email") or "",
                        "telephone": chef.get("telephone") or ""}
        nom = (nom_du_compte or "").strip() or _nom_depuis_adresse(adresse)
        return {"nom": nom, "email": adresse, "telephone": ""}
    chef = get_chef(projet.get("chef")) if projet else None
    if chef is None:
        return {"nom": "", "email": "", "telephone": ""}
    return {"nom": chef.get("nom") or "", "email": chef.get("email") or "",
            "telephone": chef.get("telephone") or ""}


# ============================================================================
#  4. PROJETS
# ============================================================================

def get_projets(chef=None, archive=0):
    """Liste les projets, triés par code. Par défaut : uniquement les projets
    ACTIFS (archive=0).
    - chef : si fourni, filtre sur ce chef de projet.
    - archive=1 : renvoie au contraire les projets archivés."""
    filtre = {"archive": int(archive)}
    if chef:
        filtre["chef"] = chef
    return donnees.tous("projets", filtre, tri="code")


def get_projet(code):
    """Renvoie un projet (dictionnaire) à partir de son code, ou None."""
    if not code:
        return None
    return donnees.premier("projets", {"code": code})


def _verifier_projet(code, nom, moa, adresse):
    """Contrôle les champs obligatoires d'un projet. Renvoie "" si tout va bien,
    sinon le message à afficher."""
    manquants = []
    if not (code or "").strip():
        manquants.append("code projet")
    if not (moa or "").strip():
        manquants.append("maître d'ouvrage")
    if not (nom or "").strip():
        manquants.append("désignation du projet")
    if not (adresse or "").strip():
        manquants.append("adresse du maître d'ouvrage")
    if manquants:
        return "Champs obligatoires manquants : " + ", ".join(manquants) + "."
    return ""


def add_projet(code, nom, chef, moa, adresse):
    """Crée un projet rattaché à un chef de projet.
    - nom     : désignation du projet (écrite dans le bordereau) ;
    - moa     : nom du maître d'ouvrage ;
    - adresse : adresse du maître d'ouvrage (2 lignes).
    Refuse un code déjà utilisé (aucun projet n'est jamais écrasé).
    Renvoie (True, "") ou (False, message)."""
    code = (code or "").strip()
    erreur = _verifier_projet(code, nom, moa, adresse)
    if erreur:
        return False, erreur
    existant = get_projet(code)
    if existant:
        return False, f"Le code {code} est déjà utilisé par le projet « {existant['nom']} »."
    donnees.ajouter("projets", {"code": code, "nom": nom.strip(), "chef": chef, "moa": moa.strip(),
                                "operation": nom.strip(), "adresse": adresse.strip(), "archive": 0})
    return True, ""


def update_projet(code, nom, chef, moa, adresse):
    """Modifie un projet existant (le code ne change pas).
    Renvoie (True, "") ou (False, message)."""
    erreur = _verifier_projet(code, nom, moa, adresse)
    if erreur:
        return False, erreur
    projet = get_projet(code)
    if projet is None:
        return False, "Projet introuvable."
    donnees.changer("projets", projet["id"], {"nom": nom.strip(), "chef": chef, "moa": moa.strip(),
                                              "operation": nom.strip(), "adresse": adresse.strip()})
    return True, ""


def set_projet_archive(code, valeur):
    """Archive (valeur=1) ou restaure (valeur=0) un projet.
    Rien n'est supprimé : le projet sort simplement des listes de sélection.
    La date d'archivage est notée : deux ans après, le projet part en archive
    sur Bifrost (page Administration)."""
    projet = get_projet(code)
    if projet is None:
        return
    if not int(valeur) and projet["archive_bifrost"]:
        return   # contenu parti sur Bifrost : le projet reste archivé
    if int(valeur):
        date_archive = projet["date_archive"] or dt.date.today().isoformat()
    else:
        date_archive = ""
    donnees.changer("projets", projet["id"], {"archive": int(valeur), "date_archive": date_archive})


def delete_projet(code):
    """Supprime DÉFINITIVEMENT un projet et tout ce qu'il contient :
    lots, positions, références de fichiers, relances, rappels, bordereaux
    et dépôts du portail."""
    for lot in donnees.tous("lots", {"projet": code}):
        delete_lot(lot["id"])
    donnees.supprimer_tous("projets", {"code": code})


# ============================================================================
#  5. LOTS
# ============================================================================

def libelle_lot(lot):
    """Libellé complet d'un lot, tel qu'écrit dans le bordereau.
    Exemple : numéro "05" + dénomination "CHAUFFAGE VENTILATION"
    -> "Lot 05 - CHAUFFAGE VENTILATION". Les anciens lots (sans numéro ni
    dénomination séparés) gardent leur libellé d'origine."""
    numero = (lot.get("lot_numero") or "").strip()
    denomination = (lot.get("lot_denomination") or "").strip()
    if numero and denomination:
        return f"Lot {numero} - {denomination}"
    if numero:
        return f"Lot {numero}"
    if denomination:
        return denomination
    return lot.get("lot") or ""


def get_lots(projet):
    """Liste les lots d'un projet (dictionnaires), triés par numéro puis libellé."""
    return donnees.tous("lots", {"projet": projet}, tri=("lot_numero", "lot"))


def get_lot(lot_id):
    """Renvoie un lot (dictionnaire) à partir de son identifiant, ou None."""
    return donnees.un("lots", lot_id)


def add_lot(projet, numero, denomination, entreprise="", adresse="", civ="M.", nom="",
            email="", telephone=""):
    """Crée un lot pour un projet et renvoie son identifiant.
    - numero / denomination : ex. "05" / "CHAUFFAGE VENTILATION" ;
    - entreprise, adresse   : destinataire du bordereau (adresse sur 2 lignes) ;
    - civ, nom, email, telephone : interlocuteur côté titulaire."""
    libelle = libelle_lot({"lot_numero": numero, "lot_denomination": denomination})
    # Le titulaire saisi est rattaché à sa fiche entreprise (créée si besoin).
    entreprise_id = _trouver_ou_creer_entreprise(entreprise, adresse)
    nouvel_id = donnees.ajouter("lots", {
        "projet": projet, "lot": libelle, "lot_numero": numero, "lot_denomination": denomination,
        "entreprise": entreprise, "entreprise_id": entreprise_id, "contact_civ": civ,
        "contact_nom": nom, "contact_email": email, "contact_tel": telephone,
        "contact_adr": adresse, "visa_no": "VISA N°01", "indice": "rev0",
        "freq_jours": FREQ_RELANCE, "delai_visa_sb": DELAI_VISA_SB})
    _rattacher_contact_lot(nouvel_id)
    return nouvel_id


def save_lot(lot_dict):
    """Enregistre toutes les informations modifiables d'un lot."""
    libelle = libelle_lot(lot_dict)
    # Le titulaire saisi (texte) est rattaché à sa fiche entreprise.
    entreprise_id = _trouver_ou_creer_entreprise(lot_dict.get("entreprise"), lot_dict.get("contact_adr"))
    donnees.changer("lots", lot_dict["id"], {
        "lot": libelle,
        "lot_numero": lot_dict.get("lot_numero") or "",
        "lot_denomination": lot_dict.get("lot_denomination") or "",
        "entreprise": lot_dict.get("entreprise") or "",
        "entreprise_id": entreprise_id,
        "contact_civ": lot_dict.get("contact_civ") or "M.",
        "contact_nom": lot_dict.get("contact_nom") or "",
        "contact_email": lot_dict.get("contact_email") or "",
        "contact_tel": lot_dict.get("contact_tel") or "",
        "contact_adr": lot_dict.get("contact_adr") or "",
        "visa_no": lot_dict.get("visa_no") or "",
        "indice": lot_dict.get("indice") or "",
        "freq_jours": int(lot_dict.get("freq_jours") or FREQ_RELANCE),
        "delai_visa_sb": int(lot_dict.get("delai_visa_sb") or DELAI_VISA_SB)})
    _rattacher_contact_lot(lot_dict["id"])


def delete_lot(lot_id):
    """Supprime DÉFINITIVEMENT un lot : positions, références de fichiers,
    relances, rappels, bordereaux (et leurs visas) et dépôts du portail.
    Le contenu des fichiers reste sur Bifrost (aucune destruction de pièce)."""
    for position in donnees.tous("positions", {"lot_id": lot_id}):
        donnees.supprimer_tous("fichiers", {"position_id": position["id"]})
        donnees.supprimer("positions", position["id"])
    donnees.supprimer_tous("relances", {"lot_id": lot_id})
    donnees.supprimer_tous("rappels_sb", {"lot_id": lot_id})
    donnees.supprimer_tous("visas", {"lot_id": lot_id})
    donnees.supprimer_tous("bordereaux", {"lot_id": lot_id})
    _supprimer_depots({"lot_id": lot_id})
    donnees.supprimer("lots", lot_id)


def _supprimer_depots(filtre):
    """Supprime les dépôts du portail qui répondent au filtre (ex. {"lot_id": 3}),
    avec leurs lignes et leurs fichiers."""
    for depot in donnees.tous("depots", filtre):
        for ligne in donnees.tous("depot_lignes", {"depot_id": depot["id"]}):
            donnees.supprimer_tous("depot_fichiers", {"depot_ligne_id": ligne["id"]})
            donnees.supprimer("depot_lignes", ligne["id"])
        donnees.supprimer("depots", depot["id"])


# ============================================================================
#  5b. ENTREPRISES : fiche, compte du portail, chargés d'affaires
# ----------------------------------------------------------------------------
#  Une fiche par entreprise titulaire (nom + adresse). Chaque lot pointe vers
#  sa fiche (lots.entreprise_id) ; le nom et l'adresse restent recopiés dans le
#  lot (lots.entreprise, lots.contact_adr) car le bordereau et les pages les
#  lisent là. Une entreprise a UN compte sur le portail (identifiant + mot de
#  passe haché) et voit tous les lots qui pointent vers sa fiche.
#  Les chargés d'affaires (nom + mail) forment UNE liste par entreprise,
#  modifiable par l'entreprise (Plateforme visa partenaires) et par Solares Bauen (Administration).
#  Chaque lot désigne SON chargé d'affaires (lots.contact_id) : deux lots d'une
#  même entreprise peuvent en avoir deux différents. Ses civilité, nom, mail et
#  téléphone sont recopiés dans le lot : c'est l'« interlocuteur titulaire » du
#  bordereau et le destinataire des relances et des mails de refus.
# ============================================================================

LONGUEUR_MINI_MOT_DE_PASSE = 8

# Forme simple d'une adresse mail : quelque chose@domaine.extension
# « \Z » et non « $ » : « $ » accepterait un retour à la ligne final, qui
# permettrait d'ajouter des en-têtes au brouillon de mail (.eml).
FORME_EMAIL = re.compile(r"[^@\s]+@[^@\s]+\.[^@\s]+\Z")


def _cle_entreprise(nom):
    """Clé de comparaison d'un nom d'entreprise : sans accents, minuscules,
    espaces réduits. "Clim'Est " et "CLIM'EST" donnent la même clé."""
    return " ".join(_norm(nom).split())


def _trouver_entreprise(nom, sauf_id=None):
    """Identifiant de la fiche portant ce nom (à la casse et aux accents près), ou None."""
    cle = _cle_entreprise(nom)
    for fiche in donnees.tous("entreprises"):
        if _cle_entreprise(fiche["nom"]) == cle and fiche["id"] != sauf_id:
            return fiche["id"]
    return None


def _trouver_ou_creer_entreprise(nom, adresse=""):
    """Identifiant de la fiche de cette entreprise ; la crée si elle n'existe pas.
    Renvoie None si le nom est vide (lot sans titulaire)."""
    nom = (nom or "").strip()
    if nom == "":
        return None
    existante = _trouver_entreprise(nom)
    if existante is not None:
        return existante
    return donnees.ajouter("entreprises", {"nom": nom, "adresse": (adresse or "").strip(), "actif": 1})


def _rattacher_contact_lot(lot_id):
    """Lot sans chargé d'affaires mais avec un interlocuteur titulaire saisi en
    texte (nom + mail valide) : il devient le chargé d'affaires du lot. On reprend
    le contact de l'entreprise qui a le même mail, ou on le crée dans sa liste."""
    lot = get_lot(lot_id)
    if lot is None or lot["contact_id"] or not lot["entreprise_id"]:
        return
    email = (lot["contact_email"] or "").strip()
    nom = (lot["contact_nom"] or "").strip()
    if nom == "" or not FORME_EMAIL.match(email):
        return
    contact_id = None
    for contact in donnees.tous("contacts_entreprise", {"entreprise_id": lot["entreprise_id"], "actif": 1}):
        if contact["email"].lower() == email.lower():
            contact_id = contact["id"]
    if contact_id is None:
        contact_id = donnees.ajouter("contacts_entreprise", {
            "entreprise_id": lot["entreprise_id"], "civ": lot["contact_civ"] or "M.", "nom": nom,
            "email": email, "telephone": lot["contact_tel"] or "", "actif": 1})
    donnees.changer("lots", lot_id, {"contact_id": contact_id})


def _sans_mot_de_passe(fiche):
    """Fiche entreprise pour l'interface : a_compte en plus, jamais le hachage."""
    fiche["a_compte"] = bool(fiche["identifiant"] and fiche["mdp_hache"])
    del fiche["mdp_hache"]   # le hachage ne sort jamais de core
    return fiche


def get_entreprises():
    """Liste des fiches entreprises, triées par nom. Chaque élément contient en plus :
    nb_lots (lots rattachés) et a_compte (True si un compte portail existe)."""
    resultat = []
    for entreprise in donnees.tous("entreprises", tri="nom"):
        entreprise["nb_lots"] = donnees.compter("lots", {"entreprise_id": entreprise["id"]})
        resultat.append(_sans_mot_de_passe(entreprise))
    return resultat


def get_entreprise(entreprise_id):
    """Renvoie une fiche entreprise (sans le mot de passe haché), ou None."""
    fiche = donnees.un("entreprises", entreprise_id)
    if fiche is None:
        return None
    return _sans_mot_de_passe(fiche)


def add_entreprise(nom, adresse=""):
    """Crée une fiche entreprise. Refuse un nom déjà pris (à la casse et aux
    accents près). Renvoie (True, id) ou (False, message)."""
    nom = (nom or "").strip()
    if nom == "":
        return False, "Le nom de l'entreprise est obligatoire."
    if _trouver_entreprise(nom) is not None:
        return False, f"L'entreprise « {nom} » existe déjà."
    return True, donnees.ajouter("entreprises", {"nom": nom, "adresse": (adresse or "").strip(),
                                                 "actif": 1})


def update_entreprise(entreprise_id, nom, adresse=""):
    """Modifie le nom et l'adresse d'une fiche, et les recopie dans tous ses lots
    (le bordereau suivant portera donc la nouvelle adresse).
    Renvoie (True, "") ou (False, message)."""
    nom = (nom or "").strip()
    adresse = (adresse or "").strip()
    if nom == "":
        return False, "Le nom de l'entreprise est obligatoire."
    if _trouver_entreprise(nom, sauf_id=entreprise_id) is not None:
        return False, f"L'entreprise « {nom} » existe déjà."
    donnees.changer("entreprises", entreprise_id, {"nom": nom, "adresse": adresse})
    donnees.changer_tous("lots", {"entreprise_id": entreprise_id}, {"entreprise": nom, "contact_adr": adresse})
    return True, ""


def delete_entreprise(entreprise_id):
    """Supprime une fiche entreprise, UNIQUEMENT si aucun lot ni aucun dépôt n'y
    est rattaché. Ses chargés d'affaires sont supprimés avec elle.
    Renvoie (True, "") ou (False, message)."""
    nb_lots = donnees.compter("lots", {"entreprise_id": entreprise_id})
    nb_depots = donnees.compter("depots", {"entreprise_id": entreprise_id})
    if nb_lots > 0 or nb_depots > 0:
        return False, (f"{nb_lots} lot(s) et {nb_depots} dépôt(s) rattaché(s) — "
                       "changez le titulaire de ces lots d'abord.")
    donnees.supprimer_tous("contacts_entreprise", {"entreprise_id": entreprise_id})
    donnees.supprimer("entreprises", entreprise_id)
    return True, ""


def set_lot_entreprise(lot_id, entreprise_id):
    """Choisit la fiche entreprise titulaire d'un lot ; son nom et son adresse
    sont recopiés dans le lot (destinataire du bordereau). Si l'entreprise
    change, le chargé d'affaires du lot est à désigner à nouveau."""
    fiche = donnees.un("entreprises", entreprise_id)
    lot = get_lot(lot_id)
    if fiche is not None and lot is not None:
        donnees.changer("lots", lot_id, {"entreprise_id": entreprise_id, "entreprise": fiche["nom"],
                                         "contact_adr": fiche["adresse"] or ""})
        if lot["entreprise_id"] != entreprise_id:
            _vider_contact_lot(lot_id)


def get_lots_entreprise(entreprise_id):
    """Lots visibles par l'entreprise sur le portail : tous les lots dont elle est
    titulaire, dans les projets NON archivés. Chaque lot porte en plus
    projet_nom, projet_moa et projet_chef. Triés par projet puis n° de lot."""
    resultat = []
    for lot in donnees.tous("lots", {"entreprise_id": entreprise_id},
                            tri=("projet", "lot_numero", "lot")):
        projet = get_projet(lot["projet"])
        if projet is None or projet["archive"]:
            continue
        lot["projet_nom"] = projet["nom"]
        lot["projet_moa"] = projet["moa"]
        lot["projet_chef"] = projet["chef"]
        resultat.append(lot)
    return resultat


# ---------- Compte du portail (un par entreprise) ----------

def set_compte_entreprise(entreprise_id, identifiant, mot_de_passe):
    """Crée ou réinitialise le compte portail d'une entreprise.
    Le mot de passe est haché (bcrypt) : il n'est jamais enregistré en clair.
    Renvoie (True, "") ou (False, message)."""
    identifiant = (identifiant or "").strip().lower()
    if identifiant == "":
        return False, "L'identifiant est obligatoire."
    if len(mot_de_passe or "") < LONGUEUR_MINI_MOT_DE_PASSE:
        return False, f"Le mot de passe doit faire au moins {LONGUEUR_MINI_MOT_DE_PASSE} caractères."
    autre = donnees.premier("entreprises", {"identifiant": identifiant})
    if autre is not None and autre["id"] != entreprise_id:
        return False, f"L'identifiant « {identifiant} » est déjà utilisé par {autre['nom']}."
    hache = bcrypt.hashpw(mot_de_passe.encode("utf-8"), bcrypt.gensalt()).decode("utf-8")
    donnees.changer("entreprises", entreprise_id, {"identifiant": identifiant, "mdp_hache": hache,
                                                   "actif": 1})
    return True, ""


def set_compte_actif(entreprise_id, valeur):
    """Active (1) ou désactive (0) le compte portail, sans rien supprimer."""
    donnees.changer("entreprises", entreprise_id, {"actif": int(valeur)})


# Blocage des connexions au portail, contrôlé CÔTÉ SERVEUR (un rechargement
# de la page ne le contourne pas) : après MAX_ECHECS_CONNEXION échecs en
# DUREE_BLOCAGE_MINUTES pour un même identifiant, il est bloqué jusqu'à ce que
# le plus ancien de ces échecs ait plus de DUREE_BLOCAGE_MINUTES.
MAX_ECHECS_CONNEXION = 5
DUREE_BLOCAGE_MINUTES = 15
# Empreinte bcrypt quelconque, comparée quand l'identifiant n'existe pas : la
# réponse prend alors le même temps, ce qui ne trahit pas les identifiants existants.
_EMPREINTE_FACTICE = None


def minutes_de_blocage(identifiant):
    """Minutes restantes de blocage d'un identifiant du portail (0 = pas bloqué)."""
    identifiant = (identifiant or "").strip().lower()
    debut = (dt.datetime.now() - dt.timedelta(minutes=DUREE_BLOCAGE_MINUTES)).isoformat(timespec="seconds")
    dates = []
    for echec in donnees.tous("connexions_echouees", {"identifiant": identifiant}, tri="date"):
        if echec["date"] >= debut:
            dates.append(echec["date"])
    if len(dates) < MAX_ECHECS_CONNEXION:
        return 0
    # Débloqué quand le premier des échecs comptés sort de la fenêtre.
    fin = dt.datetime.fromisoformat(dates[-MAX_ECHECS_CONNEXION]) + dt.timedelta(minutes=DUREE_BLOCAGE_MINUTES)
    reste = (fin - dt.datetime.now()).total_seconds() / 60
    return max(1, int(reste + 0.999))


def connexion_entreprise(identifiant, mot_de_passe):
    """Vérifie l'identifiant et le mot de passe saisis sur le portail.
    Renvoie la fiche entreprise si tout est bon (compte actif), sinon None.
    Un identifiant bloqué (voir minutes_de_blocage) est refusé sans examen.
    Le message affiché ne doit pas dire lequel des deux est faux."""
    global _EMPREINTE_FACTICE
    identifiant = (identifiant or "").strip().lower()
    if identifiant == "" or not mot_de_passe:
        return None
    if minutes_de_blocage(identifiant):
        return None
    ligne = donnees.premier("entreprises", {"identifiant": identifiant})
    if ligne is not None and ligne["mdp_hache"]:
        empreinte = ligne["mdp_hache"].encode("utf-8")
    else:
        if _EMPREINTE_FACTICE is None:
            _EMPREINTE_FACTICE = bcrypt.hashpw(b"identifiant inconnu", bcrypt.gensalt())
        empreinte = _EMPREINTE_FACTICE
    mot_de_passe_juste = bcrypt.checkpw(mot_de_passe.encode("utf-8"), empreinte)
    if ligne is None or not ligne["mdp_hache"] or not ligne["actif"] or not mot_de_passe_juste:
        donnees.ajouter("connexions_echouees", {"identifiant": identifiant, "date": _maintenant()})
        # Ménage : les échecs de plus d'un jour ne servent plus à rien.
        hier = (dt.datetime.now() - dt.timedelta(days=1)).isoformat(timespec="seconds")
        for echec in donnees.tous("connexions_echouees"):
            if echec["date"] < hier:
                donnees.supprimer("connexions_echouees", echec["id"])
        return None
    donnees.supprimer_tous("connexions_echouees", {"identifiant": identifiant})
    return get_entreprise(ligne["id"])


# ---------- Chargés d'affaires / contacts ----------

def get_contacts(entreprise_id, actifs_seulement=True):
    """Chargés d'affaires d'une entreprise, triés par nom : [{id, nom, email, actif}]."""
    filtre = {"entreprise_id": entreprise_id}
    if actifs_seulement:
        filtre["actif"] = 1
    return donnees.tous("contacts_entreprise", filtre, tri="nom")


def _verifier_contact(entreprise_id, nom, email, sauf_id=None):
    """Contrôles communs à l'ajout et à la modification d'un contact.
    Renvoie "" si tout va bien, sinon le message d'erreur."""
    if nom == "" or email == "":
        return "Le nom et le mail sont obligatoires."
    if not FORME_EMAIL.match(email):
        return f"« {email} » n'est pas une adresse mail valide."
    for contact in get_contacts(entreprise_id):
        if contact["email"].lower() == email.lower() and contact["id"] != sauf_id:
            return f"Le contact {email} existe déjà."
    return ""


def add_contact(entreprise_id, nom, email, civ="M.", telephone=""):
    """Ajoute un chargé d'affaires (nom + mail obligatoires, mail valide, pas de
    doublon de mail dans l'entreprise). Renvoie (True, id) ou (False, message)."""
    nom = (nom or "").strip()
    email = (email or "").strip()
    erreur = _verifier_contact(entreprise_id, nom, email)
    if erreur:
        return False, erreur
    return True, donnees.ajouter("contacts_entreprise", {
        "entreprise_id": entreprise_id, "civ": civ or "M.", "nom": nom, "email": email,
        "telephone": (telephone or "").strip(), "actif": 1})


def _copier_contact_dans_lots(contact_id):
    """Recopie civilité, nom, mail et téléphone du contact dans les lots dont il
    est le chargé d'affaires (bordereau, relances)."""
    contact = donnees.un("contacts_entreprise", contact_id)
    if contact is None:
        return
    donnees.changer_tous("lots", {"contact_id": contact_id}, {
        "contact_civ": contact["civ"] or "M.", "contact_nom": contact["nom"],
        "contact_email": contact["email"], "contact_tel": contact["telephone"] or ""})


def update_contact(contact_id, nom, email, civ="M.", telephone=""):
    """Modifie un chargé d'affaires ; la modification est recopiée dans ses lots.
    Renvoie (True, "") ou (False, message)."""
    nom = (nom or "").strip()
    email = (email or "").strip()
    contact = donnees.un("contacts_entreprise", contact_id)
    if contact is None:
        return False, "Contact introuvable."
    erreur = _verifier_contact(contact["entreprise_id"], nom, email, sauf_id=contact_id)
    if erreur:
        return False, erreur
    donnees.changer("contacts_entreprise", contact_id, {
        "civ": civ or "M.", "nom": nom, "email": email, "telephone": (telephone or "").strip()})
    _copier_contact_dans_lots(contact_id)
    return True, ""


def _vider_contact_lot(lot_id):
    """Le lot n'a plus de chargé d'affaires (à désigner)."""
    donnees.changer("lots", lot_id, {"contact_id": None, "contact_nom": "", "contact_email": "",
                                     "contact_tel": ""})


def retirer_contact(contact_id):
    """Retire un chargé d'affaires de la liste. Il n'est pas effacé : les envois
    qu'il a faits gardent son nom et son mail. Les lots dont il était le chargé
    d'affaires en attendent un nouveau."""
    donnees.changer("contacts_entreprise", contact_id, {"actif": 0})
    for lot in donnees.tous("lots", {"contact_id": contact_id}):
        _vider_contact_lot(lot["id"])


def set_lot_contact(lot_id, contact_id):
    """Désigne le chargé d'affaires d'un lot (None = aucun). Le contact doit
    appartenir à l'entreprise titulaire du lot. Appelé depuis la Plateforme visa partenaires ou depuis
    l'Administration : la dernière modification l'emporte.
    Renvoie (True, "") ou (False, message)."""
    lot = get_lot(lot_id)
    if lot is None:
        return False, "Lot introuvable."
    if contact_id is None:
        _vider_contact_lot(lot_id)
    else:
        contact = donnees.un("contacts_entreprise", contact_id)
        if contact is None or not contact["actif"] or contact["entreprise_id"] != lot["entreprise_id"]:
            return False, "Ce contact n'appartient pas à l'entreprise titulaire du lot."
        donnees.changer("lots", lot_id, {"contact_id": contact_id})
        _copier_contact_dans_lots(contact_id)
    return True, ""


def nom_avec_civilite(contact):
    """« M. Marc WEBER » : civilité puis nom d'un chargé d'affaires (par politesse,
    partout où le nom est affiché ou recopié)."""
    if not contact:
        return ""
    return f"{contact.get('civ') or ''} {contact.get('nom') or ''}".strip()


def get_contact_lot(lot_id):
    """Chargé d'affaires (actif) d'un lot : {id, civ, nom, email, telephone}, ou None."""
    lot = get_lot(lot_id)
    if lot is None or not lot["contact_id"]:
        return None
    contact = donnees.un("contacts_entreprise", lot["contact_id"])
    if contact is None or not contact["actif"]:
        return None
    return contact


# ============================================================================
#  6. TRAMES DE VISA (référentiel configurable)
# ============================================================================

def get_trames():
    """Renvoie toutes les trames, triées par nom : docs (liste de textes),
    controles (liste de {n}), keywords (liste)."""
    return donnees.tous("trames", tri="nom")


def trame_names():
    """Renvoie simplement la liste des noms de trames (pour les menus)."""
    noms = []
    for trame in get_trames():
        noms.append(trame["nom"])
    return noms


def get_trame_by_nom(nom):
    """Renvoie la trame portant ce nom, ou None si elle n'existe pas."""
    if not nom:
        return None
    return donnees.premier("trames", {"nom": nom})


def add_trame(nom):
    """Crée une trame vide (l'utilisateur la remplit ensuite dans l'interface).
    Si le nom est déjà pris, un numéro est ajouté. Renvoie le nom retenu."""
    nom_libre = nom
    numero = 2
    while donnees.existe("trames", {"nom": nom_libre}):
        nom_libre = f"{nom} {numero}"
        numero = numero + 1
    donnees.ajouter("trames", {"nom": nom_libre})
    return nom_libre


def duplicate_trame(trame_id):
    """Duplique une trame ("Nom (copie)", "Nom (copie 2)"...)."""
    trame = donnees.un("trames", trame_id)
    if trame is None:
        return
    nouveau_nom = trame["nom"] + " (copie)"
    numero = 2
    while donnees.existe("trames", {"nom": nouveau_nom}):
        nouveau_nom = f"{trame['nom']} (copie {numero})"
        numero = numero + 1
    donnees.ajouter("trames", {"nom": nouveau_nom, "docs": trame["docs"],
                               "controles": trame["controles"], "keywords": trame["keywords"]})


def save_trame(trame_id, nom, docs, controles, keywords=None):
    """Enregistre une trame complète (nom + les trois listes).
    Un renommage est reporté sur les positions et l'historique d'association
    qui utilisaient l'ancien nom. Les trames système ne se renomment pas.
    Renvoie (True, "") ou (False, message)."""
    nom = (nom or "").strip()
    trame = donnees.un("trames", trame_id)
    if trame is None:
        return False, "Trame introuvable."
    ancien_nom = trame["nom"]
    if nom == "":
        return False, "Le nom de la trame ne peut pas être vide."
    if ancien_nom in TRAMES_SYSTEME and nom != ancien_nom:
        return False, f"La trame « {ancien_nom} » est utilisée par l'application et ne peut pas être renommée."
    if nom != ancien_nom and donnees.existe("trames", {"nom": nom}):
        return False, f"Une trame s'appelle déjà « {nom} »."
    donnees.changer("trames", trame_id, {"nom": nom, "docs": list(docs),
                                         "controles": list(controles),
                                         "keywords": list(keywords or [])})
    if nom != ancien_nom:
        donnees.changer_tous("positions", {"famille": ancien_nom}, {"famille": nom})
        donnees.changer_tous("assoc", {"trame": ancien_nom}, {"trame": nom})
    return True, ""


def delete_trame(trame_id):
    """Supprime une trame (sauf trame système). Les positions déjà créées
    conservent leurs listes. Renvoie (True, "") ou (False, message)."""
    trame = donnees.un("trames", trame_id)
    if trame and trame["nom"] in TRAMES_SYSTEME:
        return False, f"La trame « {trame['nom']} » est utilisée par l'application et ne peut pas être supprimée."
    donnees.supprimer("trames", trame_id)
    return True, ""


# ---------- tableau de trames (Excel) ----------
# Une ligne d'en-tête, puis une trame par ligne. Seules les 4 premières colonnes
# sont lues : A = nom de la trame, B = documents attendus, C = points de
# contrôle, D = mots-clés d'association. Dans B, C et D : un élément par ligne
# de la cellule (Alt+Entrée dans Excel). Les colonnes suivantes (aide) sont ignorées.
# Onglet lu : « Trames » s'il existe, sinon le premier.

def _inserer_trame(nom, docs, controles, mots_cles):
    """Ajoute une trame (si son nom n'existe pas déjà). docs, controles et
    mots_cles sont des listes de textes."""
    if donnees.existe("trames", {"nom": nom}):
        return
    points = []
    for libelle in controles:
        points.append({"n": libelle})
    donnees.ajouter("trames", {"nom": nom, "docs": list(docs), "controles": points,
                               "keywords": list(mots_cles)})


def _elements_cellule(valeur):
    """Éléments d'une cellule du tableau : un par ligne, sans espaces superflus
    ni lignes vides. Exemple : "Fiche technique\\nNote de calcul \\n" -> 2 éléments."""
    elements = []
    for ligne in str(valeur or "").splitlines():
        if ligne.strip():
            elements.append(ligne.strip())
    return elements


def lire_trames_excel(source):
    """Lit un tableau de trames (chemin du fichier, ou son contenu en octets).
    Une ligne sans nom est ignorée, ainsi qu'un nom déjà lu plus haut.
    Renvoie une liste de {nom, docs, ctrl, kw} (listes de textes)."""
    if isinstance(source, (bytes, bytearray)):
        source = io.BytesIO(source)
    classeur = load_workbook(source, read_only=True, data_only=True)
    if "Trames" in classeur.sheetnames:
        onglet = classeur["Trames"]
    else:
        onglet = classeur.worksheets[0]
    trames = []
    noms_lus = set()
    numero_ligne = 0
    for ligne in onglet.iter_rows(min_col=1, max_col=4, values_only=True):
        numero_ligne = numero_ligne + 1
        if numero_ligne == 1:
            continue   # ligne d'en-tête
        valeurs = list(ligne) + [None, None, None, None]
        nom = " ".join(str(valeurs[0] or "").split())   # espaces en trop retirés
        if not nom or nom in noms_lus:
            continue
        noms_lus.add(nom)
        trames.append({"nom": nom, "docs": _elements_cellule(valeurs[1]),
                       "ctrl": _elements_cellule(valeurs[2]), "kw": _elements_cellule(valeurs[3])})
    classeur.close()
    return trames


_TRAMES_PAR_DEFAUT = []   # tableau livré, lu une seule fois


def trames_par_defaut():
    """Trames du tableau livré avec l'application (TRAMES_FICHIER), installées
    dans une base neuve. Liste vide si le fichier manque."""
    if not _TRAMES_PAR_DEFAUT and os.path.exists(TRAMES_FICHIER):
        _TRAMES_PAR_DEFAUT.extend(lire_trames_excel(TRAMES_FICHIER))
    return _TRAMES_PAR_DEFAUT


def remplacer_trames(trames):
    """Remplace TOUTES les trames par celles données (voir lire_trames_excel),
    sauf les trames système (« Autre document », « À définir »), conservées.
    Les positions déjà créées gardent leurs pièces attendues, leurs points de
    contrôle et le nom de leur ancienne trame. L'historique des validations
    qui menait à une trame disparue n'est plus proposé (voir suggest_trame).
    Une liste vide ne supprime rien. Renvoie le nombre de trames installées."""
    if not trames:
        return 0
    for trame in donnees.tous("trames"):
        if trame["nom"] not in TRAMES_SYSTEME:
            donnees.supprimer("trames", trame["id"])
    nombre = 0
    for trame in trames:
        if trame["nom"] in TRAMES_SYSTEME:
            continue
        _inserer_trame(trame["nom"], trame["docs"], trame["ctrl"], trame["kw"])
        nombre = nombre + 1
    return nombre


# ============================================================================
#  7. POSITIONS (le coeur de l'outil)
# ============================================================================

def _controles_depuis_trame(trame_obj):
    """Points de contrôle d'une position, générés depuis une trame :
    ni vérifiés, ni sans objet, sans commentaire."""
    controles = []
    for point in trame_obj["controles"]:
        controles.append({"n": point["n"], "v": 0, "so": 0, "c": ""})
    return controles


def _position_depuis_fiche(fiche):
    """Fiche de la base -> position pour l'interface : "att" (pièces attendues
    [{n, s, d}]) et "ctrl" (points de contrôle [{n, v, so, c}])."""
    position = dict(fiche)
    pieces = position.pop("attendus")
    for piece in pieces:
        ancien_statut = piece.get("s")
        piece["s"] = STATUT_MIGRATION.get(ancien_statut, ancien_statut)
    position["att"] = pieces
    position["ctrl"] = position.pop("controles")
    return position


def get_positions(projet, lot_id=None, archive=0):
    """Renvoie les positions d'un projet (et d'un lot si précisé), dans l'ordre.
    - archive=0 (défaut) : les positions ACTIVES, sur lesquelles on travaille.
    - archive=1 : les copies "Anciens visas".
    Chaque position est un dictionnaire avec :
      "att"  : liste des pièces attendues   [{n, s, d}, ...]
      "ctrl" : liste des points de contrôle [{n, v, so, c}, ...]"""
    filtre = {"projet": projet, "archive": int(archive)}
    if lot_id:
        filtre["lot_id"] = lot_id
    resultat = []
    for fiche in donnees.tous("positions", filtre, tri=("ordre", "id")):
        resultat.append(_position_depuis_fiche(fiche))
    return resultat


def get_position(position_id):
    """Renvoie une position (dictionnaire décodé) à partir de son identifiant."""
    fiche = donnees.un("positions", position_id)
    if fiche is None:
        return None
    return _position_depuis_fiche(fiche)


def save_position(position):
    """Enregistre TOUS les champs modifiables d'une position (seuls ceux qui
    ont changé sont écrits dans la base)."""
    donnees.changer("positions", position["id"], {
        "pos": position["pos"], "des": position["des"], "ptype": position["ptype"],
        "famille": position["famille"],
        "marque": position.get("marque") or "", "typeprop": position.get("typeprop") or "",
        "avis": position["avis"], "relance": int(position["relance"]),
        "datevisa": position.get("datevisa") or "", "intitule": position.get("intitule") or "",
        "rem": position.get("rem") or "",
        "attendus": position["att"],
        "export": int(position.get("export", 1)),
        "rem_histo": position.get("rem_histo") or "",
        "controles": position.get("ctrl") or [],
        "marque_moe": position.get("marque_moe") or "",
        "type_moe": position.get("type_moe") or "",
        "mt_verrou": int(position.get("mt_verrou") or 0)})


def add_position(projet, lot_id, pos, des, trame, ordre=999, default_export=1,
                 marque_moe="", type_moe="", mt_verrou=0):
    """Crée une position et renvoie son identifiant. Les pièces attendues et les
    points de contrôle sont générés depuis la trame indiquée (souvent
    "À définir" : rien n'est généré, l'utilisateur valide la trame ensuite).
    - marque_moe / type_moe : proposition du maître d'oeuvre (import DPGF).
    - mt_verrou=1 : ces champs seront affichés grisés dans l'interface."""
    trame_obj = get_trame_by_nom(trame)
    if trame_obj is None:
        trame_obj = {"docs": ["Fiche technique"], "controles": []}

    # Génération des pièces attendues : toutes en "Manquant" au départ.
    pieces = []
    for nom_doc in trame_obj["docs"]:
        pieces.append({"n": nom_doc, "s": "Manquant", "d": ""})

    return donnees.ajouter("positions", {
        "projet": projet, "lot_id": lot_id, "ordre": ordre, "pos": pos, "des": des,
        "ptype": type_of(trame), "famille": trame, "avis": "MQ", "relance": 1,
        "attendus": pieces, "export": int(default_export),
        "controles": _controles_depuis_trame(trame_obj),
        "marque_moe": marque_moe or "", "type_moe": type_moe or "",
        "mt_verrou": int(mt_verrou), "archive": 0})


def delete_position(position_id):
    """Supprime une position, ses références de fichiers et ses rappels
    (le contenu des fichiers reste stocké : aucune destruction de pièce)."""
    donnees.supprimer("positions", position_id)
    donnees.supprimer_tous("fichiers", {"position_id": position_id})
    donnees.supprimer_tous("rappels_sb", {"position_id": position_id})


def set_relance_bulk(projet, lot_id, liste_avis=None, valeur=1):
    """Coche (valeur=1) ou décoche (0) la case "Relance" en masse.
    - liste_avis : ex. ["MQ","REF"] pour ne toucher que ces avis ;
      None = toutes les positions du lot."""
    filtre = {"projet": projet, "lot_id": lot_id}
    if liste_avis:
        filtre["avis"] = donnees.Dans(liste_avis)
    donnees.changer_tous("positions", filtre, {"relance": int(valeur)})


def set_export_bulk(projet, lot_id, valeur=1):
    """Coche/décoche la case "Export" (bordereau) sur toutes les positions du lot."""
    donnees.changer_tous("positions", {"projet": projet, "lot_id": lot_id}, {"export": int(valeur)})


def archive_position(position_id):
    """Bouton "Nouveau visa" : dépose une COPIE figée de la position dans
    l'onglet "Anciens visas" (archive=1). La position d'origine reste active
    pour le cycle de visa suivant. Les références de fichiers sont dupliquées
    (le contenu stocké est partagé, rien n'est copié deux fois).
    La copie retient le bordereau du visa archivé (visa_bordereau_id) s'il a
    été émis : son n° s'affiche dans « Anciens visas ».
    Renvoie l'identifiant de la copie (ou None si la position n'existe pas)."""
    source = donnees.un("positions", position_id)
    if source is None:
        return None
    bordereau = _visa_emis(position_id, source["lot_id"])
    copie = {}
    for champ in ("projet", "lot_id", "ordre", "pos", "des", "ptype", "famille", "marque",
                  "typeprop", "avis", "datevisa", "intitule", "rem", "attendus", "rem_histo",
                  "controles", "marque_moe", "type_moe", "mt_verrou"):
        copie[champ] = source[champ]
    copie["relance"] = 0
    copie["export"] = 0
    copie["archive"] = 1
    copie["visa_bordereau_id"] = bordereau["id"] if bordereau else None
    copie["origine_id"] = position_id
    copie_id = donnees.ajouter("positions", copie)
    for fichier in donnees.tous("fichiers", {"position_id": position_id}, tri="id"):
        champs = dict(fichier)
        del champs["id"]
        champs["position_id"] = copie_id
        donnees.ajouter("fichiers", champs)
    return copie_id


# ============================================================================
#  8. ASSOCIATION AUTOMATIQUE POSITION -> TRAME
# ============================================================================

def _norm(texte):
    """Normalise un texte pour comparaison : minuscules et sans accents.
    Exemple : "Régulation GTB" -> "regulation gtb"."""
    texte_decompose = unicodedata.normalize("NFD", (texte or "").lower())
    resultat = ""
    for caractere in texte_decompose:
        if unicodedata.category(caractere) != "Mn":  # "Mn" = les accents
            resultat = resultat + caractere
    return resultat


ASSOC_MAX = 500   # validations de trame gardées pour l'apprentissage


def record_assoc(designation, nom_trame):
    """Mémorise une validation de trame (apprentissage). La prochaine fois
    qu'une désignation SIMILAIRE apparaîtra, cette trame sera proposée."""
    donnees.ajouter("assoc", {"des": _norm(designation), "trame": nom_trame,
                              "date": dt.date.today().isoformat()})
    # Seules les 500 dernières validations servent : les plus anciennes sont retirées.
    validations = donnees.tous("assoc", tri="id")
    for ancienne in validations[:-ASSOC_MAX]:
        donnees.supprimer("assoc", ancienne["id"])


def suggest_trame(designation):
    """Propose la trame la plus adaptée à une désignation, en trois étapes :
      1. HISTORIQUE : une désignation déjà validée qui ressemble (>= 72 %) ?
      2. MOTS-CLÉS  : les mots-clés configurés sur chaque trame.
      3. REPLI      : "Autre document".
    Renvoie le nom de la trame proposée."""
    designation_normalisee = _norm(designation)

    # --- Étape 1 : recherche dans l'historique des validations ---
    historique = donnees.tous("assoc", tri="id")
    historique.reverse()          # la plus récente d'abord
    noms_existants = set(trame_names())
    meilleure_trame_historique = None
    meilleur_score_historique = 0.0
    for entree in historique:
        if entree["trame"] not in noms_existants:
            continue   # trame supprimée ou remplacée depuis : plus proposée
        # ratio() renvoie un score de ressemblance entre 0 et 1.
        score = difflib.SequenceMatcher(None, designation_normalisee, entree["des"]).ratio()
        if score > meilleur_score_historique:
            meilleur_score_historique = score
            meilleure_trame_historique = entree["trame"]
    if meilleure_trame_historique is not None and meilleur_score_historique >= 0.72:
        return meilleure_trame_historique

    # --- Étape 2 : mots-clés des trames ---
    meilleure_trame_mots_cles = None
    meilleur_score_mots_cles = 0.0
    for trame in get_trames():
        score_trame = 0.0
        for mot_cle in trame["keywords"]:
            mot_normalise = _norm(mot_cle)
            if mot_normalise and mot_normalise in designation_normalisee:
                # Le mot-clé est contenu dans la désignation : score fort.
                # Un mot-clé plus long est plus discriminant, donc mieux noté.
                bonus_longueur = 0.1 * len(mot_normalise) / max(len(designation_normalisee), 1)
                score_candidat = 0.9 + bonus_longueur
            else:
                # Sinon : simple ressemblance globale, plafonnée à 0.8.
                score_candidat = difflib.SequenceMatcher(
                    None, designation_normalisee, mot_normalise).ratio() * 0.8
            if score_candidat > score_trame:
                score_trame = score_candidat
        # Le nom de la trame lui-même compte comme un mot-clé : contenu dans la
        # désignation, il l'emporte sur un mot-clé plus court d'une autre trame
        # (« Régulateur d'eau électrochimique » plutôt que « régulateur »).
        nom_normalise = _norm(trame["nom"])
        if nom_normalise and nom_normalise in designation_normalisee:
            score_nom = 0.9 + 0.1 * len(nom_normalise) / max(len(designation_normalisee), 1)
            if score_nom > score_trame:
                score_trame = score_nom
        if score_trame > meilleur_score_mots_cles:
            meilleur_score_mots_cles = score_trame
            meilleure_trame_mots_cles = trame["nom"]
    if meilleure_trame_mots_cles is not None and meilleur_score_mots_cles >= 0.45:
        return meilleure_trame_mots_cles

    # --- Étape 3 : repli ---
    if meilleure_trame_historique is not None:
        return meilleure_trame_historique
    return TRAME_AUTRE


def apply_trame(position, nom_trame):
    """Applique une trame à une position :
    - les pièces attendues sont générées SEULEMENT si la liste est vide
      (on ne détruit jamais des statuts déjà saisis) ;
    - les points de contrôle sont (re)générés depuis la trame ;
    - la famille et le type de document sont mis à jour.
    La position est enregistrée en base à la fin."""
    trame_obj = get_trame_by_nom(nom_trame)
    if trame_obj is None:
        trame_obj = {"docs": [], "controles": []}
    position["famille"] = nom_trame
    position["ptype"] = type_of(nom_trame)
    if not position.get("att"):
        pieces = []
        for nom_doc in trame_obj["docs"]:
            pieces.append({"n": nom_doc, "s": "Manquant", "d": ""})
        position["att"] = pieces
    position["ctrl"] = _controles_depuis_trame(trame_obj)
    save_position(position)


# ============================================================================
#  9. RELANCES TITULAIRE (journal, fréquence, mail groupé)
# ============================================================================

def log_relance(projet, lot_id, niveau, references, date=None):
    """Ajoute une entrée au journal des relances (appelée quand le brouillon
    .eml est généré). 'references' = liste des positions relancées."""
    donnees.ajouter("relances", {"projet": projet, "lot_id": lot_id,
                                 "date": date or dt.date.today().isoformat(), "niveau": niveau,
                                 "nb_positions": len(references), "positions": list(references)})


def get_relances(projet, lot_id):
    """Renvoie le journal des relances d'un lot, la plus récente en premier."""
    relances = donnees.tous("relances", {"projet": projet, "lot_id": lot_id}, tri=("date", "id"))
    relances.reverse()
    return relances


def update_last_relance_date(lot_id, date_iso):
    """Corrige la date de la DERNIÈRE relance du lot (éditable au dashboard)."""
    relances = donnees.tous("relances", {"lot_id": lot_id}, tri=("date", "id"))
    if relances:
        donnees.changer("relances", relances[-1]["id"], {"date": date_iso})


def positions_a_relancer(positions):
    """Positions qui justifient une relance du titulaire (MQ, VAOB, REF)."""
    resultat = []
    for position in positions:
        if position["avis"] in ("MQ", "VAOB", "REF"):
            resultat.append(position)
    return resultat


def copies_pour_relance(positions):
    """Copies des positions d'un lot prêtes pour build_eml, pour le bouton
    « Relancer » du Dashboard : la case « Relance » est cochée sur toutes les
    positions MQ / VAOB / REF et décochée ailleurs, quel que soit son état
    enregistré. Les positions d'origine ne sont pas modifiées."""
    copies = []
    for position in positions:
        copie = dict(position)
        if position["avis"] in ("MQ", "VAOB", "REF"):
            copie["relance"] = 1
        else:
            copie["relance"] = 0
        copies.append(copie)
    return copies


def relance_status(projet, lot, positions):
    """Calcule l'état de relance d'un lot. Renvoie un tuple de 4 valeurs :
      (relance_a_faire : booléen,
       date_derniere   : texte ISO ou None,
       date_prochaine  : texte ISO ou None,
       nb_candidates   : nombre de positions en MQ/VAOB/REF)."""
    candidates = positions_a_relancer(positions)
    historique = get_relances(projet, lot["id"])
    if historique:
        date_derniere = historique[0]["date"]
    else:
        date_derniere = None

    if len(candidates) == 0:
        return (False, date_derniere, None, 0)
    if date_derniere is None:
        # Jamais relancé alors qu'il y a des candidates : relance à faire.
        return (True, None, None, len(candidates))
    frequence_jours = int(lot.get("freq_jours") or FREQ_RELANCE)
    date_prochaine = dt.date.fromisoformat(date_derniere) + dt.timedelta(days=frequence_jours)
    relance_a_faire = dt.date.today() >= date_prochaine
    return (relance_a_faire, date_derniere, date_prochaine.isoformat(), len(candidates))


def _grouped_lines(positions):
    """Prépare les lignes du mail de relance, groupées par nature d'avis :
    MQ (à fournir), VAOB (à corriger), REF (à re-soumettre)."""
    groupes = {"MQ": [], "VAOB": [], "REF": [], "AUTRE": []}
    for position in positions:
        if not position["relance"]:
            continue  # Seules les positions cochées "Relance" sont concernées.
        reference = (position.get("pos") or "").strip()
        if reference:
            prefixe = reference + " — "
        else:
            prefixe = ""
        if position["avis"] == "MQ":
            # Pour un MQ, on liste les pièces non reçues.
            pieces_manquantes = []
            for piece in position["att"]:
                if piece["s"] not in STATUTS_FOURNIS:
                    pieces_manquantes.append(piece["n"])
            detail = ", ".join(pieces_manquantes)
            if detail == "":
                detail = "pièces à fournir"
            groupes["MQ"].append(f"{prefixe}{position['des']} : {detail}")
        elif position["avis"] == "VAOB":
            remarque = (position.get("rem") or "").strip()
            if remarque == "":
                remarque = "voir observations du bordereau"
            groupes["VAOB"].append(f"{prefixe}{position['des']} : {remarque}")
        elif position["avis"] == "REF":
            remarque = (position.get("rem") or "").strip()
            if remarque == "":
                remarque = "document refusé"
            groupes["REF"].append(f"{prefixe}{position['des']} : {remarque}")
        else:
            groupes["AUTRE"].append(f"{prefixe}{position['des']}")
    return groupes


def _entete_mail(texte):
    """Valeur d'un en-tête de mail (To, Subject) sur UNE ligne : un retour à la
    ligne glissé dans un nom ou un mail ajouterait des en-têtes (ex. « Bcc »)."""
    return " ".join(str(texte or "").split())


def build_eml(projet, lot, positions):
    """Construit le brouillon de mail de relance (.eml, prêt à ouvrir dans
    Outlook). Le corps est structuré en trois sections MQ / VAOB / REF.
    Pas de formule de politesse ni de signature : Outlook ajoute celle de
    l'utilisateur. Renvoie le contenu du fichier en octets."""
    groupes = _grouped_lines(positions)
    civilite = lot.get("contact_civ") or "M."
    nom_contact = lot.get("contact_nom") or ""
    email_contact = lot.get("contact_email") or ""
    libelle = libelle_lot(lot)

    # --- Construction des sections, seulement si elles ont du contenu ---
    sections = []
    if groupes["MQ"]:
        lignes_puces = []
        for ligne in groupes["MQ"]:
            lignes_puces.append("   \u2022  " + ligne)
        sections.append("1. PIÈCES MANQUANTES À FOURNIR (avis MQ)\n" + "\n".join(lignes_puces))
    if groupes["VAOB"]:
        lignes_puces = []
        for ligne in groupes["VAOB"]:
            lignes_puces.append("   \u2022  " + ligne)
        sections.append(
            "2. DOCUMENTS À CORRIGER — OBSERVATIONS BLOQUANTES (avis VAOB)\n"
            "Les documents suivants ont été visés avec observations bloquantes ; "
            "une nouvelle diffusion intégrant les corrections est attendue :\n"
            + "\n".join(lignes_puces))
    if groupes["REF"]:
        lignes_puces = []
        for ligne in groupes["REF"]:
            lignes_puces.append("   \u2022  " + ligne)
        sections.append(
            "3. DOCUMENTS REFUSÉS — NOUVELLE SOUMISSION REQUISE (avis REF)\n"
            "Les documents suivants ont été refusés ; ils doivent faire l'objet "
            "d'une nouvelle soumission complète :\n" + "\n".join(lignes_puces))
    if groupes["AUTRE"]:
        lignes_puces = []
        for ligne in groupes["AUTRE"]:
            lignes_puces.append("   \u2022  " + ligne)
        sections.append("AUTRES POSITIONS SIGNALÉES\n" + "\n".join(lignes_puces))

    # --- Assemblage du corps du mail ---
    corps_sections = "\n\n".join(sections)
    if nom_contact:
        nom_court = nom_contact.split()[-1]  # "Thomas BERNARD" -> "BERNARD"
    else:
        nom_court = ""
    corps = (
        f"Bonjour {civilite} {nom_court},\n\n"
        f"Dans le cadre du suivi des visas du {libelle} de l'opération {projet['nom']}, "
        f"nous attirons votre attention sur les positions suivantes :\n\n"
        f"{corps_sections}\n\n"
        "Nous vous remercions de nous transmettre ces éléments dans les meilleurs délais.\n")
    sujet = f"{projet['nom']} — {libelle} — Relance visas — Pièces en attente / à corriger"
    # "X-Unsent: 1" indique à Outlook d'ouvrir le mail en mode brouillon.
    contenu_eml = (f"To: {_entete_mail(email_contact)}\r\nSubject: {_entete_mail(sujet)}\r\nX-Unsent: 1\r\n"
                   f"Content-Type: text/plain; charset=utf-8\r\n\r\n{corps}")
    return contenu_eml.encode("utf-8")


# ============================================================================
#  10. RAPPELS DE VISA SOLARES BAUEN
# ----------------------------------------------------------------------------
#  Quand le titulaire dépose un document, c'est à NOUS de le viser : un
#  rappel s'ouvre automatiquement avec une échéance « à viser avant le »
#  (date du dépôt + délai du lot, 10 jours ouvrés par défaut). Il reste
#  ouvert jusqu'à l'émission du bordereau.
#  Un nouveau dépôt sur une position qui a déjà un rappel ouvert s'ajoute à
#  ce rappel, sans repousser l'échéance.
#  Dépôt sur la Plateforme visa partenaires : le compteur démarre à l'envoi.
#  Tant que la ligne n'est pas traitée, il est calculé à partir de cette ligne
#  (voir _rappels_avant_transfert) : le transfert le remplace par un vrai
#  rappel à la même date ; le refus l'arrête, et un nouvel envoi repart de zéro.
# ============================================================================

def ouvrir_rappel_sb(projet, lot, position_id, noms_fichiers, date_depot=None):
    """Ouvre (ou complète) le rappel de visa d'une position.
    - date_depot : date ISO du dépôt (aujourd'hui par défaut).
    Renvoie l'identifiant du rappel."""
    if date_depot is None:
        date_depot = dt.date.today().isoformat()
    existant = donnees.premier("rappels_sb", {"position_id": position_id, "cloture": 0})
    if existant:
        deja = list(existant["fichiers"])
        for nom in noms_fichiers:
            if nom not in deja:
                deja.append(nom)
        donnees.changer("rappels_sb", existant["id"], {"fichiers": deja})
        return existant["id"]
    delai = int(lot.get("delai_visa_sb") or DELAI_VISA_SB)
    echeance = calendrier.ajouter_jours_ouvres(dt.date.fromisoformat(date_depot), delai)
    return donnees.ajouter("rappels_sb", {
        "projet": projet, "lot_id": lot["id"], "position_id": position_id,
        "date_depot": date_depot, "echeance": echeance.isoformat(),
        "fichiers": list(noms_fichiers), "cloture": 0})


def cloturer_rappel_sb(rappel_id, date_cloture=None):
    """Clôture d'un rappel : le document a été visé (voir aussi emettre_bordereau)."""
    donnees.changer("rappels_sb", rappel_id, {"cloture": 1,
                                              "date_cloture": date_cloture or dt.date.today().isoformat()})


def rappel_ouvert(position_id):
    """Rappel ouvert d'une position (dictionnaire) ou None."""
    for rappel in get_rappels_sb(position_id=position_id):
        return rappel
    return None


def _rappels_avant_transfert(projet=None, lot_id=None, position_id=None):
    """Rappels des lignes de dépôt qui attendent leur transfert : échéance = date
    d'envoi + délai du lot. Rien n'est enregistré : une ligne refusée disparaît.
    Une position n'a qu'un rappel : si elle en a déjà un ouvert, il est gardé, et
    entre deux envois en attente c'est le plus ancien qui compte."""
    filtre_depots = {}
    if projet:
        filtre_depots["projet"] = projet
    if lot_id:
        filtre_depots["lot_id"] = lot_id
    depots_par_id = {}
    for depot in donnees.tous("depots", filtre_depots):
        depots_par_id[depot["id"]] = depot
    if not depots_par_id:
        return []
    filtre_lignes = {"statut": LIGNE_TRANSMISE, "depot_id": donnees.Dans(list(depots_par_id))}
    if position_id:
        filtre_lignes["position_id"] = position_id
    lignes = donnees.tous("depot_lignes", filtre_lignes)
    for ligne in lignes:
        ligne["date_envoi"] = depots_par_id[ligne["depot_id"]]["date_envoi"]
        ligne["lot_id"] = depots_par_id[ligne["depot_id"]]["lot_id"]
        ligne["projet"] = depots_par_id[ligne["depot_id"]]["projet"]
    lignes.sort(key=lambda ligne: (ligne["date_envoi"], ligne["id"]))
    # Positions concernées (pour la référence et la désignation).
    ids_positions = []
    for ligne in lignes:
        if ligne["position_id"]:
            ids_positions.append(ligne["position_id"])
    positions_par_id = {}
    for position in donnees.tous("positions", {"id": donnees.Dans(ids_positions)}):
        positions_par_id[position["id"]] = position
    positions_vues = set()
    for rappel in donnees.tous("rappels_sb", {"cloture": 0}):
        positions_vues.add(rappel["position_id"])
    rappels = []
    delais_des_lots = {}
    for ligne in lignes:
        if ligne["lot_id"] not in delais_des_lots:
            lot = get_lot(ligne["lot_id"])
            delais_des_lots[ligne["lot_id"]] = lot["delai_visa_sb"] if lot else None
        if delais_des_lots[ligne["lot_id"]] is None:
            continue   # lot supprimé
        position = None
        if ligne["position_id"]:
            position = positions_par_id.get(ligne["position_id"])
            # Position supprimée ou archivée : seule la page Dépôts reçus peut encore traiter la ligne.
            if position is None or position["archive"] or ligne["position_id"] in positions_vues:
                continue
            positions_vues.add(ligne["position_id"])
        date_depot = ligne["date_envoi"][:10]
        delai = int(delais_des_lots[ligne["lot_id"]] or DELAI_VISA_SB)
        echeance = calendrier.ajouter_jours_ouvres(dt.date.fromisoformat(date_depot), delai)
        noms_fichiers = []
        for fichier in _fichiers_ligne_depot(ligne["id"]):
            noms_fichiers.append(fichier["nom"])
        rappel = {"id": None, "projet": ligne["projet"], "lot_id": ligne["lot_id"],
                  "position_id": ligne["position_id"], "date_depot": date_depot,
                  "echeance": echeance.isoformat(), "fichiers": noms_fichiers,
                  "cloture": 0, "date_cloture": None, "avant_transfert": True,
                  "pos": position["pos"] if position else "", "des": position["des"] if position else "",
                  "ptype": position["ptype"] if position else ""}
        if not ligne["position_id"]:
            # Document non prévu : référence et désignation saisies par l'entreprise.
            rappel["pos"] = ligne["libre_pos"] or ""
            rappel["des"] = ligne["libre_des"] or ""
            rappel["ptype"] = ligne["libre_type"] or LIBRE_CCTP
        rappels.append(rappel)
    return rappels


def get_rappels_sb(projet=None, lot_id=None, position_id=None, ouverts_seulement=True):
    """Liste des rappels de visa, échéance la plus proche en premier.
    Chaque rappel est complété par la position (pos, des, ptype) et son état :
      "jours_restants" : jours ouvrés avant l'échéance (négatif = retard)
      "niveau"         : "retard", "proche" (≤ 2 jours ouvrés) ou "ok"
      "avant_transfert": True si le dépôt attend encore son transfert (voir
                         _rappels_avant_transfert ; position_id vide si le
                         document n'était pas prévu)."""
    filtre = {}
    if ouverts_seulement:
        filtre["cloture"] = 0
    if projet:
        filtre["projet"] = projet
    if lot_id:
        filtre["lot_id"] = lot_id
    if position_id:
        filtre["position_id"] = position_id
    rappels = donnees.tous("rappels_sb", filtre, tri=("echeance", "id"))
    # Référence, désignation et type de la position de chaque rappel.
    ids_positions = []
    for rappel in rappels:
        ids_positions.append(rappel["position_id"])
    positions_par_id = {}
    for position in donnees.tous("positions", {"id": donnees.Dans(ids_positions)}):
        positions_par_id[position["id"]] = position
    for rappel in rappels:
        position = positions_par_id.get(rappel["position_id"])
        rappel["pos"] = position["pos"] if position else None
        rappel["des"] = position["des"] if position else None
        rappel["ptype"] = position["ptype"] if position else None
        rappel["avant_transfert"] = False
    rappels.extend(_rappels_avant_transfert(projet, lot_id, position_id))
    rappels.sort(key=lambda rappel: rappel["echeance"])   # ordre conservé à échéance égale
    aujourd_hui = dt.date.today()
    resultat = []
    for rappel in rappels:
        restants = calendrier.jours_ouvres_restants(
            aujourd_hui, dt.date.fromisoformat(rappel["echeance"]))
        rappel["jours_restants"] = restants
        if restants < 0:
            rappel["niveau"] = "retard"
        elif restants <= 2:
            rappel["niveau"] = "proche"
        else:
            rappel["niveau"] = "ok"
        resultat.append(rappel)
    return resultat


# ============================================================================
#  11. IMPORT DPGF (annexe marque/type du CCTP)
# ============================================================================

def lire_dpgf(contenu_fichier):
    """Lit l'annexe marque/type (fichier Excel). Renvoie deux listes :
      - retenues : tuples (référence, désignation, marque_MOE, type_MOE) ;
      - ecartees : tuples (référence, désignation) des lignes dont la
        référence n'est pas une numérotation (titres de chapitre...).
    Structure attendue du fichier :
      colonne 1 = référence CCTP        colonne 2 = désignation
      colonnes 3-4 = proposition du soumissionnaire (ignorées à l'import)
      colonnes 5-6 = proposition du Maître d'oeuvre (marque / type et référence)
    Les lignes sans référence ou sans désignation sont ignorées sans être listées."""
    classeur = load_workbook(io.BytesIO(contenu_fichier), data_only=True)
    feuille = classeur[classeur.sheetnames[0]]
    retenues = []
    ecartees = []
    for numero_ligne in range(1, feuille.max_row + 1):
        reference = feuille.cell(numero_ligne, 1).value
        designation = feuille.cell(numero_ligne, 2).value
        marque_moe = feuille.cell(numero_ligne, 5).value
        type_moe = feuille.cell(numero_ligne, 6).value
        # Filtre : il faut une référence ET une désignation.
        if not reference or not designation:
            continue
        reference_texte = str(reference).strip()
        designation_texte = str(designation).strip()
        # La référence doit être une numérotation (ex. "3.1.2" oui, "CHAPITRE 3" non).
        if not REF_POSITION.match(reference_texte):
            ecartees.append((reference_texte, designation_texte))
            continue
        # Les valeurs MOE peuvent être vides : on renvoie alors "".
        marque_moe = str(marque_moe).strip() if marque_moe else ""
        type_moe = str(type_moe).strip() if type_moe else ""
        retenues.append((reference_texte, designation_texte, marque_moe, type_moe))
    return retenues, ecartees


def import_dpgf(contenu_fichier):
    """Lignes de positions retenues de l'annexe marque/type (voir lire_dpgf)."""
    return lire_dpgf(contenu_fichier)[0]


def feuilles_dpgf(lignes):
    """Retire les sous-titres de section : une référence "3" est un sous-titre
    si une référence "3.1" (ou "3.x...") existe aussi dans le fichier."""
    toutes_refs = []
    for ligne in lignes:
        toutes_refs.append(ligne[0])
    resultat = []
    for ligne in lignes:
        est_sous_titre = False
        for autre in toutes_refs:
            if autre != ligne[0] and autre.startswith(ligne[0] + "."):
                est_sous_titre = True
                break
        if not est_sous_titre:
            resultat.append(ligne)
    return resultat


# ============================================================================
#  12. FICHIERS PDF (contenu stocké via stockage.py)
# ============================================================================

def _san(segment, longueur_max=80):
    """Assainit un texte pour en faire un nom de fichier valide :
    remplace les caractères interdits par "_" et limite la longueur."""
    texte = re.sub(r'[\\/:*?"<>|]+', "_", (segment or "").strip())
    texte = texte[:longueur_max].rstrip(" .")
    if texte == "":
        texte = "SANS-REF"
    return texte


def _san_file(nom_fichier):
    """Assainit un nom de fichier en conservant son extension (en minuscules)."""
    base, extension = os.path.splitext(nom_fichier or "document.pdf")
    return _san(base, 120) + extension.lower()


def next_version(position_id, nom_fichier):
    """Numéro de version suivant pour un même nom de fichier sur une position."""
    version_max = 0
    for fichier in donnees.tous("fichiers", {"position_id": position_id, "nom": nom_fichier}):
        if fichier["indice"] > version_max:
            version_max = fichier["indice"]
    return version_max + 1


def save_fichier(projet, lot, position, nom_original, contenu, attendu=None,
                 date_depot=None):
    """Enregistre un PDF déposé sur une position :
      1. range son contenu via stockage.py ;
      2. journalise le fichier en base (avec numéro de version) ;
      3. ouvre (ou complète) le rappel de visa côté Solares Bauen.
    'attendu' = texte JSON de la liste des attendus rattachés (ou None).
    Renvoie un dictionnaire : {ok, version, nom, rappel_id}, ou {ok: False,
    nom, message} si le serveur de fichiers a refusé le fichier."""
    nom_propre = _san_file(nom_original)
    version = next_version(position["id"], nom_propre)
    if date_depot is None:
        date_depot = dt.date.today().isoformat()
    try:
        reference = stockage.enregistrer(contenu, nom_propre, (projet["code"], "documents"))
    except stockage.ErreurStockage as erreur:
        return {"ok": False, "nom": nom_propre, "message": str(erreur)}
    _ajouter_version_fichier(position["id"], attendu, nom_propre, version, date_depot,
                             len(contenu), reference)
    rappel_id = ouvrir_rappel_sb(projet["code"], lot, position["id"], [nom_propre], date_depot)
    return {"ok": True, "version": version, "nom": nom_propre, "rappel_id": rappel_id}


def _ajouter_version_fichier(position_id, attendu, nom, version, date_upload, taille, reference):
    """Inscrit un fichier (déjà rangé par stockage.py) dans les Documents d'une
    position ; ses versions précédentes ne sont plus « courantes »."""
    donnees.changer_tous("fichiers", {"position_id": position_id, "nom": nom}, {"courant": 0})
    donnees.ajouter("fichiers", {"position_id": position_id, "attendu": attendu or "", "nom": nom,
                                 "indice": version, "courant": 1, "date_upload": date_upload,
                                 "taille": taille, "contenu_id": reference})


def marquer_a_verifier(position, noms_attendus=None, date_reception=None):
    """Après un dépôt, passe des pièces attendues en « À vérifier » (avec la
    date de réception, aujourd'hui par défaut) :
      - noms_attendus fournis : seulement ces pièces ;
      - sinon : toutes les pièces pas encore « Reçu et ok ».
    Une pièce déjà « Reçu et ok » n'est jamais rétrogradée. Ne sauvegarde pas."""
    if date_reception is None:
        date_reception = dt.date.today().isoformat()
    for piece in position["att"]:
        if piece["s"] == "Reçu et ok":
            continue
        if noms_attendus and piece["n"] not in noms_attendus:
            continue
        piece["s"] = STATUT_A_VERIFIER
        piece["d"] = piece.get("d") or date_reception


def get_fichiers(position_id):
    """Liste les fichiers d'une position (par nom, la version la plus récente d'abord)."""
    fichiers = donnees.tous("fichiers", {"position_id": position_id})
    for fichier in fichiers:
        fichier["version"] = fichier["indice"]
    fichiers.sort(key=lambda fichier: (fichier["nom"], -fichier["version"]))
    return fichiers


def delete_fichier(fichier_id):
    """Retire un fichier de la liste (son contenu reste stocké : on ne
    détruit jamais une pièce depuis l'application)."""
    donnees.supprimer("fichiers", fichier_id)


def read_fichier(fichier):
    """Renvoie le contenu (octets) d'un fichier de la liste, ou None s'il est introuvable."""
    if fichier.get("contenu_id"):
        return stockage.lire(fichier["contenu_id"])
    return None


# ============================================================================
#  13. EXPORTS (bordereau Excel + PDF, statut des visas)
# ============================================================================

def compose_attendus(pieces):
    """Compose le texte de la colonne "Pièces attendues / statut" du bordereau.
    Exemple : "[reçu] Fiche technique · [manquant] Courbe pompe"."""
    morceaux = []
    for piece in pieces:
        etiquette = TAG.get(piece["s"], "")
        morceaux.append((etiquette + " " + piece["n"]).strip())
    if len(morceaux) == 0:
        return "—"
    return " · ".join(morceaux)


def last_recu(pieces):
    """Renvoie la date (ISO) de la pièce reçue (ou à vérifier) la plus récente, ou ""."""
    dates = []
    for piece in pieces:
        if piece["s"] in STATUTS_FOURNIS and piece.get("d"):
            dates.append(piece["d"])
    if len(dates) == 0:
        return ""
    return max(dates)


def _date(texte_iso):
    """Convertit "2026-07-08" en objet date (pour qu'Excel le formate en date).
    Renvoie None si le texte est vide ou invalide."""
    if not texte_iso:
        return None
    try:
        annee, mois, jour = str(texte_iso).split("-")
        return dt.date(int(annee), int(mois), int(jour))
    except (ValueError, TypeError):
        return None


def _ensure_rows(feuille, ligne_depart, lignes_gabarit, lignes_necessaires,
                 nb_colonnes, ligne_modele):
    """Le gabarit officiel ne prévoit qu'un petit nombre de lignes de données.
    S'il en faut davantage, on INSÈRE de vraies lignes (insert_rows) puis :
      1. on décale nous-mêmes les cellules fusionnées et les hauteurs de ligne
         situées en dessous (légende du bas) : openpyxl ne le fait pas ;
      2. on copie sur les nouvelles lignes le style, la hauteur et les
         fusions de la ligne modèle (ex. A:C, H:I, K:M de l'onglet Plans)."""
    from copy import copy as copier_style
    if lignes_necessaires <= lignes_gabarit:
        return  # Le gabarit suffit : rien à insérer.
    lignes_a_ajouter = lignes_necessaires - lignes_gabarit
    position_insertion = ligne_depart + lignes_gabarit

    # Hauteurs des lignes du bas, notées AVANT l'insertion.
    hauteurs_du_bas = {}
    for numero_ligne in range(position_insertion, feuille.max_row + 1):
        hauteurs_du_bas[numero_ligne] = feuille.row_dimensions[numero_ligne].height
    # Fusions de la ligne modèle, à reproduire sur les nouvelles lignes.
    fusions_modele = []
    for fusion in feuille.merged_cells.ranges:
        if fusion.min_row == ligne_modele and fusion.max_row == ligne_modele:
            fusions_modele.append((fusion.min_col, fusion.max_col))

    feuille.insert_rows(position_insertion, amount=lignes_a_ajouter)

    # 1. Décalage des fusions et des hauteurs situées sous le point d'insertion.
    for fusion in feuille.merged_cells.ranges:
        if fusion.min_row >= position_insertion:
            fusion.shift(row_shift=lignes_a_ajouter)
    for numero_ligne, hauteur in hauteurs_du_bas.items():
        feuille.row_dimensions[numero_ligne + lignes_a_ajouter].height = hauteur

    # 2. Nouvelles lignes : style, hauteur et fusions de la ligne modèle.
    for indice in range(lignes_a_ajouter):
        numero_ligne = position_insertion + indice
        for numero_colonne in range(1, nb_colonnes + 1):
            cellule_modele = feuille.cell(ligne_modele, numero_colonne)
            cellule_cible = feuille.cell(numero_ligne, numero_colonne)
            cellule_cible._style = copier_style(cellule_modele._style)
        feuille.row_dimensions[numero_ligne].height = feuille.row_dimensions[ligne_modele].height
        for colonne_debut, colonne_fin in fusions_modele:
            feuille.merge_cells(start_row=numero_ligne, start_column=colonne_debut,
                                end_row=numero_ligne, end_column=colonne_fin)

    # 3. Mise en page : zone d'impression, sauts de page et couleurs des avis.
    _decaler_mise_en_page(feuille, position_insertion, lignes_a_ajouter)


def _decaler_mise_en_page(feuille, position_insertion, lignes_a_ajouter):
    """Après l'insertion de lignes, openpyxl ne met pas à jour la mise en page :
      - la zone d'impression garde son ancienne fin (la légende était coupée) ;
      - les sauts de page manuels restent au même numéro de ligne ;
      - la mise en forme conditionnelle (couleur des avis) ne couvre que les
        lignes de données du gabarit.
    On corrige ces trois points ici."""
    # Zone d'impression : on recule sa dernière ligne.
    if feuille.print_area:
        zone = feuille.print_area.split("!")[-1].replace("$", "")
        plage = CellRange(zone)
        if plage.max_row >= position_insertion:
            plage.expand(down=lignes_a_ajouter)
        feuille.print_area = plage.coord

    # Sauts de page situés sous le point d'insertion : décalés eux aussi.
    anciens_sauts = list(feuille.row_breaks.brk)
    feuille.row_breaks = RowBreak()
    for saut in anciens_sauts:
        numero = saut.id
        if numero >= position_insertion:
            numero = numero + lignes_a_ajouter
        feuille.row_breaks.append(Break(id=numero))

    # Mise en forme conditionnelle : une plage qui finit juste au-dessus du point
    # d'insertion (les lignes de données) est agrandie ; une plage située en
    # dessous est décalée.
    anciennes_regles = []
    for mise_en_forme in feuille.conditional_formatting:
        for regle in mise_en_forme.rules:
            anciennes_regles.append((mise_en_forme.sqref, regle))
    feuille.conditional_formatting = ConditionalFormattingList()
    for plages, regle in anciennes_regles:
        nouvelles_plages = []
        for plage in plages.ranges:
            plage = CellRange(plage.coord)
            if plage.min_row >= position_insertion:
                plage.shift(row_shift=lignes_a_ajouter)
            elif plage.max_row >= position_insertion - 1:
                plage.expand(down=lignes_a_ajouter)
            nouvelles_plages.append(plage.coord)
        feuille.conditional_formatting.add(" ".join(nouvelles_plages), regle)


# Hauteur d'une ligne de texte en Arial 9 (police des lignes du bordereau,
# voir _habiller_bordereau), en points, et marge haut + bas.
HAUTEUR_LIGNE_TEXTE = 11.5
MARGE_CELLULE = 6
# Hauteur normale d'une ligne de données du gabarit : une ligne courte la garde.
HAUTEUR_MINI_BORDEREAU = 30.75
# Format « Date courte » intégré d'Excel (n° 14) : Excel l'affiche selon la
# langue du poste (jj/mm/aaaa en français) et le classe bien en « Date »,
# pas en « Standard » ni en « Personnalisé ».
FORMAT_DATE_EXCEL = "mm-dd-yy"


def _largeur_cellule(feuille, numero_ligne, numero_colonne):
    """Largeur (en caractères Excel) d'une cellule, fusion comprise."""
    debut = numero_colonne
    fin = numero_colonne
    for fusion in feuille.merged_cells.ranges:
        if fusion.min_row <= numero_ligne <= fusion.max_row and fusion.min_col == numero_colonne:
            fin = fusion.max_col
            break
    largeur = 0
    for colonne in range(debut, fin + 1):
        lettre = get_column_letter(colonne)
        largeur = largeur + (feuille.column_dimensions[lettre].width or 8.43)
    return largeur


def _ajuster_hauteur(feuille, numero_ligne, colonnes, hauteur_mini):
    """Agrandit une ligne de données pour que tout son texte soit visible :
    pour chaque cellule remplie, on compte les lignes nécessaires (retours à
    la ligne + coupure des mots à la largeur de la colonne), on garde le
    maximum et on en déduit la hauteur. Jamais moins que 'hauteur_mini'.
    Le retour à la ligne automatique est activé sur ces cellules."""
    from copy import copy as copier_style
    nb_lignes_max = 1
    for numero_colonne in colonnes:
        cellule = feuille.cell(numero_ligne, numero_colonne)
        if cellule.value is None or str(cellule.value).strip() == "":
            continue
        # En Arial 9, une unité de largeur Excel tient environ 1,1 caractère ;
        # on retire 1 caractère de marge pour rester du côté sûr.
        caracteres_par_ligne = max(1, int(_largeur_cellule(feuille, numero_ligne, numero_colonne) * 1.1) - 1)
        nb_lignes = 0
        for paragraphe in str(cellule.value).split("\n"):
            morceaux = textwrap.wrap(paragraphe, caracteres_par_ligne, break_long_words=True)
            nb_lignes = nb_lignes + max(1, len(morceaux))
        if nb_lignes > nb_lignes_max:
            nb_lignes_max = nb_lignes
        alignement = copier_style(cellule.alignment)
        alignement.wrap_text = True
        cellule.alignment = alignement
    hauteur = nb_lignes_max * HAUTEUR_LIGNE_TEXTE + MARGE_CELLULE
    feuille.row_dimensions[numero_ligne].height = max(hauteur_mini, hauteur)


# ---------- Habillage du bordereau (style seulement) ----------
# Le gabarit officiel fixe la STRUCTURE (onglets, cellules, fusions, textes,
# zone d'impression) : rien de cela n'est modifié ici. On ne change que
# l'apparence : polices, couleurs, fonds, bordures et hauteurs de ligne, aux
# couleurs de Solares Bauen, avec les mêmes couleurs d'avis que l'application.
ANTHRACITE = "2B2B2B"          # bandeau des titres de colonnes
GRIS_TEXTE = "5C5C5C"          # libellés et textes secondaires
GRIS_TRAIT = "D0D0D0"          # traits du tableau
GRIS_ZEBRE = "F7F7F7"          # une ligne sur deux
GRIS_BANDEAU = "F2F2F2"        # fond du bloc « lot / n° de visa / indice »
ROSE_SB = "FDECEE"             # fond de la ligne « + toute autre fiche technique »
POLICE_BORDEREAU = "Arial"
# Libellés de l'en-tête (le texte du gabarit reste tel quel ; seul son style change).
LIBELLES_ENTETE = ("Votre / vos interlocuteur", "Destinataire", "Maître d'Ouvrage",
                   "A l'attention de", "Date d'édition")


def _police(cellule, taille, gras=False, italique=False, couleur="1E1E1E"):
    """Remplace la police d'une cellule (Arial de la charte)."""
    cellule.font = Font(POLICE_BORDEREAU, taille, bold=gras, italic=italique, color=couleur)


def _alignement(cellule, horizontal=None, vertical="center", retour=None):
    """Change l'alignement en gardant le retour à la ligne existant (sauf si 'retour' est donné)."""
    ancien = cellule.alignment
    cellule.alignment = Alignment(horizontal=horizontal or ancien.horizontal, vertical=vertical,
                                  wrap_text=ancien.wrap_text if retour is None else retour)


def _cadre(cellule, couleur=GRIS_TRAIT, cotes="lrtb"):
    """Traits fins de la couleur donnée sur les côtés demandés (l, r, t, b) ; aucun ailleurs."""
    trait = Side(style="thin", color=couleur)
    vide = Side(style=None)
    cellule.border = Border(left=trait if "l" in cotes else vide, right=trait if "r" in cotes else vide,
                            top=trait if "t" in cotes else vide, bottom=trait if "b" in cotes else vide)


def _recolorer_cadre(cellule, couleur=GRIS_TRAIT):
    """Garde les traits du gabarit (mêmes côtés, même épaisseur) mais en gris clair."""
    bord = cellule.border

    def recolore(cote):
        return Side(style=cote.style, color=couleur) if cote.style else Side(style=None)
    cellule.border = Border(left=recolore(bord.left), right=recolore(bord.right),
                            top=recolore(bord.top), bottom=recolore(bord.bottom))


def _fond(cellule, couleur):
    cellule.fill = PatternFill("solid", fgColor=couleur, bgColor=couleur)


def _couleurs_avis(feuille, colonne_avis, premiere, derniere):
    """Mise en forme conditionnelle de la colonne Avis (remplace celle du gabarit) :
    fond et texte de chaque avis, les mêmes que dans l'application. Elle reste
    active si l'avis est modifié à la main dans Excel."""
    lettre = get_column_letter(colonne_avis)
    plage = f"{lettre}{premiere}:{lettre}{derniere}"
    feuille.conditional_formatting = ConditionalFormattingList()
    for avis in AVIS:
        style = DifferentialStyle(font=Font(bold=True, color=AVIS_FONT[avis]),
                                  fill=PatternFill("solid", fgColor=AVIS_FILL[avis], bgColor=AVIS_FILL[avis]))
        regle = Rule(type="expression", dxf=style, stopIfTrue=True)
        regle.formula = [f'TRIM({lettre}{premiere})="{avis}"']
        feuille.conditional_formatting.add(plage, regle)


def _habiller_bordereau(feuille, derniere_colonne, lignes_titres, premiere_donnee, derniere_donnee,
                        colonne_avis, colonnes_dates, colonnes_centrees=()):
    """Habille un onglet du bordereau rempli. 'lignes_titres' = (première, dernière)
    ligne des titres de colonnes ; données de 'premiere_donnee' à 'derniere_donnee'
    (lignes vides du gabarit comprises)."""
    colonnes = range(1, derniere_colonne + 1)
    feuille.sheet_view.showGridLines = False

    # 1. En-tête (lignes 6 à 15) : libellés en petit rouge foncé, valeurs en gris foncé.
    for numero_ligne in range(6, 16):
        for cellule in feuille[numero_ligne][:derniere_colonne]:
            if cellule.value is None or (isinstance(cellule.value, str) and cellule.value.startswith("=")
                                          and cellule.data_type == "f"):
                continue
            texte = str(cellule.value)
            if texte.startswith(LIBELLES_ENTETE):
                _police(cellule, 8.5, gras=True, couleur=ROUGE_SB_FONCE)
            else:
                _police(cellule, 10, gras=bool(cellule.font.b))
    # La date d'édition (formule =TODAY()) suit le style des valeurs.
    for numero_ligne in range(6, 16):
        for cellule in feuille[numero_ligne][:derniere_colonne]:
            if cellule.data_type == "f":
                _police(cellule, 10)

    # 2. Bloc titre (lignes 17 à 20) : bandeau rouge puis bloc gris clair.
    debut_titre = 17
    styles_titre = [(12, True, "FFFFFF", ROUGE_SB, 24),           # BORDEREAU DE VISA...
                    (11, True, "1E1E1E", GRIS_BANDEAU, 19),       # Lot
                    (14, True, ROUGE_SB_FONCE, GRIS_BANDEAU, 22),  # VISA N°xx
                    (9, False, GRIS_TEXTE, GRIS_BANDEAU, 16)]     # Indice
    for decalage, (taille, gras, couleur, fond, hauteur) in enumerate(styles_titre):
        numero_ligne = debut_titre + decalage
        for numero_colonne in colonnes:
            cellule = feuille.cell(numero_ligne, numero_colonne)
            _fond(cellule, fond)
            cellule.border = Border()
        tete = feuille.cell(numero_ligne, 1)
        _police(tete, taille, gras=gras, couleur=couleur)
        _alignement(tete, "center")
        feuille.row_dimensions[numero_ligne].height = hauteur

    # 3. Phrase d'introduction (ligne 21) : sans cadre, en italique.
    for numero_colonne in colonnes:
        feuille.cell(21, numero_colonne).border = Border()
    _police(feuille.cell(21, 1), 9.5, italique=True, couleur=GRIS_TEXTE)
    _alignement(feuille.cell(21, 1), "left", "bottom")
    feuille.row_dimensions[21].height = 22

    # 4. Titres de colonnes : bandeau anthracite, texte blanc, traits blancs.
    premiere_titre, derniere_titre = lignes_titres
    for numero_ligne in range(premiere_titre, derniere_titre + 1):
        for numero_colonne in colonnes:
            cellule = feuille.cell(numero_ligne, numero_colonne)
            _fond(cellule, ANTHRACITE)
            _cadre(cellule, "FFFFFF")
            _police(cellule, 9 if numero_ligne == premiere_titre else 8.5, gras=True, couleur="FFFFFF")
            _alignement(cellule, "center", "center", retour=True)

    # 5. Lignes de données : Arial 9, traits gris clair, une ligne sur deux grisée.
    for rang, numero_ligne in enumerate(range(premiere_donnee, derniere_donnee + 1)):
        for numero_colonne in colonnes:
            cellule = feuille.cell(numero_ligne, numero_colonne)
            _cadre(cellule)
            if rang % 2 == 1:
                _fond(cellule, GRIS_ZEBRE)
            else:
                cellule.fill = PatternFill(fill_type=None)
            if numero_colonne == colonne_avis:
                _police(cellule, 9, gras=True)
                _alignement(cellule, "center")
            elif numero_colonne == 1:
                _police(cellule, 9, gras=True)
                _alignement(cellule, "left")
            elif numero_colonne in colonnes_dates or numero_colonne in colonnes_centrees:
                _police(cellule, 9, couleur="3D3D3D")
                _alignement(cellule, "center")
            else:
                _police(cellule, 9)
                _alignement(cellule, "left")
    _couleurs_avis(feuille, colonne_avis, premiere_donnee, derniere_donnee)

    # 6. Sous le tableau : « + toute autre fiche », légende et notes.
    for numero_ligne in range(derniere_donnee + 1, feuille.max_row + 1):
        tete = feuille.cell(numero_ligne, 1)
        texte = str(tete.value or "").strip()
        for numero_colonne in colonnes:
            _recolorer_cadre(feuille.cell(numero_ligne, numero_colonne))
        if texte.startswith("+ TOUTE AUTRE"):
            for numero_colonne in colonnes:
                _fond(feuille.cell(numero_ligne, numero_colonne), ROSE_SB)
            _police(tete, 9, gras=True, italique=True, couleur=ROUGE_SB_FONCE)
            _alignement(tete, "left")
        elif texte.startswith("*L"):
            _police(tete, 9, gras=True, couleur=ROUGE_SB_FONCE)
        elif texte in AVIS:
            _fond(tete, AVIS_FILL[texte])
            _police(tete, 9, gras=True, couleur=AVIS_FONT[texte])
            _alignement(tete, "center")
            _police(feuille.cell(numero_ligne, 2), 8.5, couleur="3D3D3D")
        elif texte.startswith("NB"):
            _police(tete, 8, italique=True, couleur=GRIS_TEXTE)



def _legende_sans_coupure(feuille, derniere_colonne, lignes_titres):
    """La légende et les notes du bas ne doivent jamais être coupées entre deux
    pages. On estime la pagination (page A4 paysage, marges et mise à l'échelle
    « 1 page en largeur », titres répétés) :
      - si la légende tient sur la page où elle commence, elle suit le tableau ;
      - sinon un saut de page est placé juste avant elle.
    Le saut manuel du gabarit avant la légende est remplacé par ce calcul."""
    debut_legende = None
    for numero_ligne in range(1, feuille.max_row + 1):
        if str(feuille.cell(numero_ligne, 1).value or "").startswith("*L"):
            debut_legende = numero_ligne
            break
    if debut_legende is None:
        return
    fin_legende = debut_legende
    for numero_ligne in range(debut_legende, feuille.max_row + 1):
        if feuille.cell(numero_ligne, 1).value not in (None, ""):
            fin_legende = numero_ligne

    # Géométrie de la page (en points) et échelle d'impression.
    marges = feuille.page_margins
    hauteur_utile = 595.3 - (marges.top + marges.bottom) * 72
    largeur_utile = 841.9 - (marges.left + marges.right) * 72
    largeur_feuille = 0
    for numero_colonne in range(1, derniere_colonne + 1):
        largeur = feuille.column_dimensions[get_column_letter(numero_colonne)].width or 8.43
        largeur_feuille = largeur_feuille + (largeur * 7 + 5) * 0.75
    echelle = min(1.0, largeur_utile / largeur_feuille)
    capacite = hauteur_utile / echelle * 0.94          # 6 % de marge de sécurité

    def hauteur(numero_ligne):
        dimension = feuille.row_dimensions[numero_ligne]
        if dimension.hidden:
            return 0
        return dimension.height or feuille.sheet_format.defaultRowHeight or 15

    premiere_titre, derniere_titre = lignes_titres
    hauteur_titres = sum(hauteur(n) for n in range(premiere_titre, derniere_titre + 1))
    sauts = [saut.id for saut in feuille.row_breaks.brk if saut.id < debut_legende - 2]
    page_de_la_ligne = {}
    page = 1
    hauteur_page = 0
    for numero_ligne in range(1, fin_legende + 1):
        if hauteur_page + hauteur(numero_ligne) > capacite and hauteur_page > 0:
            page = page + 1
            hauteur_page = hauteur_titres if numero_ligne > derniere_titre else 0
        hauteur_page = hauteur_page + hauteur(numero_ligne)
        page_de_la_ligne[numero_ligne] = page
        if numero_ligne in sauts:
            page = page + 1
            hauteur_page = hauteur_titres
    if page_de_la_ligne[debut_legende] != page_de_la_ligne[fin_legende]:
        sauts.append(debut_legende - 1)
    feuille.row_breaks = RowBreak()
    for numero in sorted(set(sauts)):
        feuille.row_breaks.append(Break(id=numero))


# En-tête de l'onglet « VISA PLANS - NDC » : (cellule de l'onglet plans,
# cellule de l'onglet matériel dont elle reprend la valeur).
EN_TETE_PLANS_DEPUIS_MATERIEL = (
    ("A7", "A7"), ("A8", "A8"), ("I7", "E7"), ("I8", "E8"), ("I9", "E9"),
    ("A12", "A12"), ("I12", "E12"), ("A13", "A13"), ("A14", "A14"), ("A15", "A15"),
    ("A18", "A18"),
)
# Marge du haut des pages du bordereau, en pouces (1,5 cm) : sans elle, les
# pages 2 et suivantes commençaient au ras du papier.
MARGE_HAUTE_BORDEREAU = 0.6
# Pied de page de gauche : « solares » en gras rouge, « bauen » puis le nom du
# fichier. Sur UNE ligne : le retour à la ligne du gabarit sortait en
# « _x000a_ » dans le PDF.
PIED_DE_PAGE_GAUCHE = '&"Arial,Gras"&KE60116solares&"Arial,Normal"&K000000 bauen  -  &F'


def _mise_en_page_bordereau(feuille, lignes_titres):
    """Marge haute, titres du tableau répétés en haut de chaque page et pied de page."""
    feuille.page_margins.top = MARGE_HAUTE_BORDEREAU
    feuille.print_title_rows = lignes_titres
    pied = feuille.oddFooter.left
    pied.text = PIED_DE_PAGE_GAUCHE
    pied.font = None
    pied.color = None
    pied.size = None


def _cellule_texte(cellule, valeur):
    """Écrit une valeur dans une cellule Excel et renvoie la cellule. Un texte
    qui commence par « = » reste du TEXTE : sinon Excel l'exécuterait comme une
    formule (un nom ou une pièce saisis sur le portail ne doivent jamais en devenir une)."""
    cellule.value = valeur
    if isinstance(valeur, str) and valeur.startswith("="):
        cellule.data_type = "s"
    return cellule


def texte_sur_pour_tableur(valeur):
    """Pour un export CSV : un texte qui commence par = + - @ (ou une
    tabulation) est précédé d'une apostrophe, pour qu'un tableur ne le prenne
    pas pour une formule. Les autres valeurs sont rendues telles quelles."""
    if isinstance(valeur, str) and valeur[:1] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + valeur
    return valeur


def export_visa(projet, lot, positions, gabarit, signataire=None):
    """Remplit le bordereau officiel "Visa type" (gabarit Excel fourni) :
      - en-tête : interlocuteur SB, destinataire (titulaire), MOA et lot ;
      - onglet "VISA MATERIEL"   : positions AVEC référence CCTP ;
      - onglet "VISA PLANS - NDC": positions SANS référence (plans, NdC...).
    Seules les positions cochées "Export" sont incluses. Un onglet sans
    aucune ligne est retiré (sauf si les deux sont vides : on garde le matériel).
    'signataire' = {nom, email, telephone} (par défaut : chef de projet).
    Renvoie le fichier Excel en octets."""
    if signataire is None:
        signataire = interlocuteur(projet)

    # Petit raccourci lisible : renvoie la valeur d'une clé, ou "" si absente.
    def lot_val(cle):
        return lot.get(cle) or ""

    from copy import copy as copier_style
    classeur = load_workbook(io.BytesIO(gabarit))

    # ------ En-tête de l'onglet MATÉRIEL (l'onglet Plans le recopie par formules) ------
    feuille = classeur["VISA MATERIEL"]
    # Votre interlocuteur : "Nom - email" puis le téléphone sur la ligne suivante.
    ligne_interlocuteur = signataire.get("nom") or ""
    if signataire.get("email"):
        ligne_interlocuteur = (ligne_interlocuteur + " - " + signataire["email"]).strip(" -")
    _cellule_texte(feuille["A7"], ligne_interlocuteur)
    _cellule_texte(feuille["A8"], ("Tél. " + signataire["telephone"]) if signataire.get("telephone") else None)
    # Destinataire : entreprise titulaire et son adresse (2 lignes).
    adresse_1, adresse_2 = lignes_adresse(lot_val("contact_adr"))
    _cellule_texte(feuille["E7"], lot_val("entreprise"))
    _cellule_texte(feuille["E8"], adresse_1)
    _cellule_texte(feuille["E9"], adresse_2)
    _cellule_texte(feuille["E12"], (lot_val("contact_civ") + " " + lot_val("contact_nom")).strip())
    # Maître d'ouvrage / opération : nom du MOA, désignation du projet, adresse du MOA.
    moa_1, moa_2 = lignes_adresse(projet.get("adresse"))
    _cellule_texte(feuille["A12"], projet.get("moa") or "")
    _cellule_texte(feuille["A13"], projet.get("nom") or "")
    _cellule_texte(feuille["A14"], moa_1)
    _cellule_texte(feuille["A15"], moa_2)
    _cellule_texte(feuille["A18"], libelle_lot(lot))
    _cellule_texte(feuille["A19"], lot_val("visa_no"))
    _cellule_texte(feuille["A20"], "Indice de révision : " + lot_val("indice"))

    # ------ Tri des positions à exporter, par onglet ------
    positions_materiel = []
    positions_plans = []
    for position in positions:
        if not position.get("export", 1):
            continue  # Décochée : pas dans le bordereau.
        if (position.get("pos") or "").strip():
            positions_materiel.append(position)  # A une référence CCTP.
        else:
            positions_plans.append(position)     # Sans référence -> Plans/NdC.

    # ------ Onglet MATÉRIEL : 7 lignes de données dans le gabarit (24 à 30) ------
    _ensure_rows(feuille, 24, 7, len(positions_materiel), 9, 25)
    numero_ligne = 24
    for position in positions_materiel:
        _cellule_texte(feuille.cell(numero_ligne, 1), position["pos"])
        _cellule_texte(feuille.cell(numero_ligne, 2), position["des"])
        _cellule_texte(feuille.cell(numero_ligne, 3), _date(last_recu(position["att"])))
        _cellule_texte(feuille.cell(numero_ligne, 4), position.get("marque") or "")
        _cellule_texte(feuille.cell(numero_ligne, 5), position.get("typeprop") or "")
        _cellule_texte(feuille.cell(numero_ligne, 6), position["avis"])
        _cellule_texte(feuille.cell(numero_ligne, 7), compose_attendus(position["att"]))
        _cellule_texte(feuille.cell(numero_ligne, 8), position.get("rem") or "")
        _cellule_texte(feuille.cell(numero_ligne, 9), _date(position.get("datevisa")))
        # Colonnes C (réception) et I (visa) : toujours au format Date.
        for numero_colonne in (3, 9):
            feuille.cell(numero_ligne, numero_colonne).number_format = FORMAT_DATE_EXCEL
        _ajuster_hauteur(feuille, numero_ligne, range(1, 10), HAUTEUR_MINI_BORDEREAU)
        numero_ligne = numero_ligne + 1
    # Lignes du gabarit non utilisées : vidées et masquées (elles restent dans le fichier).
    for numero_ligne in range(24 + len(positions_materiel), 24 + 7):
        for numero_colonne in (1, 2, 3, 4, 5, 6, 7, 8, 9):
            feuille.cell(numero_ligne, numero_colonne).value = None
        feuille.row_dimensions[numero_ligne].hidden = True

    # ------ Onglet PLANS / NDC : 8 lignes de données (23 à 30) ------
    feuille_plans = classeur["VISA PLANS - NDC"]
    _cellule_texte(feuille_plans["A19"], lot_val("visa_no"))
    _cellule_texte(feuille_plans["A20"], "Indice de révision : " + lot_val("indice"))
    _ensure_rows(feuille_plans, 23, 8, len(positions_plans), 16, 24)
    numero_ligne = 23
    for position in positions_plans:
        date_visa = _date(position.get("datevisa"))
        _cellule_texte(feuille_plans.cell(numero_ligne, 1), position["des"])
        _cellule_texte(feuille_plans.cell(numero_ligne, 6), _date(last_recu(position["att"])))
        # Le gabarit possède DEUX colonnes "Date du Visa" (G et N) : on remplit les deux.
        _cellule_texte(feuille_plans.cell(numero_ligne, 7), date_visa)
        _cellule_texte(feuille_plans.cell(numero_ligne, 14), date_visa)
        _cellule_texte(feuille_plans.cell(numero_ligne, 8), position.get("intitule") or "")
        _cellule_texte(feuille_plans.cell(numero_ligne, 10), position["avis"])
        _cellule_texte(feuille_plans.cell(numero_ligne, 11), position.get("rem") or "")
        # Colonnes F (réception), G et N (visa) : toujours au format Date.
        for numero_colonne in (6, 7, 14):
            feuille_plans.cell(numero_ligne, numero_colonne).number_format = FORMAT_DATE_EXCEL
        _ajuster_hauteur(feuille_plans, numero_ligne, (1, 6, 7, 8, 10, 11, 14), HAUTEUR_MINI_BORDEREAU)
        numero_ligne = numero_ligne + 1
    for numero_ligne in range(23 + len(positions_plans), 23 + 8):
        for numero_colonne in (1, 4, 5, 6, 7, 8, 10, 11, 14):
            feuille_plans.cell(numero_ligne, numero_colonne).value = None
        feuille_plans.row_dimensions[numero_ligne].hidden = True

    # ------ En-tête de l'onglet PLANS : recopié en valeurs, en noir ------
    # Le gabarit le recopiait par des formules (écrites en rouge) vers l'onglet
    # matériel : elles ne marcheraient plus si cet onglet est retiré.
    for cellule_plans, cellule_materiel in EN_TETE_PLANS_DEPUIS_MATERIEL:
        cellule = feuille_plans[cellule_plans]
        _cellule_texte(cellule, feuille[cellule_materiel].value)
        police = copier_style(cellule.font)
        police.color = None   # Couleur automatique (noir).
        cellule.font = police

    # ------ Mise en page et habillage des deux onglets ------
    for onglet, lignes_titres in ((feuille, "22:23"), (feuille_plans, "22:22")):
        _mise_en_page_bordereau(onglet, lignes_titres)
    # Colonnes « Date du Visa » un peu plus larges : le titre n'y tenait pas.
    feuille.column_dimensions["I"].width = 11.6
    feuille_plans.column_dimensions["N"].width = 11.6
    # Lignes de données : celles remplies, et au moins celles prévues par le gabarit.
    _habiller_bordereau(feuille, 9, (22, 23), 24, 24 + max(len(positions_materiel), 7) - 1,
                        colonne_avis=6, colonnes_dates=(3, 9), colonnes_centrees=(4, 5))
    _habiller_bordereau(feuille_plans, 14, (22, 22), 23, 23 + max(len(positions_plans), 8) - 1,
                        colonne_avis=10, colonnes_dates=(5, 6, 7, 14), colonnes_centrees=(4,))
    _legende_sans_coupure(feuille, 9, (22, 23))
    _legende_sans_coupure(feuille_plans, 14, (22, 22))

    # ------ Onglets inutiles retirés (pas de page vide dans le PDF) ------
    if not positions_plans:
        classeur.remove(feuille_plans)
    elif not positions_materiel:
        classeur.remove(feuille)
    classeur.active = 0

    # ------ Sauvegarde en mémoire ------
    tampon = io.BytesIO()
    classeur.save(tampon)
    return tampon.getvalue()


def chemin_libreoffice():
    """Chemin du programme LibreOffice (soffice), ou None s'il n'est pas installé."""
    for nom in ("soffice", "libreoffice"):
        chemin = shutil.which(nom)
        if chemin:
            return chemin
    for chemin in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                   r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                   "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if os.path.exists(chemin):
            return chemin
    return None


def convertir_en_pdf(contenu_xlsx, nom_fichier="bordereau"):
    """Convertit un classeur Excel (octets) en PDF avec LibreOffice, pour que
    le PDF soit l'image exacte du bordereau Excel.
    'nom_fichier' (sans extension) : nom donné au fichier de travail, repris
    par le pied de page (« &F »).
    Renvoie (octets du PDF, "") ou (None, message d'explication)."""
    nom_fichier = re.sub(r'[\\/:*?"<>|]', "_", nom_fichier) or "bordereau"
    programme = chemin_libreoffice()
    if programme is None:
        return None, ("LibreOffice n'est pas installé sur la machine qui fait tourner l'application : "
                      "seule la version Excel du bordereau peut être générée.")
    with tempfile.TemporaryDirectory() as dossier:
        source = os.path.join(dossier, nom_fichier + ".xlsx")
        with open(source, "wb") as flux:
            flux.write(contenu_xlsx)
        # Profil LibreOffice dédié : évite les conflits avec une session ouverte.
        profil = pathlib.Path(dossier, "profil").as_uri()   # Windows comme Linux (serveur en ligne)
        try:
            subprocess.run(
                [programme, f"-env:UserInstallation={profil}", "--headless",
                 "--convert-to", "pdf", "--outdir", dossier, source],
                capture_output=True, timeout=120, check=False)
        except (OSError, subprocess.TimeoutExpired) as erreur:
            return None, f"Conversion PDF impossible ({erreur})."
        sortie = os.path.join(dossier, nom_fichier + ".pdf")
        if not os.path.exists(sortie):
            return None, "Conversion PDF impossible : LibreOffice n'a produit aucun fichier."
        with open(sortie, "rb") as flux:
            return flux.read(), ""


# Couleurs de l'export de statut : fond et texte, alignés sur les pastilles de l'appli.
AVIS_FILL = {"VSO": "D9EAD3", "VAO": "FCEFC7", "VAOB": "FBDDC6",
             "REF": "F8CFCF", "MQ": "E3DDEE", "SO": "E6E6E6"}
AVIS_FONT = {"VSO": "1E5E2E", "VAO": "7A5A00", "VAOB": "9A3D0A",
             "REF": "A50010", "MQ": "4B2E83", "SO": "4D4D4D"}
ROUGE_SB = "E60116"
ROUGE_SB_FONCE = "C00000"


def export_statut_visas(projet, lot, positions):
    """Génère le tableau « Statut des visas » du lot : une ligne par position
    avec avis coloré, pièces attendues, dates de réception et de visa,
    remarques et échéance de visa côté Solares Bauen.
    Renvoie le fichier Excel en octets."""
    rappels_par_position = {}
    for rappel in get_rappels_sb(lot_id=lot["id"]):
        rappels_par_position[rappel["position_id"]] = rappel

    classeur = Workbook()
    feuille = classeur.active
    feuille.title = "Statut des visas"
    bordure_fine = Side(style="thin", color="BFBFBF")
    cadre = Border(left=bordure_fine, right=bordure_fine, top=bordure_fine, bottom=bordure_fine)

    # --- Titre ---
    feuille.merge_cells("A1:J1")
    cellule_titre = feuille.cell(
        1, 1, f"STATUT DES VISAS — {projet['nom']} — {libelle_lot(lot)} "
              f"({lot.get('entreprise') or ''})")
    cellule_titre.font = Font("Arial", 12, bold=True, color="FFFFFF")
    cellule_titre.fill = PatternFill("solid", fgColor=ROUGE_SB)
    cellule_titre.alignment = Alignment("left", "center", indent=1)
    feuille.row_dimensions[1].height = 22
    feuille.merge_cells("A2:J2")
    cellule_soustitre = feuille.cell(
        2, 1, f"Solares Bauen — édité le {dt.date.today().strftime('%d/%m/%Y')}")
    cellule_soustitre.font = Font("Arial", 9, italic=True, color="595959")

    # --- En-têtes de colonnes ---
    entetes = ["Pos. CCTP", "Désignation", "Marque", "Type", "Avis",
               "Pièces attendues / statut", "Date de réception", "Date du visa",
               "Remarques / observations", "À viser par SB avant le"]
    largeurs = [12, 40, 16, 18, 9, 42, 13, 13, 42, 15]
    for indice in range(len(entetes)):
        cellule = feuille.cell(4, indice + 1, entetes[indice])
        cellule.font = Font("Arial", 9, bold=True, color="FFFFFF")
        cellule.fill = PatternFill("solid", fgColor="3A3A3A")
        cellule.alignment = Alignment("center", "center", wrap_text=True)
        cellule.border = cadre
        feuille.column_dimensions[get_column_letter(indice + 1)].width = largeurs[indice]
    feuille.row_dimensions[4].height = 30

    # --- Lignes de données ---
    numero_ligne = 5
    for position in positions:
        reference = (position.get("pos") or "").strip() or "—"
        rappel = rappels_par_position.get(position["id"])
        valeurs = [reference, position["des"], position.get("marque") or "",
                   position.get("typeprop") or "", position["avis"],
                   compose_attendus(position["att"]),
                   _date(last_recu(position["att"])), _date(position.get("datevisa")),
                   position.get("rem") or "",
                   _date(rappel["echeance"]) if rappel else None]
        for indice in range(len(valeurs)):
            cellule = _cellule_texte(feuille.cell(numero_ligne, indice + 1), valeurs[indice])
            cellule.font = Font("Arial", 9)
            cellule.border = cadre
            cellule.alignment = Alignment("left", "center", wrap_text=True)
            if isinstance(valeurs[indice], dt.date):
                cellule.number_format = "DD/MM/YYYY"
        # Colonne Avis : fond coloré selon le code couleur de la plateforme.
        cellule_avis = feuille.cell(numero_ligne, 5)
        cellule_avis.fill = PatternFill("solid", fgColor=AVIS_FILL.get(position["avis"], "FFFFFF"))
        cellule_avis.font = Font("Arial", 9, bold=True, color=AVIS_FONT.get(position["avis"], "000000"))
        cellule_avis.alignment = Alignment("center", "center")
        # Échéance dépassée : en rouge.
        if rappel and rappel["niveau"] == "retard":
            feuille.cell(numero_ligne, 10).font = Font("Arial", 9, bold=True, color=ROUGE_SB_FONCE)
        numero_ligne = numero_ligne + 1

    # --- Confort d'utilisation : volets figés, filtres, impression paysage ---
    feuille.freeze_panes = "A5"
    feuille.auto_filter.ref = f"A4:J{max(numero_ligne - 1, 4)}"
    feuille.page_setup.orientation = "landscape"
    feuille.page_setup.paperSize = 9  # A4
    feuille.page_setup.fitToWidth = 1
    feuille.page_setup.fitToHeight = 0
    feuille.sheet_properties.pageSetUpPr.fitToPage = True
    feuille.sheet_view.showGridLines = False

    tampon = io.BytesIO()
    classeur.save(tampon)
    return tampon.getvalue()


# ============================================================================
#  14. REGISTRE DES BORDEREAUX ÉMIS
# ----------------------------------------------------------------------------
#  « Générer le bordereau de visa » ÉMET un bordereau : il reçoit le numéro
#  suivant du lot (VISA N°01, 02...) et une photo de son contenu (projet, lot,
#  interlocuteur, positions exportées avec leurs avis) est enregistrée. On
#  peut ensuite le réexporter à l'identique, changer son numéro ou le
#  supprimer. Le numéro suivant repart du dernier bordereau émis.
# ============================================================================

def format_numero(numero):
    """3 -> "VISA N°03" (ligne 19 du bordereau)."""
    return f"VISA N°{int(numero):02d}"


def prochain_numero(lot_id):
    """Numéro du prochain bordereau d'un lot : celui du dernier bordereau émis
    (chronologiquement) + 1, ou 1 s'il n'y en a aucun."""
    bordereaux = donnees.tous("bordereaux", {"lot_id": lot_id}, tri=("date", "id"))
    if not bordereaux:
        return 1
    return int(bordereaux[-1]["numero"]) + 1


def emettre_bordereau(projet, lot, positions, signataire=None, date=None):
    """Émet un bordereau : numéro suivant du lot + photo du contenu.
    Seules les positions cochées « Au bordereau » y figurent ; leurs rappels de visa
    SB sont clos.
    La photo complète (JSON) est rangée sur Bifrost par stockage.py ; chaque
    position du bordereau devient un « visa » dans la base (avis, observations,
    produit proposé). Lève stockage.ErreurStockage si la photo n'a pas pu être rangée.
    Renvoie le bordereau (dictionnaire, voir get_bordereau)."""
    if signataire is None:
        signataire = interlocuteur(projet)
    if date is None:
        date = dt.datetime.now().isoformat(timespec="seconds")
    exportees = []
    for position in positions:
        if position.get("export", 1):
            exportees.append(position)
    numero = prochain_numero(lot["id"])
    photo = {"projet": projet, "lot": lot, "signataire": signataire, "positions": exportees}
    texte = json.dumps(photo, ensure_ascii=False, default=str).encode("utf-8")
    reference = stockage.enregistrer(texte, f"bordereau_{numero:02d}.json",
                                     (projet["code"], "bordereaux"))
    bordereau_id = donnees.ajouter("bordereaux", {
        "projet": projet["code"], "lot_id": lot["id"], "numero": numero, "date": date,
        "photo": reference, "nb_positions": len(exportees)})
    for position in exportees:
        donnees.ajouter("visas", {
            "bordereau_id": bordereau_id, "projet": projet["code"], "lot_id": lot["id"],
            "position_id": position.get("id"), "pos": (position.get("pos") or "").strip(),
            "avis": position.get("avis") or "", "rem": position.get("rem") or "",
            "marque": position.get("marque") or "", "typeprop": position.get("typeprop") or ""})
        # Le visa part chez l'entreprise : le rappel « à viser par SB avant le… » est clos.
        if position.get("id"):
            for rappel in donnees.tous("rappels_sb", {"position_id": position["id"], "cloture": 0}):
                cloturer_rappel_sb(rappel["id"])
    return get_bordereau(bordereau_id)


def _bordereau_depuis_fiche(fiche):
    bordereau = dict(fiche)
    bordereau["libelle"] = format_numero(bordereau["numero"])
    return bordereau


def get_bordereau(bordereau_id):
    """Un bordereau émis : {id, projet, lot_id, numero, libelle, date, nb_positions,
    contenu} ; contenu = photo relue sur Bifrost (projet, lot, signataire, positions)."""
    fiche = donnees.un("bordereaux", bordereau_id)
    if fiche is None:
        return None
    bordereau = _bordereau_depuis_fiche(fiche)
    texte = stockage.lire(fiche["photo"])
    bordereau["contenu"] = json.loads(texte.decode("utf-8")) if texte else {}
    return bordereau


def get_bordereaux(lot_id):
    """Bordereaux émis d'un lot, le plus récent en premier (sans leur photo :
    nb_positions = nombre de positions du bordereau)."""
    resultat = []
    for fiche in donnees.tous("bordereaux", {"lot_id": lot_id}, tri=("date", "id")):
        resultat.append(_bordereau_depuis_fiche(fiche))
    resultat.reverse()
    return resultat


def set_numero_bordereau(bordereau_id, numero):
    """Change le numéro d'un bordereau (refusé s'il est déjà pris dans le lot).
    Renvoie (True, "") ou (False, message)."""
    try:
        numero = int(numero)
    except (TypeError, ValueError):
        return False, "Le numéro doit être un nombre entier."
    if numero < 1:
        return False, "Le numéro doit être supérieur ou égal à 1."
    fiche = donnees.un("bordereaux", bordereau_id)
    if fiche is None:
        return False, "Bordereau introuvable."
    for autre in donnees.tous("bordereaux", {"lot_id": fiche["lot_id"], "numero": numero}):
        if autre["id"] != bordereau_id:
            return False, f"Le numéro {format_numero(numero)} est déjà utilisé dans ce lot."
    donnees.changer("bordereaux", bordereau_id, {"numero": numero})
    return True, ""


def delete_bordereau(bordereau_id):
    """Supprime un bordereau du registre (et ses visas ; la photo reste sur Bifrost)."""
    donnees.supprimer_tous("visas", {"bordereau_id": bordereau_id})
    donnees.supprimer("bordereaux", bordereau_id)


def export_bordereau(bordereau, gabarit):
    """Réexporte un bordereau émis à l'identique (Excel), avec son numéro
    actuel en ligne 19. Renvoie le fichier Excel en octets."""
    contenu = bordereau["contenu"]
    lot = dict(contenu["lot"])
    lot["visa_no"] = format_numero(bordereau["numero"])
    return export_visa(contenu["projet"], lot, contenu["positions"], gabarit, contenu["signataire"])


# ============================================================================
#  14b. ARCHIVAGE SUR BIFROST (page Administration, administrateur seulement)
# ----------------------------------------------------------------------------
#  La base MongoDB a un budget de 20 Mo pour toute la vie de l'outil. Deux
#  ménages, lancés par l'administrateur :
#    - un projet archivé depuis plus de 2 ans part sur Bifrost : positions,
#      références de fichiers, rappels, relances et dépôts du portail vont dans
#      un fichier d'archive. Restent dans la base : le projet, ses lots, ses
#      bordereaux et le résumé de chaque visa émis (table « visas ») ;
#    - l'historique des modifications de plus d'un an part sur Bifrost.
#  Les documents eux-mêmes sont déjà sur Bifrost et n'en bougent pas.
# ============================================================================

ARCHIVAGE_PROJET_APRES_JOURS = 2 * 365
ARCHIVAGE_HISTORIQUE_APRES_JOURS = 365
BUDGET_BASE = 20 * 1024 * 1024   # 20 Mo


def projets_a_archiver(aujourd_hui=None):
    """Projets archivés depuis plus de 2 ans dont le contenu est encore dans la base."""
    if aujourd_hui is None:
        aujourd_hui = dt.date.today()
    limite = (aujourd_hui - dt.timedelta(days=ARCHIVAGE_PROJET_APRES_JOURS)).isoformat()
    resultat = []
    for projet in donnees.tous("projets", {"archive": 1}, tri="code"):
        if projet["archive_bifrost"]:
            continue   # déjà parti
        if projet["date_archive"] and projet["date_archive"] <= limite:
            resultat.append(projet)
    return resultat


def _fiches_du_projet_a_archiver(code):
    """Identifiants des fiches d'un projet qui partent dans l'archive."""
    identifiants = []
    for position in donnees.tous("positions", {"projet": code}):
        identifiants.append(position["id"])
        for fichier in donnees.tous("fichiers", {"position_id": position["id"]}):
            identifiants.append(fichier["id"])
    for table in ("rappels_sb", "relances"):
        for fiche in donnees.tous(table, {"projet": code}):
            identifiants.append(fiche["id"])
    for depot in donnees.tous("depots", {"projet": code}):
        identifiants.append(depot["id"])
        for ligne in donnees.tous("depot_lignes", {"depot_id": depot["id"]}):
            identifiants.append(ligne["id"])
            for fichier in donnees.tous("depot_fichiers", {"depot_ligne_id": ligne["id"]}):
                identifiants.append(fichier["id"])
    return identifiants


def archiver_projet(code, fs):
    """Envoie sur Bifrost le contenu d'un projet archivé depuis plus de 2 ans
    (voir l'en-tête de la section). fs : client du NAS.
    Renvoie (True, nombre de fiches archivées) ou (False, message)."""
    projet = get_projet(code)
    if projet is None:
        return False, "Projet introuvable."
    codes_a_archiver = []
    for candidat in projets_a_archiver():
        codes_a_archiver.append(candidat["code"])
    if code not in codes_a_archiver:
        return False, "Ce projet n'est pas archivé depuis plus de 2 ans."
    identifiants = _fiches_du_projet_a_archiver(code)
    nom = f"projet_{_san(code, 60)}_{dt.datetime.now():%Y-%m-%d_%H%M%S}.jsonl.gz"
    chemin = donnees.archiver_fiches(identifiants, fs, nom)
    donnees.changer("projets", projet["id"], {"archive_bifrost": chemin or "(rien à archiver)"})
    return True, len(identifiants)


def archiver_historique(fs):
    """Envoie sur Bifrost l'historique des modifications de plus d'un an.
    Renvoie le chemin de l'archive, ou None s'il n'y avait rien."""
    return donnees.archiver_historique(fs, ARCHIVAGE_HISTORIQUE_APRES_JOURS)


def place_occupee():
    """Place de la base pour la page Administration : {octets, part (0 à 1),
    documents, par_table: {table: nombre de fiches}} ; octets et part valent
    None si le serveur ne donne pas la taille."""
    taille = donnees.taille()
    par_table = {}
    for table in donnees.TABLES:
        par_table[table] = donnees.compter(table)
    if taille is None:
        return {"octets": None, "part": None, "documents": None, "par_table": par_table}
    octets = taille["donnees"] + taille["index"]
    return {"octets": octets, "part": octets / BUDGET_BASE, "documents": taille["documents"],
            "par_table": par_table}


# ============================================================================
#  15. BASE DE DONNÉES TRANSVERSALE (statistiques)
# ============================================================================

def annee_projet(code_projet):
    """Année d'un projet, lue dans les 4 premiers caractères de son code.
    Exemples : "2026008_GS_KUNHEIM" -> "2026" ; "2023022 39LGTS" -> "2023" ;
    "CPAM67-02" -> "" (le code ne commence pas par 19xx ou 20xx : pas d'année)."""
    debut = (code_projet or "").strip()[:4]
    if len(debut) == 4 and debut.isdigit() and debut[:2] in ("19", "20"):
        return debut
    return ""


def contient_texte(texte, recherche):
    """Vrai si `recherche` apparaît dans `texte`, sans tenir compte des
    majuscules ni des accents (« regulation » trouve « Régulation GTB »).
    Une recherche vide est toujours vraie."""
    recherche_normalisee = _norm(recherche).strip()
    if recherche_normalisee == "":
        return True
    return recherche_normalisee in _norm(texte)


def db_visas():
    """Construit la vue transversale de TOUS les visas CCTP, tous projets et
    chefs confondus, pour la page "Base de données" et les statistiques.
    Périmètre :
      - positions AVEC référence CCTP uniquement (plans/NdC exclus) ;
      - dernier visa de chaque position (les copies "Anciens visas" exclues) ;
      - les projets archivés sont inclus (filtrables dans l'interface).
    Colonnes calculées :
      - "Année"              : 4 premiers chiffres du code projet (annee_projet) ;
    Marque / type « prescrits » = proposition du maître d'oeuvre (import DPGF),
    « proposés » = proposition de l'entreprise (celle du bordereau).
      - "Nb relances"        : occurrences de la position dans le journal ;
      - "Nb itérations visa" : nombre de copies archivées (cycles de visa)."""

    # --- Dictionnaires de correspondance (une seule lecture par table) ---
    chefs_par_code = {}
    for chef in donnees.tous("chefs"):
        chefs_par_code[chef["code"]] = chef["nom"]
    projets_par_code = {}
    for projet in donnees.tous("projets"):
        projets_par_code[projet["code"]] = projet
    lots_par_id = {}
    for lot in donnees.tous("lots"):
        lots_par_id[lot["id"]] = lot

    # --- Comptage des relances par (lot, référence de position) ---
    relances_par_position = {}
    for relance in donnees.tous("relances"):
        for reference in relance["positions"]:
            cle = (relance["lot_id"], str(reference))
            relances_par_position[cle] = relances_par_position.get(cle, 0) + 1

    # --- Comptage des itérations de visa (copies archivées par position) ---
    iterations_par_position = {}
    for ligne in donnees.tous("positions", {"archive": 1}):
        cle = (ligne["lot_id"], (ligne["pos"] or "").strip())
        iterations_par_position[cle] = iterations_par_position.get(cle, 0) + 1

    # --- Construction des lignes du tableau (une par position active CCTP) ---
    resultat = []
    positions_actives = donnees.tous("positions", {"archive": 0}, tri=("projet", "ordre", "id"))
    for position in positions_actives:
        reference = (position["pos"] or "").strip()
        if reference == "":
            continue  # Plans / NdC : hors périmètre de la base.
        projet = projets_par_code.get(position["projet"], {})
        lot = lots_par_id.get(position["lot_id"], {})
        if projet.get("archive"):
            projet_archive = "Oui"
        else:
            projet_archive = "Non"
        resultat.append({
            "Année": annee_projet(position["projet"]),
            "Code projet": position["projet"],
            "Nom projet": projet.get("nom") or "",
            "Chef de projet": chefs_par_code.get(projet.get("chef")) or "",
            "Lot": libelle_lot(lot) if lot else "",
            "Entreprise": lot.get("entreprise") or "",
            "Intitulé position": position["des"] or "",
            "Trame": position["famille"] or "",
            "Marque prescrite": position["marque_moe"] or "",
            "Type prescrit": position["type_moe"] or "",
            "Marque proposée": position["marque"] or "",
            "Type proposé": position["typeprop"] or "",
            "Statut visa": position["avis"] or "",
            "Date visa": position["datevisa"] or "",
            "Nb relances": relances_par_position.get((position["lot_id"], reference), 0),
            "Nb itérations visa": iterations_par_position.get((position["lot_id"], reference), 0),
            "Commentaire": position["rem"] or "",
            "Projet archivé": projet_archive,
        })
    return resultat


def delais_de_visa():
    """Délais de visa de Solares Bauen, un élément par document visé, tous
    projets confondus (archivés compris), pour le Dashboard « Solares ».
    Mesure : du DÉPÔT du document (ouverture du rappel « à viser avant le »)
    au VISA (clôture du rappel, faite à l'émission du bordereau), en jours
    ouvrés d'Alsace-Moselle (un visa le jour du dépôt = 0 jour).
    Les rappels encore ouverts (documents pas encore visés) sont ignorés.
    Chaque élément : {projet, lot_id, position_id, chef (code), chef_nom,
    equipe (nom, "" sans équipe), date_depot, date_visa, mois ("2026-10"),
    echeance, delai (jours ouvrés), dans_le_delai (visé au plus tard à l'échéance)}."""
    equipes_par_id = {}
    for equipe in donnees.tous("teams"):
        equipes_par_id[equipe["id"]] = equipe["nom"]
    chefs_par_code = {}
    for chef in donnees.tous("chefs"):
        chefs_par_code[chef["code"]] = chef
    chef_par_projet = {}
    for projet in donnees.tous("projets"):
        chef_par_projet[projet["code"]] = projet["chef"]
    rappels = []
    for rappel in donnees.tous("rappels_sb", {"cloture": 1}, tri=("date_cloture", "id")):
        if rappel["date_cloture"]:
            rappels.append(rappel)

    resultat = []
    for rappel in rappels:
        try:
            date_depot = dt.date.fromisoformat(rappel["date_depot"][:10])
            date_visa = dt.date.fromisoformat(rappel["date_cloture"][:10])
            echeance = dt.date.fromisoformat(rappel["echeance"][:10])
        except (TypeError, ValueError):
            continue  # date illisible : document ignoré plutôt qu'un délai faux
        if date_visa < date_depot:
            delai = 0
        else:
            delai = calendrier.jours_ouvres_restants(date_depot, date_visa)
        code_chef = chef_par_projet.get(rappel["projet"])
        chef = chefs_par_code.get(code_chef, {})
        resultat.append({
            "projet": rappel["projet"], "lot_id": rappel["lot_id"], "position_id": rappel["position_id"],
            "chef": code_chef or "", "chef_nom": chef.get("nom") or "",
            "equipe": equipes_par_id.get(chef.get("team_id"), ""),
            "date_depot": date_depot.isoformat(), "date_visa": date_visa.isoformat(),
            "mois": date_visa.isoformat()[:7], "echeance": echeance.isoformat(),
            "delai": delai, "dans_le_delai": date_visa <= echeance,
        })
    return resultat


def statistiques_delais(delais):
    """Synthèse d'une liste de délais (voir delais_de_visa) :
    {nb, moyenne, mediane (jours ouvrés, None si vide), nb_dans_delai,
    pct_dans_delai (0-100, None si vide), nb_retard}."""
    valeurs = []
    nb_dans_delai = 0
    for element in delais:
        valeurs.append(element["delai"])
        if element["dans_le_delai"]:
            nb_dans_delai = nb_dans_delai + 1
    nb = len(valeurs)
    if nb == 0:
        return {"nb": 0, "moyenne": None, "mediane": None, "nb_dans_delai": 0,
                "pct_dans_delai": None, "nb_retard": 0}
    valeurs.sort()
    if nb % 2 == 1:
        mediane = valeurs[nb // 2]
    else:
        mediane = (valeurs[nb // 2 - 1] + valeurs[nb // 2]) / 2
    return {"nb": nb, "moyenne": sum(valeurs) / nb, "mediane": mediane,
            "nb_dans_delai": nb_dans_delai, "pct_dans_delai": 100 * nb_dans_delai / nb,
            "nb_retard": nb - nb_dans_delai}


# ============================================================================
#  16. PORTAIL ENTREPRISES : envois, transfert, refus, état miroir
# ----------------------------------------------------------------------------
#  Parcours d'un document déposé par une entreprise :
#   1. ENVOI (portail) : un dépôt + une ligne « transmis » par position. Rien ne
#      change encore dans les positions de la plateforme.
#   2. TRANSFERT (page Dépôts reçus, chef de projet) : si le visa actuel a été
#      émis, il passe dans « Anciens visas » ; les fichiers rejoignent la
#      position (extraits aux pages indiquées), les pièces passent
#      « À vérifier », le rappel SB démarre à la DATE D'ENVOI.
#      Ou REFUS avec un motif : brouillon de mail au chargé d'affaires.
#   3. L'émission d'un bordereau contenant la position = « Visé le … ».
#  L'état vu par l'entreprise (« miroir ») se déduit de ces trois éléments.
# ============================================================================

# Noms des deux plateformes (onglets du navigateur, textes, mails) : ceux de leurs logos.
NOM_PLATEFORME = "Plateforme visa interne"     # app.py : plateforme de Solares Bauen
NOM_PORTAIL = "Plateforme visa partenaires"       # portail.py : dépôt des documents à viser par les entreprises

# Fichiers refusés quel que soit le contexte (exécutables, scripts,
# raccourcis), y compris à l'intérieur d'un ZIP.
EXTENSIONS_INTERDITES = ("exe", "bat", "cmd", "com", "msi", "msp", "ps1", "psm1", "vbs", "vbe",
                         "js", "jse", "wsf", "wsh", "hta", "jar", "scr", "dll", "cpl", "pif",
                         "lnk", "url", "reg", "msc", "sh", "appx", "msix", "iso", "img", "vhd")
TAILLE_MAXI_FICHIER = 500 * 1024 * 1024   # 500 Mo par fichier (à confirmer)

# Pièce toujours proposée à l'entreprise en plus des pièces attendues ; elle
# précise son libellé, qui devient une nouvelle pièce de la position au transfert.
PIECE_AUTRE = "Autre"

# États d'une position vus par l'entreprise, et leur libellé à l'écran.
ETAT_A_FOURNIR = "afournir"
ETAT_TRANSMIS = "transmis"
ETAT_EXAMEN = "examen"
ETAT_VISE = "vise"
LIBELLES_ETAT = {ETAT_A_FOURNIR: "À fournir",
                 ETAT_TRANSMIS: "Document transmis à Solares Bauen",
                 ETAT_EXAMEN: "En cours d'examen",
                 ETAT_VISE: "Visé"}

# Statuts d'une ligne de dépôt.
LIGNE_TRANSMISE = "transmis"
LIGNE_TRANSFEREE = "transfere"
LIGNE_REFUSEE = "refuse"

# Soumission libre : document que l'entreprise dépose hors des lignes prévues,
# sur la page Positions CCTP/Matériel (référence + désignation) ou Plans / notes
# de calcul (désignation). La ligne n'a pas de position tant que Solares Bauen
# ne l'a pas transférée (nouvelle position, ou position existante du lot).
LIBRE_CCTP = "cctp"
LIBRE_PLAN = "plan"


def _maintenant():
    """Date et heure actuelles, au format ISO (ex. "2026-10-30T14:05:12")."""
    return dt.datetime.now().isoformat(timespec="seconds")


def _date_fr(texte_iso):
    """"2026-10-30" ou "2026-10-30T14:05:12" -> "30/10/2026"."""
    jour = _date((texte_iso or "")[:10])
    if jour is None:
        return ""
    return jour.strftime("%d/%m/%Y")


def extension_fichier(nom):
    """Extension en minuscules, sans le point : "Plan.PDF" -> "pdf".
    Les points et espaces finaux sont ignorés, comme le fait Windows
    (« outil.exe. » est un .exe)."""
    nom = (nom or "").strip().rstrip(". ")
    return os.path.splitext(nom)[1].lower().lstrip(".")


def _libelle_position(position):
    """"3.4.1 Régulation et GTB" (ou la désignation seule pour un plan)."""
    return f"{position.get('pos') or ''} {position.get('des') or ''}".strip()


# ---------- Pages d'un PDF ----------

def pages_depuis_texte(texte, nb_pages=None):
    """Lit une liste de pages saisie par l'entreprise.
    Exemples : "12-30" -> 12 à 30 ; "5, 8-9" -> 5, 8, 9 ; "p. 3" -> 3.
    nb_pages : nombre de pages du PDF (pour refuser une page qui n'existe pas).
    Renvoie (liste des pages, "") ou ([], message d'erreur)."""
    texte = (texte or "").strip()
    if texte.lower().startswith("p."):
        texte = texte[2:]
    pages = []
    for morceau in texte.replace(";", ",").split(","):
        morceau = morceau.strip()
        if morceau == "":
            continue
        if "-" in morceau:
            debut_texte, fin_texte = morceau.split("-", 1)
        else:
            debut_texte, fin_texte = morceau, morceau
        try:
            debut = int(debut_texte.strip())
            fin = int(fin_texte.strip())
        except ValueError:
            return [], f"« {morceau} » n'est pas une page ou une plage de pages (ex. 12-30)."
        if debut < 1 or fin < debut:
            return [], f"La plage « {morceau} » n'est pas valable."
        if nb_pages is not None and fin > nb_pages:
            return [], f"La page {fin} n'existe pas (le fichier a {nb_pages} pages)."
        for numero in range(debut, fin + 1):
            if numero not in pages:
                pages.append(numero)
    if not pages:
        return [], "Aucune page indiquée."
    return pages, ""


def nombre_pages_pdf(contenu):
    """Nombre de pages d'un PDF (octets), ou None s'il est illisible."""
    try:
        return len(PdfReader(io.BytesIO(contenu)).pages)
    except Exception:   # PDF abîmé ou protégé : on le signale sans planter.
        return None


def extraire_pages(contenu, texte_pages):
    """Construit un nouveau PDF avec seulement les pages indiquées.
    Renvoie (octets du PDF, "") ou (None, message d'erreur)."""
    try:
        lecteur = PdfReader(io.BytesIO(contenu))
        nb_pages = len(lecteur.pages)
    except Exception:
        return None, "Le PDF est illisible."
    pages, erreur = pages_depuis_texte(texte_pages, nb_pages)
    if erreur:
        return None, erreur
    redacteur = PdfWriter()
    for numero in pages:
        redacteur.add_page(lecteur.pages[numero - 1])
    sortie = io.BytesIO()
    redacteur.write(sortie)
    return sortie.getvalue(), ""


# ---------- État miroir d'une position ----------

def _dernier_bordereau_position(position_id):
    """Dernier bordereau émis qui contient cette position :
    {id, date, libelle, avis, observations}, ou None."""
    dernier = None
    for visa in donnees.tous("visas", {"position_id": position_id}):
        bordereau = donnees.un("bordereaux", visa["bordereau_id"])
        if bordereau is None:
            continue
        if dernier is None or (bordereau["date"], bordereau["id"]) > (dernier["date"], dernier["id"]):
            dernier = {"id": bordereau["id"], "date": bordereau["date"],
                       "libelle": format_numero(bordereau["numero"]),
                       "avis": visa["avis"], "observations": visa["rem"]}
    return dernier


def _lignes_depot_position(position_id, statut=None):
    """Lignes de dépôt d'une position (éventuellement d'un statut donné), la plus
    récente d'abord, avec la date d'envoi et le chargé d'affaires de l'envoi."""
    filtre = {"position_id": position_id}
    if statut:
        filtre["statut"] = statut
    lignes = donnees.tous("depot_lignes", filtre)
    resultat = []
    for ligne in lignes:
        depot = donnees.un("depots", ligne["depot_id"])
        if depot is None:
            continue
        ligne["date_envoi"] = depot["date_envoi"]
        ligne["contact_nom"] = depot["contact_nom"]
        ligne["contact_email"] = depot["contact_email"]
        ligne["lot_id"] = depot["lot_id"]
        resultat.append(ligne)
    resultat.sort(key=lambda ligne: (ligne["date_envoi"], ligne["id"]), reverse=True)
    return resultat


def _derniere_ligne_depot(position_id, statut=None):
    """Ligne de dépôt la plus récente d'une position (éventuellement d'un statut
    donné), avec la date d'envoi et le chargé d'affaires ; ou None."""
    lignes = _lignes_depot_position(position_id, statut)
    if lignes:
        return lignes[0]
    return None


def _visa_emis(position_id, lot_id=None):
    """Le visa actuel de la position a-t-il été émis ? C'est le cas si un
    bordereau la contient ET qu'aucun transfert n'a eu lieu depuis.
    Renvoie le bordereau concerné (voir _dernier_bordereau_position) ou None."""
    bordereau = _dernier_bordereau_position(position_id)
    if bordereau is None:
        return None
    transfert = _derniere_ligne_depot(position_id, LIGNE_TRANSFEREE)
    if transfert and (transfert["date_traitement"] or "") > bordereau["date"]:
        return None
    # Ce visa a déjà été archivé (bouton « Nouveau visa ») : le visa actuel est un nouveau.
    if donnees.existe("positions", {"origine_id": position_id, "visa_bordereau_id": bordereau["id"]}):
        return None
    return bordereau


def visa_actuel(position_id, lot_id):
    """Bordereau du visa actuel d'une position s'il a été émis
    ({id, date, libelle, avis, observations}), sinon None (« Visa en cours »,
    son n° sera attribué à l'émission du prochain bordereau du lot)."""
    return _visa_emis(position_id, lot_id)


# ---------- produit déjà visé ailleurs ----------
# Quand une entreprise propose une marque et un type, on cherche si ce produit
# (ou un produit approchant) a déjà été visé sur une autre position : avis,
# projet, n° de visa, remarque. Seuls les visas ÉMIS (dans un bordereau) comptent.

PRODUITS_MAX = 5   # nombre de visas montrés dans l'encart du Suivi

# Avis qui jugent le produit. MQ (pièces manquantes) et SO (sans objet) ne disent
# rien du produit lui-même : ces visas ne sont pas montrés comme « déjà visé ».
AVIS_SUR_PRODUIT = ["VSO", "VAO", "VAOB", "REF"]


def _produit_compact(texte):
    """Texte réduit pour comparer deux produits : minuscules, sans accents, sans
    espaces ni ponctuation. Exemple : "Stratos 25/1-8" -> "stratos2518"."""
    resultat = ""
    for caractere in _norm(texte):
        if caractere.isalnum():
            resultat = resultat + caractere
    return resultat


def ressemblance_produit(marque_a, type_a, marque_b, type_b):
    """Compare deux produits (marque + type). Renvoie :
      - "identique"  : mêmes marque et type (accents, majuscules, ponctuation ignorés) ;
      - "approchant" : marques identiques ou très proches (faute de frappe) ET types dont
        l'un contient l'autre (« Stratos 25/1-8 » / « Stratos 25/1-8 PN10 ») ou très
        proches avec les mêmes nombres (« Alfea Excellia » / « Alféa Exellia ») ;
      - "" : autre produit (ou marque / type manquant).
    Les nombres d'un type désignent souvent la taille ou la puissance : « Stratos 25/1-8 »
    et « Stratos 30/1-8 » ne sont donc PAS rapprochés."""
    marque_a, marque_b = _produit_compact(marque_a), _produit_compact(marque_b)
    type_a, type_b = _produit_compact(type_a), _produit_compact(type_b)
    if not marque_a or not marque_b or not type_a or not type_b:
        return ""
    if marque_a != marque_b and difflib.SequenceMatcher(None, marque_a, marque_b).ratio() < 0.85:
        return ""
    if type_a == type_b:
        if marque_a == marque_b:
            return "identique"
        return "approchant"
    if len(type_a) <= len(type_b):
        court, long = type_a, type_b
    else:
        court, long = type_b, type_a
    if len(court) >= 4 and court in long:
        return "approchant"
    memes_nombres = re.findall(r"\d+", type_a) == re.findall(r"\d+", type_b)
    if memes_nombres and difflib.SequenceMatcher(None, type_a, type_b).ratio() >= 0.85:
        return "approchant"
    return ""


def visas_du_meme_produit(position, limite=PRODUITS_MAX):
    """Visas déjà émis, sur d'autres positions, pour le produit proposé par
    l'entreprise sur cette position (marque + type, voir ressemblance_produit).
    Les visas de la position elle-même (même lot, même référence) sont écartés ;
    pour une autre position, seul son dernier visa émis qui juge le produit compte
    (avis VSO, VAO, VAOB ou REF : voir AVIS_SUR_PRODUIT).
    Renvoie au plus `limite` éléments, du plus récent au plus ancien :
    {ressemblance, avis, remarque, date (AAAA-MM-JJ), numero ("VISA N°02"),
     projet, projet_nom, lot, marque, type, chef (nom du chef de projet du
     projet, responsable de ce visa), equipe (son équipe, "" sans équipe)}."""
    if not _produit_compact(position.get("marque")) or not _produit_compact(position.get("typeprop")):
        return []
    reference = (position.get("pos") or "").strip()
    # Les visas émis (un par position et par bordereau), avec le produit proposé à l'émission.
    bordereaux_par_id = {}
    for bordereau in donnees.tous("bordereaux"):
        bordereaux_par_id[bordereau["id"]] = bordereau
    trouves = {}
    for candidat in donnees.tous("visas", {"avis": donnees.Dans(AVIS_SUR_PRODUIT)}):
        if candidat["position_id"] == position.get("id"):
            continue
        cle = (candidat["lot_id"], candidat["pos"])
        if candidat["lot_id"] == position.get("lot_id") and cle[1] == reference:
            continue   # la position elle-même (ses anciens visas) : pas « ailleurs »
        bordereau = bordereaux_par_id.get(candidat["bordereau_id"])
        if bordereau is None:
            continue
        ressemblance = ressemblance_produit(position.get("marque"), position.get("typeprop"),
                                            candidat["marque"], candidat["typeprop"])
        if not ressemblance:
            continue
        date, numero = bordereau["date"], format_numero(bordereau["numero"])
        avis, remarque = candidat["avis"], candidat["rem"]
        if cle in trouves and trouves[cle]["date"] >= date[:10]:
            continue   # on garde le visa le plus récent de chaque position
        # Projet, son chef de projet et son équipe : pour joindre le responsable de ce visa.
        projet = get_projet(candidat["projet"])
        chef = get_chef(projet["chef"]) if projet else None
        equipe = donnees.un("teams", chef["team_id"]) if chef else None
        lot = get_lot(candidat["lot_id"])
        trouves[cle] = {"ressemblance": ressemblance, "avis": avis, "remarque": remarque,
                        "date": date[:10], "numero": numero, "projet": candidat["projet"],
                        "projet_nom": projet["nom"] if projet else "",
                        "lot": libelle_lot(lot) if lot else "",
                        "marque": candidat["marque"], "type": candidat["typeprop"],
                        "chef": (chef["nom"] or "") if chef else "",
                        "equipe": (equipe["nom"] or "") if equipe else ""}
    resultat = sorted(trouves.values(), key=lambda visa: visa["date"], reverse=True)
    return resultat[:limite]


def _statut_miroir(position):
    """État d'une position vu par l'entreprise (voir statut_miroir)."""
    bordereau = _dernier_bordereau_position(position["id"])
    lignes = _lignes_depot_position(position["id"])
    derniere = lignes[0] if lignes else None
    transfert = None
    for ligne in lignes:
        if ligne["statut"] == LIGNE_TRANSFEREE:
            transfert = ligne
            break
    rappels_ouverts = donnees.tous("rappels_sb", {"position_id": position["id"], "cloture": 0}, tri="id")
    rappel = rappels_ouverts[-1] if rappels_ouverts else None
    date_bordereau = bordereau["date"] if bordereau else ""

    statut = {"etat": ETAT_A_FOURNIR, "depuis": "", "avis": "", "date_visa": "",
              "bordereau": "", "bordereau_id": None, "observations": "", "refus": None}
    if bordereau:
        statut["avis"] = bordereau["avis"]
        statut["date_visa"] = bordereau["date"][:10]
        statut["bordereau"] = bordereau["libelle"]
        statut["bordereau_id"] = bordereau["id"]
        statut["observations"] = bordereau["observations"]

    if derniere and derniere["statut"] == LIGNE_TRANSMISE:
        # 1. Un envoi attend d'être pris en charge par Solares Bauen.
        statut["etat"] = ETAT_TRANSMIS
        statut["depuis"] = derniere["date_envoi"]
    elif transfert and (transfert["date_traitement"] or "") > date_bordereau:
        # 2. Transféré sur la plateforme, pas encore de bordereau depuis.
        statut["etat"] = ETAT_EXAMEN
        statut["depuis"] = transfert["date_traitement"]
    elif rappel and rappel["date_depot"] > date_bordereau[:10]:
        # 3. Documents reçus par un autre canal (dépôt fait par SB), en attente de visa.
        statut["etat"] = ETAT_EXAMEN
        statut["depuis"] = rappel["date_depot"]
    elif bordereau:
        # 4. Visé : date et avis du dernier bordereau émis.
        statut["etat"] = ETAT_VISE
        statut["depuis"] = bordereau["date"]

    # Dernier envoi refusé (et pas encore suivi d'un bordereau) : motif affiché.
    if (derniere and derniere["statut"] == LIGNE_REFUSEE
            and (derniere["date_traitement"] or "") > date_bordereau):
        statut["refus"] = {"date_envoi": derniere["date_envoi"],
                           "date": derniere["date_traitement"],
                           "motif": derniere["motif_refus"] or "",
                           "contact": derniere["contact_nom"] or ""}
    return statut


def statut_miroir(position_id):
    """État d'une position vu par l'entreprise sur le portail :
    {etat, depuis, avis, date_visa, bordereau, observations, refus}
      etat : afournir | transmis | examen | vise (libellés : LIBELLES_ETAT)
      avis / date_visa / bordereau / observations : dernier bordereau émis
      refus : {date_envoi, date, motif, contact} si le dernier envoi a été refusé."""
    position = get_position(position_id)
    if position is None:
        return None
    return _statut_miroir(position)


def peut_deposer(statut):
    """Une entreprise peut déposer sur une ligne « À fournir » ou déjà visée ;
    pas sur une ligne transmise ou en cours d'examen."""
    return statut["etat"] in (ETAT_A_FOURNIR, ETAT_VISE)


def get_miroir_lot(lot_id):
    """Positions ACTIVES d'un lot, chacune avec sa clé "miroir" (statut_miroir).
    C'est le tableau affiché à l'entreprise sur le portail."""
    lot = get_lot(lot_id)
    if lot is None:
        return []
    positions = get_positions(lot["projet"], lot_id)
    for position in positions:
        position["miroir"] = _statut_miroir(position)
    return positions


# ---------- 1. Envoi depuis le portail ----------

def _verifier_fichier(nom, contenu):
    """Contrôle un fichier envoyé. Renvoie "" s'il est accepté, sinon le motif.
    Un ZIP doit être lisible et ne contenir aucun fichier d'un type interdit."""
    if extension_fichier(nom) in EXTENSIONS_INTERDITES:
        return f"« {nom} » : ce type de fichier est interdit."
    if not contenu:
        return f"« {nom} » est vide."
    if len(contenu) > TAILLE_MAXI_FICHIER:
        return f"« {nom} » dépasse {TAILLE_MAXI_FICHIER // (1024 * 1024)} Mo."
    # Serveur de fichiers (Bifrost) : il n'accepte qu'une liste de types et une taille maximale.
    acceptees = stockage.extensions_acceptees()
    if acceptees is not None and "." + extension_fichier(nom) not in acceptees:
        liste = ", ".join(sorted(extension.lstrip(".") for extension in acceptees))
        return f"« {nom} » : type de fichier non accepté (acceptés : {liste})."
    taille_maxi = stockage.taille_maximale()
    if taille_maxi is not None and len(contenu) > taille_maxi:
        return f"« {nom} » dépasse {taille_maxi // (1024 * 1024)} Mo."
    if extension_fichier(nom) == "zip":
        try:
            with zipfile.ZipFile(io.BytesIO(contenu)) as archive:
                noms_internes = archive.namelist()
        except (zipfile.BadZipFile, OSError):
            return f"« {nom} » n'est pas un ZIP lisible."
        for nom_interne in noms_internes:
            if extension_fichier(nom_interne) in EXTENSIONS_INTERDITES:
                return f"« {nom} » contient un type de fichier interdit (« {nom_interne} »)."
    return ""


def est_plan(position):
    """Plan / note de calcul = position sans référence CCTP."""
    return not (position.get("pos") or "").strip()


def _verifier_ligne_libre(ligne):
    """Contrôles d'une soumission libre (voir enregistrer_envoi) : désignation,
    référence pour une position CCTP/Matériel, fichiers. Renvoie la liste des erreurs."""
    libre = ligne["libre"]
    type_libre = libre.get("type")
    if type_libre not in (LIBRE_CCTP, LIBRE_PLAN):
        return ["Soumission libre : type de document inconnu."]
    reference = (libre.get("pos") or "").strip()
    designation = (libre.get("des") or "").strip()
    libelle = f"Document non prévu « {designation or '…'} »"
    erreurs = []
    if not designation:
        erreurs.append("Document non prévu : indiquez sa désignation.")
    if type_libre == LIBRE_CCTP and not reference:
        erreurs.append(f"{libelle} : indiquez la référence CCTP (« HC » si hors CCTP).")
    if ligne.get("extraits"):
        erreurs.append(f"{libelle} : pas de fichier commun pour un document non prévu.")
    fichiers = ligne.get("fichiers") or []
    if type_libre == LIBRE_PLAN:
        if ligne.get("pieces"):
            erreurs.append(f"{libelle} : pas de pièce à choisir pour un plan ou une note de calcul.")
        if len(fichiers) != 1:
            erreurs.append(f"{libelle} : déposez un seul fichier (PDF, ZIP…).")
    elif not fichiers:
        erreurs.append(f"{libelle} : déposez au moins un fichier.")
    for fichier in fichiers:
        erreur = _verifier_fichier(fichier["nom"], fichier["contenu"])
        if erreur:
            erreurs.append(erreur)
    return erreurs


def _position_de_ligne(ligne):
    """Position d'une ligne de dépôt (dictionnaire). Soumission libre pas encore
    transférée : une position « à créer », sans identifiant, avec la référence et
    la désignation saisies par l'entreprise (clé "libre" = type)."""
    if ligne.get("position_id"):
        return get_position(ligne["position_id"])
    return {"id": None, "pos": ligne.get("libre_pos") or "", "des": ligne.get("libre_des") or "",
            "att": [], "avis": "", "libre": ligne.get("libre_type") or LIBRE_CCTP}


def enregistrer_envoi(entreprise_id, lot_id, lignes, fichiers_communs=None):
    """Enregistre un envoi fait sur le portail. Rien n'est enregistré si un
    seul contrôle échoue (l'entreprise corrige puis renvoie).
    - lignes : une par position cochée :
        {"position_id", "pieces": [noms des pièces attendues concernées,
                                   ou PIECE_AUTRE],
         "autre": libellé de la pièce « Autre » (obligatoire si cochée),
         "commentaire", "fichiers": [{"nom", "contenu"}],      # fichiers propres
         "extraits": [{"nom": fichier commun, "extrait": "12-30"}]}
      Soumission libre (document non prévu) : "libre": {"type": LIBRE_CCTP ou
      LIBRE_PLAN, "pos", "des"} à la place de "position_id" ; pièces = libellés
      libres (nature du document, facultative) ; fichiers propres seulement.
    - fichiers_communs : [{"nom", "contenu"}] (gros PDF ou ZIP partagé).
    Un extrait = pages d'un PDF ou fichier dans un ZIP ; obligatoire si le
    fichier commun sert à plusieurs lignes ; sans objet pour un autre type.
    Position CCTP : au moins une pièce. Plan / note de calcul : pas de pièce à
    choisir, UN seul fichier propre (PDF, ZIP…), pas de dossier commun.
    Le chargé d'affaires de l'envoi est celui du lot (il reçoit le mail de refus).
    Renvoie (True, id du dépôt) ou (False, [liste des erreurs])."""
    erreurs = []
    lot = get_lot(lot_id)
    if lot is None or lot.get("entreprise_id") != entreprise_id:
        return False, ["Ce lot n'est pas accessible à votre entreprise."]
    projet = get_projet(lot["projet"])
    if projet is None or projet.get("archive"):
        return False, ["Ce projet n'accepte plus de dépôt."]

    # --- Chargé d'affaires du lot ---
    contact = get_contact_lot(lot_id)
    if contact is None:
        erreurs.append("Désignez le chargé d'affaires du lot (en haut de la page).")
    if not lignes:
        erreurs.append("Cochez au moins une ligne.")

    # --- Fichiers communs : contrôle, nombre de pages, nombre d'utilisations ---
    communs = {}
    for fichier in fichiers_communs or []:
        erreur = _verifier_fichier(fichier["nom"], fichier["contenu"])
        if erreur:
            erreurs.append(erreur)
        communs[fichier["nom"]] = fichier
    utilisations = {}
    for ligne in lignes:
        for extrait in ligne.get("extraits") or []:
            utilisations[extrait["nom"]] = utilisations.get(extrait["nom"], 0) + 1
    nb_pages = {}
    for nom in communs:
        if extension_fichier(nom) == "pdf":
            nb_pages[nom] = nombre_pages_pdf(communs[nom]["contenu"])
            if nb_pages[nom] is None and utilisations.get(nom, 0) > 0:
                erreurs.append(f"« {nom} » n'est pas un PDF lisible.")
        if utilisations.get(nom, 0) == 0:
            erreurs.append(f"« {nom} » n'est rattaché à aucune ligne.")

    # --- Chaque ligne ---
    positions_du_lot = {}
    for position in get_miroir_lot(lot_id):
        positions_du_lot[position["id"]] = position
    deja_vues = []
    for ligne in lignes:
        if ligne.get("libre"):
            erreurs.extend(_verifier_ligne_libre(ligne))
            continue
        position = positions_du_lot.get(ligne.get("position_id"))
        if position is None:
            erreurs.append("Une des lignes n'appartient pas à ce lot.")
            continue
        libelle = _libelle_position(position)
        if position["id"] in deja_vues:
            erreurs.append(f"{libelle} : ligne présente deux fois dans l'envoi.")
        deja_vues.append(position["id"])
        if not peut_deposer(position["miroir"]):
            erreurs.append(f"{libelle} : un envoi est déjà transmis ou en cours d'examen.")
        noms_attendus = []
        for piece in position["att"]:
            noms_attendus.append(piece["n"])
        if est_plan(position):
            # Plan / note de calcul : le document EST la pièce ; un seul fichier.
            if ligne.get("pieces"):
                erreurs.append(f"{libelle} : pas de pièce à choisir pour un plan ou une note de calcul.")
            if ligne.get("extraits") or len(ligne.get("fichiers") or []) != 1:
                erreurs.append(f"{libelle} : déposez un seul fichier (PDF, ZIP…).")
        else:
            if not ligne.get("pieces"):
                erreurs.append(f"{libelle} : choisissez au moins une pièce.")
            for piece in ligne.get("pieces") or []:
                if piece == PIECE_AUTRE:
                    if not (ligne.get("autre") or "").strip():
                        erreurs.append(f"{libelle} : précisez la pièce « {PIECE_AUTRE} ».")
                elif piece not in noms_attendus:
                    erreurs.append(f"{libelle} : « {piece} » ne fait pas partie des pièces attendues.")
            if not ligne.get("fichiers") and not ligne.get("extraits"):
                erreurs.append(f"{libelle} : déposez au moins un fichier.")
        for fichier in ligne.get("fichiers") or []:
            erreur = _verifier_fichier(fichier["nom"], fichier["contenu"])
            if erreur:
                erreurs.append(erreur)
        for extrait in ligne.get("extraits") or []:
            nom = extrait["nom"]
            texte = (extrait.get("extrait") or "").strip()
            if nom not in communs:
                erreurs.append(f"{libelle} : « {nom} » ne fait pas partie du dossier commun.")
                continue
            type_fichier = extension_fichier(nom)
            if type_fichier == "pdf" and texte and nb_pages.get(nom):
                pages, erreur = pages_depuis_texte(texte, nb_pages[nom])
                if erreur:
                    erreurs.append(f"{libelle} : {erreur}")
            if type_fichier in ("pdf", "zip") and not texte and utilisations[nom] > 1:
                if type_fichier == "pdf":
                    quoi = "les pages"
                else:
                    quoi = "le fichier dans le ZIP"
                erreurs.append(f"{libelle} : indiquez {quoi} de « {nom} ».")
    if erreurs:
        return False, erreurs

    # --- Tout est bon : enregistrement (contenu des fichiers communs stocké une fois) ---
    # 1. Fichiers d'abord (sur Bifrost) : si l'un est refusé, rien n'est inscrit en base.
    dossier = (projet["code"], "depots")
    try:
        references_communes = {}
        for nom in communs:
            references_communes[nom] = stockage.enregistrer(communs[nom]["contenu"], nom, dossier)
        references_propres = []
        for ligne in lignes:
            references = []
            for fichier in ligne.get("fichiers") or []:
                references.append(stockage.enregistrer(fichier["contenu"], fichier["nom"], dossier))
            references_propres.append(references)
    except stockage.ErreurStockage as erreur:
        return False, [str(erreur)]
    # 2. Puis l'envoi, ses lignes et leurs fichiers dans la base.
    depot_id = donnees.ajouter("depots", {
        "entreprise_id": entreprise_id, "projet": projet["code"], "lot_id": lot_id,
        "contact_id": contact["id"], "contact_nom": nom_avec_civilite(contact),
        "contact_email": contact["email"], "date_envoi": _maintenant()})
    _enregistrer_lignes_envoi(depot_id, lignes, communs, references_communes, references_propres)
    return True, depot_id


def _enregistrer_lignes_envoi(depot_id, lignes, communs, references_communes, references_propres):
    """Lignes et fichiers d'un envoi (voir enregistrer_envoi), dont les contenus
    sont déjà rangés : references_* = références rendues par stockage.py."""
    for rang, ligne in enumerate(lignes):
        # La pièce « Autre » est enregistrée sous le libellé saisi par l'entreprise.
        pieces = []
        for piece in ligne.get("pieces") or []:
            if piece == PIECE_AUTRE:
                piece = ligne["autre"].strip()
            if piece not in pieces:
                pieces.append(piece)
        # Soumission libre : pas de position, la référence et la désignation saisies.
        libre = ligne.get("libre") or {}
        if libre:
            position_id = None
        else:
            position_id = ligne["position_id"]
        reference_libre = ""
        if libre.get("type") == LIBRE_CCTP:
            reference_libre = (libre.get("pos") or "").strip()
        ligne_id = donnees.ajouter("depot_lignes", {
            "depot_id": depot_id, "position_id": position_id, "pieces": pieces,
            "commentaire": (ligne.get("commentaire") or "").strip(), "statut": LIGNE_TRANSMISE,
            "libre_type": libre.get("type") or "", "libre_pos": reference_libre,
            "libre_des": (libre.get("des") or "").strip()})
        for numero, fichier in enumerate(ligne.get("fichiers") or []):
            donnees.ajouter("depot_fichiers", {
                "depot_ligne_id": ligne_id, "nom": _san_file(fichier["nom"]),
                "taille": len(fichier["contenu"]), "contenu_id": references_propres[rang][numero],
                "commun": 0})
        for extrait in ligne.get("extraits") or []:
            texte = (extrait.get("extrait") or "").strip()
            if extension_fichier(extrait["nom"]) not in ("pdf", "zip"):
                texte = ""   # Excel, DWG... : transmis en entier
            donnees.ajouter("depot_fichiers", {
                "depot_ligne_id": ligne_id, "nom": _san_file(extrait["nom"]),
                "taille": len(communs[extrait["nom"]]["contenu"]),
                "contenu_id": references_communes[extrait["nom"]], "extrait": texte, "commun": 1})


# ---------- 2. Page « Dépôts reçus » ----------

def _fichiers_ligne_depot(ligne_id):
    """Fichiers d'une ligne de dépôt : propres d'abord, puis extraits du dossier commun."""
    return donnees.tous("depot_fichiers", {"depot_ligne_id": ligne_id}, tri=("commun", "id"))


def get_depots_en_attente(chefs=None):
    """Envois qui ont encore des lignes « transmis », le plus ancien en premier.
    - chefs : liste de codes de chefs de projet (Mes projets / Équipe) ;
      None = tous les projets.
    Chaque envoi : champs du dépôt + entreprise, projet_nom, chef, lot (dict),
    echeance (« à viser avant le » = date d'envoi + délai du lot en jours ouvrés)
    et lignes : [{id, position (dict), pieces, commentaire, visa_emis, fichiers}]
    où visa_emis = bordereau du visa actuel (qui sera archivé) ou None.
    Soumission libre : position « à créer » (voir _position_de_ligne)."""
    lignes_par_depot = {}
    for ligne in donnees.tous("depot_lignes", {"statut": LIGNE_TRANSMISE}, tri="id"):
        lignes_par_depot.setdefault(ligne["depot_id"], []).append(ligne)
    if not lignes_par_depot:
        return []
    envois = []
    for depot in donnees.tous("depots", {"id": donnees.Dans(list(lignes_par_depot))},
                              tri=("date_envoi", "id")):
        projet = get_projet(depot["projet"])
        lot = get_lot(depot["lot_id"])
        if projet is None or lot is None:
            continue
        if chefs is not None and projet["chef"] not in chefs:
            continue
        entreprise = donnees.un("entreprises", depot["entreprise_id"])
        depot["entreprise"] = entreprise["nom"] if entreprise else ""
        depot["projet_nom"] = projet["nom"]
        depot["chef"] = projet["chef"]
        depot["lot"] = lot
        delai = int(lot["delai_visa_sb"] or DELAI_VISA_SB)
        depot["echeance"] = calendrier.ajouter_jours_ouvres(
            dt.date.fromisoformat(depot["date_envoi"][:10]), delai).isoformat()
        depot["lignes"] = lignes_par_depot[depot["id"]]
        envois.append(depot)
    # Détail de chaque ligne.
    for depot in envois:
        for ligne in depot["lignes"]:
            ligne["position"] = _position_de_ligne(ligne)
            if ligne["position_id"]:
                ligne["visa_emis"] = _visa_emis(ligne["position_id"], depot["lot_id"])
            else:
                ligne["visa_emis"] = None   # soumission libre : pas encore de position
            ligne["fichiers"] = _fichiers_ligne_depot(ligne["id"])
    return envois


def nb_lignes_en_attente(chefs=None):
    """Nombre de lignes à transférer ou refuser (compteur du menu et du Dashboard)."""
    total = 0
    for depot in get_depots_en_attente(chefs):
        total = total + len(depot["lignes"])
    return total


def lire_fichier_depot(fichier_id):
    """Contenu d'un fichier déposé : (nom, octets), ou (None, None)."""
    fichier = donnees.un("depot_fichiers", fichier_id)
    if fichier is None:
        return None, None
    return fichier["nom"], stockage.lire(fichier["contenu_id"])


def _position_pour_ligne_libre(ligne, destination):
    """Soumission libre au transfert : position qui reçoit les documents.
    destination = {"position_id": id} (position existante du même lot) ou
    {"trame": nom} (nouvelle position) ; sans précision : nouvelle position avec
    la trame proposée pour sa désignation (« Autre document » pour un plan ou une
    note de calcul). La ligne de dépôt est ensuite rattachée à cette position.
    Renvoie (identifiant de la position, nouvelle position ?, message d'erreur)."""
    destination = destination or {}
    if destination.get("position_id"):
        position = get_position(destination["position_id"])
        if position is None or position.get("archive") or position["lot_id"] != ligne["lot_id"]:
            return None, False, "La position choisie n'appartient pas à ce lot."
        position_id = position["id"]
        nouvelle = False
    else:
        lot = get_lot(ligne["lot_id"])
        if ligne["libre_type"] == LIBRE_PLAN:
            reference = ""
            trame = destination.get("trame") or TRAME_AUTRE
        else:
            reference = ligne["libre_pos"] or ""
            trame = destination.get("trame") or suggest_trame(ligne["libre_des"])
        position_id = add_position(lot["projet"], lot["id"], reference, ligne["libre_des"], trame)
        nouvelle = True
    donnees.changer("depot_lignes", ligne["id"], {"position_id": position_id})
    return position_id, nouvelle, ""


def transferer_lignes(ligne_ids, traite_par="", destinations=None):
    """Transfère des lignes de dépôt vers la plateforme (bouton « Transférer »).
    destinations : {ligne_id: {"position_id": id} ou {"trame": nom}} pour les
    soumissions libres (voir _position_pour_ligne_libre).
    Pour chaque ligne encore « transmis » :
      1. si le visa actuel a été émis : copie dans « Anciens visas », et la date
         du visa est vidée (nouveau cycle) ; sinon les documents rejoignent le
         visa en cours ;
      2. les fichiers sont ajoutés aux Documents de la position ; pour un fichier
         commun avec des pages indiquées, seules ces pages sont copiées ;
      3. les pièces déclarées passent « À vérifier » (date = date d'envoi) ;
      4. le rappel SB est ouvert à la date d'envoi.
    Renvoie une liste de comptes rendus : [{ligne_id, libelle, archive,
    bordereau, nb_fichiers, nouvelle (position créée), erreur}]."""
    comptes_rendus = []
    for ligne_id in ligne_ids:
        compte_rendu = {"ligne_id": ligne_id, "libelle": "", "archive": False,
                        "bordereau": "", "nb_fichiers": 0, "nouvelle": False, "erreur": ""}
        comptes_rendus.append(compte_rendu)
        ligne = donnees.un("depot_lignes", ligne_id)
        depot = donnees.un("depots", ligne["depot_id"]) if ligne else None
        if depot is not None:
            ligne["date_envoi"] = depot["date_envoi"]
            ligne["lot_id"] = depot["lot_id"]
        if ligne is None or depot is None or ligne["statut"] != LIGNE_TRANSMISE:
            compte_rendu["erreur"] = "Ligne déjà traitée ou introuvable."
            continue
        position_id = ligne["position_id"]
        if not position_id:
            # Soumission libre : nouvelle position, ou position existante choisie par SB.
            destination = (destinations or {}).get(ligne_id)
            position_id, nouvelle, erreur = _position_pour_ligne_libre(ligne, destination)
            if erreur:
                compte_rendu["erreur"] = erreur
                continue
            compte_rendu["nouvelle"] = nouvelle
        position = get_position(position_id)
        if position is None or position.get("archive"):
            compte_rendu["erreur"] = "La position n'existe plus."
            continue
        compte_rendu["libelle"] = _libelle_position(position)
        lot = get_lot(ligne["lot_id"])
        date_reception = ligne["date_envoi"][:10]
        pieces = list(ligne["pieces"])

        # 1. Ancien visa émis -> « Anciens visas » (avant d'ajouter les fichiers).
        bordereau = _visa_emis(position["id"], lot["id"])
        if bordereau is not None:
            archive_position(position["id"])
            position["datevisa"] = ""
            compte_rendu["archive"] = True
            compte_rendu["bordereau"] = bordereau["libelle"]

        # 2. Fichiers -> Documents de la position.
        noms_ajoutes = []
        for fichier in _fichiers_ligne_depot(ligne_id):
            nom = fichier["nom"]
            reference = fichier["contenu_id"]
            taille = fichier["taille"]
            if fichier["commun"] and fichier["extrait"] and extension_fichier(nom) == "pdf":
                extrait, erreur = extraire_pages(stockage.lire(reference), fichier["extrait"])
                if extrait is not None:
                    base = os.path.splitext(nom)[0]
                    nom_extrait = _san_file(f"{base} p.{fichier['extrait'].replace(' ', '')}.pdf")
                    try:
                        reference = stockage.enregistrer(extrait, nom_extrait,
                                                         (position["projet"], "documents"))
                        nom = nom_extrait
                        taille = len(extrait)
                    except stockage.ErreurStockage:
                        pass   # serveur de fichiers indisponible : le dossier commun est rattaché en entier
            _ajouter_version_fichier(position["id"], json.dumps(pieces, ensure_ascii=False), nom,
                                     next_version(position["id"], nom), date_reception, taille, reference)
            noms_ajoutes.append(nom)
        donnees.changer("depot_lignes", ligne_id, {"statut": LIGNE_TRANSFEREE,
                                                   "date_traitement": _maintenant(),
                                                   "traite_par": traite_par})
        compte_rendu["nb_fichiers"] = len(noms_ajoutes)

        # 3. Pièces « À vérifier » (une pièce « Autre » devient une nouvelle pièce
        #    de la position ; un plan sans pièce déclarée couvre toutes ses pièces) ;
        # 4. rappel SB depuis la date d'envoi.
        noms_existants = []
        for piece in position["att"]:
            noms_existants.append(piece["n"])
        for nom_piece in pieces:
            if nom_piece not in noms_existants:
                position["att"].append({"n": nom_piece, "s": STATUT_A_VERIFIER, "d": date_reception})
        marquer_a_verifier(position, pieces, date_reception)
        save_position(position)
        ouvrir_rappel_sb(position["projet"], lot, position["id"], noms_ajoutes, date_reception)
    return comptes_rendus


def refuser_lignes(ligne_ids, motif, traite_par=""):
    """Refuse des lignes de dépôt (rien n'entre dans la plateforme). Le motif est
    obligatoire : l'entreprise le voit sur le portail, et il est repris dans le
    brouillon de mail au chargé d'affaires (build_eml_refus).
    Renvoie (True, nombre de lignes refusées) ou (False, message)."""
    motif = (motif or "").strip()
    if motif == "":
        return False, "Le motif du refus est obligatoire."
    nombre = 0
    for ligne_id in ligne_ids:
        ligne = donnees.un("depot_lignes", ligne_id)
        if ligne is None or ligne["statut"] != LIGNE_TRANSMISE:
            continue
        donnees.changer("depot_lignes", ligne_id, {"statut": LIGNE_REFUSEE,
                                                   "date_traitement": _maintenant(),
                                                   "traite_par": traite_par, "motif_refus": motif})
        nombre = nombre + 1
    return True, nombre


def build_eml_refus(ligne_ids):
    """Brouillon de mail (.eml, ouvert dans Outlook) prévenant le chargé
    d'affaires que des documents n'ont pas été acquis, avec le motif.
    Destinataire : le chargé d'affaires de l'envoi ; personne en copie.
    Pas de formule de politesse ni de signature (comme la relance).
    Les lignes doivent venir du même envoi. Renvoie les octets, ou None."""
    lignes = []
    for ligne_id in ligne_ids:
        ligne = donnees.un("depot_lignes", ligne_id)
        if ligne is not None:
            lignes.append(ligne)
    if not lignes:
        return None
    depot = donnees.un("depots", lignes[0]["depot_id"])
    projet = get_projet(depot["projet"])
    lot = get_lot(depot["lot_id"])
    libelle = libelle_lot(lot)

    # Un seul motif pour tout le refus (cas courant), sinon un motif par ligne.
    motifs = []
    for ligne in lignes:
        if ligne["motif_refus"] not in motifs:
            motifs.append(ligne["motif_refus"])
    puces = []
    for ligne in lignes:
        position = _position_de_ligne(ligne) or {}
        texte = "   •  " + _libelle_position(position)
        if len(motifs) > 1:
            texte = texte + " — " + (ligne["motif_refus"] or "")
        puces.append(texte)
    corps = (
        f"Bonjour {depot['contact_nom']},\n\n"
        f"Les documents que vous avez déposés le {_date_fr(depot['date_envoi'])} sur "
        f"{NOM_PORTAIL} pour le {libelle} de l'opération {projet['nom']} "
        f"n'ont pas pu être acquis pour les positions suivantes :\n\n"
        + "\n".join(puces) + "\n\n")
    if len(motifs) == 1:
        corps = corps + f"Motif : {motifs[0]}\n\n"
    corps = corps + f"Merci de déposer à nouveau ces éléments sur la {NOM_PORTAIL}.\n"
    sujet = f"{projet['nom']} — {libelle} — Documents non acquis"
    contenu_eml = (f"To: {_entete_mail(depot['contact_email'])}\r\nSubject: {_entete_mail(sujet)}\r\n"
                   f"X-Unsent: 1\r\nContent-Type: text/plain; charset=utf-8\r\n\r\n{corps}")
    return contenu_eml.encode("utf-8")


# ---------- 3. Historique et journal ----------

def _resume_ligne(ligne):
    """Complète une ligne de dépôt (dictionnaire) pour l'affichage : libellé de
    la position, nombre de fichiers, projet / lot / entreprise. Soumission libre
    pas encore transférée : référence et désignation saisies, « (document non prévu) »."""
    if ligne["position_id"]:
        position = donnees.un("positions", ligne["position_id"])
        ligne["libelle"] = _libelle_position(position) if position else "(position supprimée)"
    else:
        libelle = _libelle_position({"pos": ligne.get("libre_pos"), "des": ligne.get("libre_des")})
        ligne["libelle"] = libelle + " (document non prévu)"
    ligne["nb_fichiers"] = donnees.compter("depot_fichiers", {"depot_ligne_id": ligne["id"]})
    return ligne


def get_historique_envois(entreprise_id, lot_id):
    """Envois d'une entreprise sur un lot (portail, « Mes envois »), du plus
    récent au plus ancien : une entrée par ligne avec date_envoi, contact_nom,
    libelle, nb_fichiers, statut, date_traitement, motif_refus."""
    resultat = []
    depots = donnees.tous("depots", {"entreprise_id": entreprise_id, "lot_id": lot_id},
                          tri=("date_envoi", "id"))
    depots.reverse()
    for depot in depots:
        for ligne in donnees.tous("depot_lignes", {"depot_id": depot["id"]}, tri="id"):
            ligne["date_envoi"] = depot["date_envoi"]
            ligne["contact_nom"] = depot["contact_nom"]
            resultat.append(_resume_ligne(ligne))
    return resultat


def get_journal_depots(chefs=None, limite=15):
    """Derniers transferts et refus (page Dépôts reçus), du plus récent au plus
    ancien. chefs : liste de codes de chefs de projet, None = tous."""
    lignes = donnees.tous("depot_lignes", {"statut": donnees.Dans([LIGNE_TRANSFEREE, LIGNE_REFUSEE])},
                          tri=("date_traitement", "id"))
    lignes.reverse()
    resultat = []
    for ligne in lignes:
        depot = donnees.un("depots", ligne["depot_id"])
        if depot is None:
            continue
        projet = get_projet(depot["projet"])
        lot = get_lot(depot["lot_id"])
        if projet is None or lot is None:
            continue
        if chefs is not None and projet["chef"] not in chefs:
            continue
        for champ in ("date_envoi", "contact_nom", "projet", "lot_id", "entreprise_id"):
            ligne[champ] = depot[champ]
        ligne["chef"] = projet["chef"]
        ligne["lot_numero"] = lot["lot_numero"]
        entreprise = donnees.un("entreprises", depot["entreprise_id"])
        ligne["entreprise"] = entreprise["nom"] if entreprise else None
        resultat.append(_resume_ligne(ligne))
        if len(resultat) >= limite:
            break
    return resultat
