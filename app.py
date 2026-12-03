# -*- coding: utf-8 -*-
"""
TAFIROHA en ligne — application web (MVP)

Application WSGI pure Python (stdlib + Jinja2) :
- Authentification par session (cookie + table sessions en base)
- Rôle "admin" (cabinet comptable) : voit tous les clients
- Rôle "client" : voit uniquement ses propres exercices / historique
- Saisie de balance (import CSV) par exercice, pour les périodes N et N1
- Calcul du BILAN et du RESULTAT à partir des formules du fichier Excel
  d'origine (voir calc_engine.py), exactement comme la feuille
  "TABLE DE CONVERSION" du classeur.
"""
import copy
import csv
import json
import io
import os
import re
import zipfile
from datetime import datetime
from urllib.parse import parse_qs, urlencode
from wsgiref.simple_server import make_server
from jinja2 import Environment, FileSystemLoader
import openpyxl

import db
import calc_engine as ce
import xml_engine as xe
import revision
import quotas
import dossier

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
jinja_env = Environment(loader=FileSystemLoader(os.path.join(BASE_DIR, "templates")))
STATIC_DIR = os.path.join(BASE_DIR, "static_files")


# ─── Etats OHADA ────────────────────────────────────────────────────────────
#
# Le referentiel comptable est harmonise par l'AUDCIF : bilan, compte de
# resultat, TFT et notes annexes sont les memes dans les 17 Etats. La
# fiscalite et la teledeclaration, elles, relevent de chaque Etat. Rattacher
# un dossier a son pays permet de ne lui appliquer que ce qui le concerne.
try:
    with open(os.path.join(BASE_DIR, "pays_ohada.json"), encoding="utf-8") as _fh:
        _REF_PAYS = json.load(_fh)
except Exception:
    _REF_PAYS = {"defaut": "CI", "pays": {}}

PAYS_OHADA = _REF_PAYS.get("pays", {})
PAYS_DEFAUT = _REF_PAYS.get("defaut", "CI")
def _sans_accents(txt):
    """Cle de tri : sans accents, pour que Benin precede Burkina Faso."""
    import unicodedata
    return "".join(c for c in unicodedata.normalize("NFD", txt or "")
                   if unicodedata.category(c) != "Mn").lower()

PAYS_CHOIX = sorted(((code, info.get("nom", code)) for code, info in PAYS_OHADA.items()),
                    key=lambda x: _sans_accents(x[1]))


def dossier_verrouille(conn, client_id):
    """Un exercice depose fige l'Etat du dossier.

    Changer le pays apres un depot reviendrait a modifier retroactivement le
    referentiel d'une declaration deja partie a l'administration. Renvoie
    l'annee du premier exercice depose, ou None."""
    try:
        r = conn.execute(
            "SELECT annee FROM exercices WHERE client_id=? AND depose_le IS NOT NULL "
            "ORDER BY annee LIMIT 1", (client_id,)).fetchone()
    except Exception:
        return None
    return r["annee"] if r else None


def pays_defaut_cabinet(conn):
    """Etat applique aux nouveaux dossiers, faute d'indication contraire.

    Dans un cabinet, presque tout le portefeuille releve du meme Etat :
    demander le pays a chaque creation serait une question dont la reponse
    est connue d'avance."""
    code = (db.get_param(conn, "pays_defaut", PAYS_DEFAUT) or PAYS_DEFAUT).strip().upper()
    return code if code in PAYS_OHADA else PAYS_DEFAUT


def profil_pays(client):
    """Profil de l'Etat dont releve un dossier, avec repli sur le defaut."""
    code = PAYS_DEFAUT
    if client is not None:
        try:
            code = (client["pays"] or PAYS_DEFAUT).strip().upper()
        except (KeyError, IndexError, TypeError):
            code = PAYS_DEFAUT
    info = dict(PAYS_OHADA.get(code) or PAYS_OHADA.get(PAYS_DEFAUT) or {})
    info["code"] = code if code in PAYS_OHADA else PAYS_DEFAUT
    info.setdefault("nom", info["code"])
    info.setdefault("identifiant", "NCC")
    info.setdefault("identifiant_long", "Identifiant fiscal")
    info.setdefault("teledeclaration", None)
    return info


def teledeclaration_disponible(client):
    """L'application sait-elle produire un fichier de teledeclaration ici ?"""
    return profil_pays(client).get("teledeclaration") == "xml_edi_ci"


# Un taux de TVA ou de cotisation n'a pas la meme valeur selon sa source : un
# chiffre releve chez un cabinet international n'est pas une valeur glanee sur
# un comparateur en ligne. Le collaborateur doit le voir avant de s'appuyer
# dessus dans un dossier.
FIABILITE = {
    "verifie": ("Vérifié", "#1e8449", "#eafaf1",
                "Relevé chez un cabinet international ou un organisme officiel, "
                "à la date indiquée."),
    "a_confirmer": ("À confirmer", "#b9770e", "#fef9e7",
                    "Sources concordantes mais secondaires : confirmez auprès de "
                    "l'administration fiscale ou de la caisse nationale avant de "
                    "vous y fier pour un dossier."),
    "non_verifie": ("Non vérifié", "#a93226", "#fdedec",
                    "Aucune source fiable trouvée : la valeur est absente du "
                    "référentiel. Les contrôles qui en dépendent sont désactivés."),
    "saisi": ("Saisi par le cabinet", "#1a5276", "#eaf2f8",
              "Valeur renseignée par le cabinet, qui prime sur le référentiel "
              "livré et s'applique à tous les dossiers de cet Etat."),
}


# Champs du referentiel pays que le cabinet peut renseigner lui-meme, avec
# leur intitule a l'ecran et leur nature.
CHAMPS_PAYS = (
    ("taux_tva", "TVA — taux normal", "%", "Taux normal effectivement facturé, "
     "centimes additionnels et surtaxes compris."),
    ("cotisation_employeur", "Cotisations — part employeur", "%",
     "Taux global hors AT/MP variable et hors charges patronales annexes."),
    ("cotisation_salarie", "Cotisations — part salarié", "%", "Taux global."),
    ("plafond_cotisation", "Plafond mensuel de cotisation", "monnaie",
     "Assiette mensuelle plafonnée de la branche principale. Laissez vide s'il "
     "n'y a pas de plafond."),
)


def parametres_pays(conn, code):
    """Valeurs saisies par le cabinet pour un Etat, si elles existent."""
    out = {}
    try:
        for r in conn.execute(
                "SELECT cle, valeur, source, maj_le FROM pays_parametres WHERE pays=?",
                (code,)).fetchall():
            out[r["cle"]] = {"valeur": r["valeur"], "source": r["source"],
                             "maj_le": r["maj_le"]}
    except Exception:
        pass
    return out


def profil_pays_complet(conn, client):
    """Profil de l'Etat du dossier, enrichi des valeurs saisies par le cabinet.

    Une valeur saisie prime sur le referentiel livre : le cabinet connait sa
    pratique mieux que nous, et c'est le seul moyen de faire fonctionner les
    controles dans les Etats que le referentiel ne couvre pas."""
    profil = profil_pays(client)
    saisis = parametres_pays(conn, profil["code"])
    profil["saisis"] = saisis
    profil["fiabilite_referentiel"] = profil.get("fiabilite") or "non_verifie"
    if not saisis:
        return profil
    cot = dict(profil.get("cotisations") or {})
    for cle, info in saisis.items():
        try:
            valeur = float(str(info["valeur"]).replace(",", ".")) \
                if str(info["valeur"] or "").strip() != "" else None
        except (TypeError, ValueError):
            continue
        if cle == "taux_tva":
            profil["taux_tva"] = valeur
        elif cle == "cotisation_employeur":
            cot["employeur"] = valeur
        elif cle == "cotisation_salarie":
            cot["salarie"] = valeur
        elif cle == "plafond_cotisation":
            cot["plafond"] = valeur
    profil["cotisations"] = cot
    profil["fiabilite"] = "saisi"
    sources = sorted({(i.get("source") or "").strip() for i in saisis.values()} - {""})
    dates = sorted({(i.get("maj_le") or "")[:7] for i in saisis.values()} - {""})
    profil["source"] = ("Saisi par le cabinet"
                        + (" — " + " ; ".join(sources) if sources else ""))
    profil["verifie_le"] = dates[-1] if dates else ""
    return profil


def _source_saisie(profil):
    """Source commune aux valeurs saisies, pour preremplir le formulaire."""
    for info in (profil.get("saisis") or {}).values():
        if (info.get("source") or "").strip():
            return info["source"]
    return ""


def fiabilite_profil(profil):
    """Libelle, couleurs et explication de la fiabilite d'un profil pays."""
    cle = (profil or {}).get("fiabilite") or "non_verifie"
    libelle, couleur, fond, explication = FIABILITE.get(cle, FIABILITE["non_verifie"])
    return {"cle": cle, "libelle": libelle, "couleur": couleur, "fond": fond,
            "explication": explication}


# ─── Quota de dossiers par gestionnaire ─────────────────────────────────────
# En ligne il n'y a pas de licence : c'est le cabinet qui alloue un nombre de
# dossiers a chaque collaborateur. L'admin du cabinet n'est jamais plafonne.

def quota_utilisateur(user):
    """Formule et plafond du compte, ou plafond None (illimite)."""
    code = None
    plafond = None
    try:
        code = user["formule"]
        plafond = user["max_dossiers"]
    except (KeyError, IndexError, TypeError):
        pass
    info = quotas.formule(code) if code else {}
    if plafond is None and code:
        plafond = info.get("max_dossiers")
    if user["role"] != "gestionnaire":
        plafond = None
    return {
        "code": code,
        "nom": info.get("nom") or "allouée par le cabinet",
        "plafond": plafond,
        "periodicite": info.get("periodicite", "annuelle"),
        "suivante_nom": quotas.formule(info.get("suivante")).get("nom"),
        "suivante_prix": quotas.formule(info.get("suivante")).get("prix"),
        "suivante_argument": quotas.formule(info.get("suivante")).get("argument"),
    }


def etat_quota_utilisateur(conn, user, annee=None):
    f = quota_utilisateur(user)
    utilises, plafond, ref, _ids = quotas.etat_quota(
        conn, f["plafond"], f["periodicite"], annee,
        gestionnaire_id=user["id"], colonne_proprietaire="created_by")
    return f, utilises, plafond, ref


def render(name, **ctx):
    tpl = jinja_env.get_template(name)
    return tpl.render(**ctx)


def fmt(v):
    if v is None or v == "":
        return ""
    try:
        v = float(v)
    except (TypeError, ValueError):
        return v
    return "{:,.0f}".format(v).replace(",", " ")


MOIS_FR = ("janvier", "f\u00e9vrier", "mars", "avril", "mai", "juin", "juillet",
           "ao\u00fbt", "septembre", "octobre", "novembre", "d\u00e9cembre")


def fmt_periode(v):
    """\"2026-09\" -> \"septembre 2026\". Une date de source doit se lire, pas se
    decoder : c'est elle qui dit si un taux est encore d'actualite."""
    txt = str(v or "").strip()
    morceaux = txt.split("-")
    if len(morceaux) >= 2:
        try:
            mois = int(morceaux[1])
            if 1 <= mois <= 12:
                return "%s %s" % (MOIS_FR[mois - 1], morceaux[0])
        except ValueError:
            pass
    return txt


def fmt_taux(v):
    """Taux en pourcentage, decimales conservees.

    Le format entier de l'application ramenait 33,33 a "33" : le taux etait
    tronque a l'affichage puis reenregistre tronque au premier
    enregistrement de la page."""
    if v is None or v == "":
        return ""
    try:
        f = float(v)
    except (TypeError, ValueError):
        return v
    if f == int(f):
        return str(int(f))
    return ("%.2f" % f).rstrip("0").rstrip(".").replace(".", ",")


def slug(v):
    s = re.sub(r"[^a-z0-9]+", "-", str(v).lower()).strip("-")
    return s or "section"


def fmt_pct(v):
    """Formate une variation en pourcentage. Les cellules de variation en %
    du classeur source (formules du type =(F-G)/G) renvoient une fraction
    (0,23 pour 23%) — on la multiplie par 100 pour l'affichage."""
    if v is None or v == "":
        return ""
    try:
        v = float(v)
    except (TypeError, ValueError):
        return v
    return "{:,.1f} %".format(v * 100).replace(",", " ").replace(".", ",")


# Feuilles imprimées en paysage dans le classeur Excel d'origine (orientation
# relevée via ws.page_setup.orientation sur chaque feuille du classeur) :
# on reproduit la même mise en page lors de l'impression/export PDF, une
# feuille = une page, dans l'orientation d'origine.
SHEET_LANDSCAPE = {
    "BILAN",
    "NOTE 3A", "NOTE 3B", "NOTE 3C", "NOTE 3C BIS", "NOTE 3D",
    "NOTE 4", "NOTE 6", "NOTE 7", "NOTE 8",
    "NOTE 13",
    "NOTE 15A", "NOTE 15B",
    "NOTE 16A", "NOTE 16B BIS",
    "NOTE 17", "NOTE 18", "NOTE 19",
    "NOTE 27B", "NOTE 28",
    "NOTE 31", "NOTE 32", "NOTE 33",
    "COMP-TVA (2)",
    "SUPPL2", "SUPPL3", "SUPPL4", "SUPPL5",
}


def is_landscape(sheet):
    return str(sheet).strip() in SHEET_LANDSCAPE


jinja_env.filters["fmt"] = fmt
jinja_env.filters["slug"] = slug
jinja_env.filters["pct"] = fmt_pct
jinja_env.filters["taux"] = fmt_taux
jinja_env.filters["periode"] = fmt_periode
jinja_env.filters["landscape"] = is_landscape


# ----------------------------------------------------------------------------
# SOMMAIRE — liste canonique des feuilles imprimables, dans l'ordre exact du
# classeur Excel (releve via wb.sheetnames) : GARDE, RECEVABILITE, NOTE36,
# NOTE36 Suite, FICHE R1-3, BILAN/RESULTAT/TFT, FICHE R4, NOTE 1-39, module
# DGI-INS. Chaque entree = (cle_feuille, libelle, id_carte_html). La feuille
# "Sommaire" elle-meme n'est pas une page imprimee (c'est le panneau de
# selection) et n'apparait donc pas dans cette liste.
# id_carte_html doit correspondre exactement a l'id="..." de la <div class=
# "card"> de la feuille dans exercice_view.html (cf. filtre slug pour les
# feuilles dont l'id est derive automatiquement du nom de feuille).
_CARD_ID_OVERRIDES = {
    "BILAN ACTIF": "bilan-actif",
    "BILAN PASSIF": "bilan-passif",
    "RESULTAT": "resultat",
    "TFT": "tft",
}


def _card_id(sheet_key):
    return _CARD_ID_OVERRIDES.get(sheet_key, slug(sheet_key))


SOMMAIRE_SHEETS_RAW = [
    ("GARDE", "GARDE — Page de garde"),
    ("RECEVABILITE", "RECEVABILITE"),
    ("NOTE36 (TABLE DES CODES)", "NOTE 36 — Table des codes"),
    ("NOTE36 Suite (Nomenclature)", "NOTE 36 suite — Nomenclature"),
    ("FICHE R1", "FICHE R1 — Identification 1"),
    ("FICHE R2", "FICHE R2 — Identification 2"),
    ("FICHE R3", "FICHE R3 — Identification 3"),
    ("BILAN ACTIF", "BILAN — Actif"),
    ("BILAN PASSIF", "BILAN — Passif"),
    ("RESULTAT", "Compte de résultat"),
    ("TFT", "Tableau des flux de trésorerie"),
    ("FICHE R4", "FICHE R4 — Récapitulatif des notes"),
    ("NOTE 1", "Note 1"), ("NOTE 2", "Note 2"),
    ("NOTE 3A", "Note 3A"), ("NOTE 3B", "Note 3B"), ("NOTE 3C", "Note 3C"),
    ("NOTE 3C BIS", "Note 3C bis"), ("NOTE 3D", "Note 3D"), ("NOTE 3E", "Note 3E"),
    ("NOTE 4", "Note 4"), ("NOTE 5", "Note 5"), ("NOTE 6", "Note 6"),
    ("NOTE 7", "Note 7"), ("NOTE 8", "Note 8"), ("NOTE 8A", "Note 8A"),
    ("NOTE 8B", "Note 8B"), ("NOTE 8C", "Note 8C"), ("NOTE 9", "Note 9"),
    ("NOTE 10", "Note 10"), ("NOTE 11", "Note 11"), ("NOTE 12", "Note 12"),
    ("NOTE 13", "Note 13"), ("NOTE 14", "Note 14"), ("NOTE 15A", "Note 15A"),
    ("NOTE 15B", "Note 15B"), ("NOTE 16A", "Note 16A"), ("NOTE 16B", "Note 16B"),
    ("NOTE 16B BIS", "Note 16B bis"), ("NOTE 16C", "Note 16C"),
    ("NOTE 17", "Note 17"), ("NOTE 18", "Note 18"), ("NOTE 19", "Note 19"),
    ("NOTE 20", "Note 20"), ("NOTE 21", "Note 21"), ("NOTE 22", "Note 22"),
    ("NOTE 23", "Note 23"), ("NOTE 24", "Note 24"), ("NOTE 25", "Note 25"),
    ("NOTE 26", "Note 26"), ("NOTE 27A", "Note 27A"), ("NOTE 27B", "Note 27B"),
    ("NOTE 28", "Note 28"), ("NOTE 29", "Note 29"), ("NOTE 30", "Note 30"),
    ("NOTE 31", "Note 31"), ("NOTE 32", "Note 32"), ("NOTE 33", "Note 33"),
    ("NOTE 34", "Note 34"), ("NOTE 35", "Note 35"), ("NOTE 37", "Note 37"),
    ("NOTE 38", "Note 38"), ("NOTE 39", "Note 39"),
    ("GARDE (DGI-INS)", "GARDE (DGI-INS)"),
    ("NOTES DGI - INS", "NOTES DGI - INS (récapitulatif)"),
    ("COMP-CHARGES", "COMP-CHARGES"),
    ("COMP-TVA", "COMP-TVA"),
    ("COMP-TVA (2)", "COMP-TVA (2)"),
    ("SUPPL1", "SUPPL1"), ("SUPPL2", "SUPPL2"), ("SUPPL3", "SUPPL3"),
    ("SUPPL4", "SUPPL4"), ("SUPPL5", "SUPPL5"), ("SUPPL6", "SUPPL6"),
    ("SUPPL7", "SUPPL7"),
    ("COMMENTAIRE", "Commentaires"),
]

SOMMAIRE_SHEETS = [(key, label, _card_id(key)) for key, label in SOMMAIRE_SHEETS_RAW]


def load_sommaire_selection(conn, exercice_id):
    """Renvoie {sheet: bool} — feuille cochee comme applicable (A) ou non
    (N/A) sur la page Sommaire. Par defaut (pas encore enregistre), toutes
    les feuilles sont consideres applicables, comme dans le classeur d'origine."""
    rows = conn.execute(
        "SELECT sheet, applicable FROM sommaire_selection WHERE exercice_id=?",
        (exercice_id,),
    ).fetchall()
    sel = {r["sheet"]: bool(r["applicable"]) for r in rows}
    return {key: sel.get(key, True) for key, _label, _cid in SOMMAIRE_SHEETS}


# Correspondance entre une ligne du SOMMAIRE et le ou les onglets portes par
# le fichier XML. Seul le bilan differe : le SOMMAIRE le coche en deux lignes,
# le XML le porte en deux onglets distincts.
SOMMAIRE_ONGLETS_XML = {
    "BILAN ACTIF": ("ACTIF",),
    "BILAN PASSIF": ("PASSIF",),
}

# Feuilles que l'on n'exclut jamais, meme decochees : sans elles la
# declaration n'existe pas, et e-impots rejetterait le depot. Un collaborateur
# qui les decoche voulait alleger l'affichage, pas amputer sa liasse.
FEUILLES_XML_OBLIGATOIRES = {"ACTIF", "PASSIF", "RESULTAT", "TFT",
                             "FICHE R1", "FICHE R2", "FICHE R3"}


def feuilles_hors_xml(conn, exercice_id):
    """Onglets a exclure du fichier XML et libelles correspondants.

    Une note decochee dans le SOMMAIRE est declaree non applicable : la faire
    partir quand meme, fut-ce a zero, contredit cette declaration."""
    sel = load_sommaire_selection(conn, exercice_id)
    onglets, libelles = set(), []
    for key, label, _cid in SOMMAIRE_SHEETS:
        if sel.get(key, True):
            continue
        cibles = [o for o in SOMMAIRE_ONGLETS_XML.get(key, (key,))
                  if o not in FEUILLES_XML_OBLIGATOIRES]
        if cibles:
            onglets.update(cibles)
            libelles.append(label)
    return sorted(onglets), libelles


def save_sommaire_selection(conn, exercice_id, checked_sheets):
    checked = set(checked_sheets)
    for key, _label, _cid in SOMMAIRE_SHEETS:
        applicable = 1 if key in checked else 0
        conn.execute(
            "INSERT INTO sommaire_selection (exercice_id, sheet, applicable) VALUES (?,?,?) "
            "ON CONFLICT(exercice_id, sheet) DO UPDATE SET applicable=excluded.applicable",
            (exercice_id, key, applicable),
        )
    conn.commit()


class Request:
    def __init__(self, environ):
        self.environ = environ
        self.method = environ.get("REQUEST_METHOD", "GET")
        self.path = environ.get("PATH_INFO", "/")
        self.query = parse_qs(environ.get("QUERY_STRING", ""))
        self.cookies = {}
        cookie_header = environ.get("HTTP_COOKIE", "")
        for part in cookie_header.split(";"):
            part = part.strip()
            if "=" in part:
                k, v = part.split("=", 1)
                self.cookies[k] = v
        self.form = {}
        self._raw_body = b""
        if self.method == "POST":
            length = int(environ.get("CONTENT_LENGTH") or 0)
            self._raw_body = environ["wsgi.input"].read(length) if length else b""
            ctype = environ.get("CONTENT_TYPE", "")
            if "multipart/form-data" not in ctype:
                self.form = {
                    k: v[0] for k, v in parse_qs(self._raw_body.decode("utf-8", "replace")).items()
                }

    def qget(self, key, default=None):
        v = self.query.get(key)
        return v[0] if v else default


class Response:
    def __init__(self, body="", status="200 OK", headers=None, content_type="text/html; charset=utf-8"):
        self.body = body.encode("utf-8") if isinstance(body, str) else body
        self.status = status
        self.headers = headers or []
        self.headers.append(("Content-Type", content_type))


def redirect(location, set_cookie=None, delete_cookie=False):
    headers = [("Location", location)]
    if set_cookie:
        headers.append(("Set-Cookie", "session=%s; Path=/; HttpOnly" % set_cookie))
    if delete_cookie:
        headers.append(("Set-Cookie", "session=deleted; Path=/; HttpOnly; Max-Age=0"))
    return Response("", status="302 Found", headers=headers)


# ---------------------------------------------------------------- helpers --

def current_user(req, conn):
    token = req.cookies.get("session")
    return db.get_user_by_session(conn, token)


def require_login(req, conn):
    user = current_user(req, conn)
    return user


def user_client_ids(conn, user):
    """Ensemble des clients accessibles a un utilisateur de role "client".

    La table user_clients fait foi. users.client_id reste retourne en secours
    pour couvrir le cas ou la migration n'aurait pas encore tourne."""
    try:
        rows = conn.execute(
            "SELECT client_id FROM user_clients WHERE user_id=?", (user["id"],)
        ).fetchall()
        ids = {r["client_id"] for r in rows}
    except Exception:
        ids = set()
    if not ids and user["client_id"]:
        ids = {user["client_id"]}
    return ids


def user_can_access_client(user, client_row, conn=None):
    """Controle d'acces unique de la version en ligne.

    Admin : tout. Gestionnaire : les clients qu'il a crees (created_by).
    Client : les clients auxquels il est rattache dans user_clients."""
    if user["role"] == "admin":
        return True
    if client_row is None:
        return False
    if user["role"] == "gestionnaire":
        return client_row["created_by"] == user["id"]
    if conn is not None:
        return client_row["id"] in user_client_ids(conn, user)
    return user["client_id"] == client_row["id"]


def destination_client(conn, user):
    """Ou envoyer un utilisateur de role client apres connexion.

    Rattache a un seul client : directement sur sa fiche, comportement
    historique inchange. Rattache a plusieurs : sur la page de choix."""
    ids = user_client_ids(conn, user)
    if len(ids) > 1:
        return "/mes-clients"
    if ids:
        return "/client/%d" % sorted(ids)[0]
    return "/mes-clients"


def compte_exploitable(valeur):
    """Un numero de compte commence par un chiffre.

    Regle unique pour l'import CSV, l'import xlsx, la purge et la page de
    codification. Le simple "contient un chiffre" ne suffisait pas : un
    sous-total intitule "TOTAL CLASSE 1" passait le filtre, puis
    account_table_code en retirait les lettres et le rattachait au compte
    1000 — un montant parasite entrait ainsi dans le bilan sans alerte.
    Les comptes auxiliaires alphanumeriques (411CLI001) commencent bien par
    un chiffre et restent acceptes."""
    s = str(valeur or "").strip()
    return bool(s) and s[0].isdigit()


def parse_csv_balance(file_bytes):
    """CSV attendu : compte;designation;be_debit;be_credit;mvt_debit;mvt_credit;bs_debit;bs_credit"""
    text = file_bytes.decode("utf-8-sig", errors="replace")
    # Normalise les fins de ligne (CRLF / CR seul / LF) avant de passer au
    # lecteur CSV : sans cela, csv.reader peut lever "new-line character
    # seen in unquoted field" sur des fichiers exportés depuis Excel/Mac
    # avec des retours chariot isolés (\r) ou mélangés à des \n.
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    sample = text[:1024]
    delim = ";" if sample.count(";") >= sample.count(",") else ","
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delim)
    rows = list(reader)
    if not rows:
        return []
    header = [h.strip().lower() for h in rows[0]]
    has_header = "compte" in header
    data_rows = rows[1:] if has_header else rows
    out = []
    for r in data_rows:
        if not r or not r[0].strip():
            continue
        # en-tete, sous-total ou libelle de rupture : pas un compte
        if not compte_exploitable(r[0]):
            continue
        r = r + [""] * (8 - len(r))
        out.append({
            "compte": r[0].strip(),
            "designation": r[1].strip(),
            "be_debit": r[2], "be_credit": r[3],
            "mvt_debit": r[4], "mvt_credit": r[5],
            "bs_debit": r[6], "bs_credit": r[7],
        })
    return out


# ------------------------------------------------- import xlsx officiel --
# Le fichier "TAFIROHA-DGI_Import.xlsx" (téléchargeable via /static/...) est
# le modèle officiel de balance à 6 colonnes : il contient les mêmes tables
# Excel BalanceN/BalanceN1/TFTN/TFTN1 que le classeur TAFIROHA d'origine,
# plus des formules de contrôle (équilibre, anomalies Vérif/SI/SF, cohérence
# comptes à éclater). On relit directement ces tables avec openpyxl et on
# recalcule les mêmes contrôles en Python (plus robuste que de dépendre des
# valeurs mises en cache par Excel).
XLSX_BALANCE_TABLES = {"N": "BalanceN", "N1": "BalanceN1"}
XLSX_TFT_TABLES = {"N": "TFTN", "N1": "TFTN1"}
XLSX_TABLE_COLS = ("Compte", "Désignation", "BE_Debit", "BE_Credit",
                   "Mvt_Debit", "Mvt_Credit", "BS_Debit", "BS_Credit")


def _read_table_rows(wb, table_name):
    """Lit les lignes d'une table Excel nommée (BalanceN/BalanceN1/TFTN/TFTN1),
    quelle que soit la feuille qui la contient, et ne retient que les lignes
    où le compte est renseigné."""
    for ws in wb.worksheets:
        for tbl in getattr(ws, "tables", {}).values():
            if tbl.name != table_name:
                continue
            cells = ws[tbl.ref]
            header = [c.value for c in cells[0]]
            col_idx = {name: header.index(name) for name in XLSX_TABLE_COLS if name in header}
            if "Compte" not in col_idx:
                return []
            out = []
            for row in cells[1:]:
                compte = row[col_idx["Compte"]].value
                if compte in (None, ""):
                    continue
                # Meme regle que pour l'import CSV : en-tete restee dans le
                # tableau, sous-total ou libelle de rupture n'est pas un compte.
                if not compte_exploitable(compte):
                    continue

                def val(key):
                    i = col_idx.get(key)
                    v = row[i].value if i is not None else None
                    return v if v is not None else 0

                out.append({
                    "compte": str(compte).strip(),
                    "designation": str(val("Désignation") or ""),
                    "be_debit": val("BE_Debit"), "be_credit": val("BE_Credit"),
                    "mvt_debit": val("Mvt_Debit"), "mvt_credit": val("Mvt_Credit"),
                    "bs_debit": val("BS_Debit"), "bs_credit": val("BS_Credit"),
                })
            return out
    return []


def parse_xlsx_import(file_bytes):
    """Lit le fichier officiel d'import (tables BalanceN/BalanceN1/TFTN/TFTN1)
    et retourne {"balance": {"N":[...], "N1":[...]}, "tft": {"N":[...], "N1":[...]}}."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    return {
        "balance": {p: _read_table_rows(wb, t) for p, t in XLSX_BALANCE_TABLES.items()},
        "tft": {p: _read_table_rows(wb, t) for p, t in XLSX_TFT_TABLES.items()},
    }


def _num0(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def compute_controles_xlsx(parsed):
    """Reproduit en Python les contrôles intégrés au fichier d'import officiel :
    équilibre de la balance (BE/Mvt/BS) et cohérence du détail des comptes à
    éclater (106, 154, 1984, 4781, 4791, 4816, 4817, 4818) entre la Balance et
    la table TFT. Retourne une liste de messages d'anomalie (vide si tout est
    conforme)."""
    alerts = []
    for periode, rows in parsed["balance"].items():
        be_d = sum(_num0(r["be_debit"]) for r in rows)
        be_c = sum(_num0(r["be_credit"]) for r in rows)
        mv_d = sum(_num0(r["mvt_debit"]) for r in rows)
        mv_c = sum(_num0(r["mvt_credit"]) for r in rows)
        bs_d = sum(_num0(r["bs_debit"]) for r in rows)
        bs_c = sum(_num0(r["bs_credit"]) for r in rows)
        if round(be_d, 2) != round(be_c, 2):
            alerts.append("Période %s : balance d'entrée non équilibrée (Débit %.2f / Crédit %.2f)." % (periode, be_d, be_c))
        if round(mv_d, 2) != round(mv_c, 2):
            alerts.append("Période %s : mouvements non équilibrés (Débit %.2f / Crédit %.2f)." % (periode, mv_d, mv_c))
        if round(bs_d, 2) != round(bs_c, 2):
            alerts.append("Période %s : balance de sortie non équilibrée (Débit %.2f / Crédit %.2f)." % (periode, bs_d, bs_c))

    racines = ["106", "154", "1984", "4781", "4791", "4816", "4817", "4818"]
    for periode in ("N", "N1"):
        bal_rows = parsed["balance"].get(periode, [])
        tft_rows = parsed["tft"].get(periode, [])
        for racine in racines:
            bal_total = sum(
                _num0(r["bs_debit"]) - _num0(r["bs_credit"])
                for r in bal_rows if r["compte"].startswith(racine)
            )
            tft_total = sum(
                _num0(r["bs_debit"]) - _num0(r["bs_credit"])
                for r in tft_rows if r["compte"].startswith(racine)
            )
            if round(bal_total, 2) != round(tft_total, 2):
                alerts.append(
                    "Période %s : détail du compte %s non conforme entre la balance (%.2f) et le détail TFT (%.2f)."
                    % (periode, racine, bal_total, tft_total)
                )
    return alerts


def _rows_to_csv_bytes(rows):
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=";")
    writer.writerow(["compte", "designation", "be_debit", "be_credit", "mvt_debit", "mvt_credit", "bs_debit", "bs_credit"])
    for r in rows:
        writer.writerow([r["compte"], r["designation"], r["be_debit"], r["be_credit"],
                          r["mvt_debit"], r["mvt_credit"], r["bs_debit"], r["bs_credit"]])
    return buf.getvalue().encode("utf-8-sig")


def _extract_multipart_file(req, field_name):
    body = req._raw_body
    ctype = req.environ.get("CONTENT_TYPE", "")
    boundary = ctype.split("boundary=")[-1].encode()
    parts = body.split(b"--" + boundary)
    needle = ('name="%s"' % field_name).encode()
    for part in parts:
        if b"filename=" in part and needle in part:
            header, _, content = part.partition(b"\r\n\r\n")
            return content.rstrip(b"\r\n--")
    return None


def handle_xlsx_to_csv(req):
    """Génère, à partir du fichier xlsx officiel uploadé, un zip de 4 CSV
    (balance_N/N1, tft_N/N1) au format attendu par l'import CSV existant —
    sans rien écrire en base. Retourne None si le fichier est illisible."""
    file_bytes = _extract_multipart_file(req, "fichier_xlsx_csv")
    if not file_bytes:
        return None
    try:
        parsed = parse_xlsx_import(file_bytes)
    except Exception:
        return None
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("balance_N.csv", _rows_to_csv_bytes(parsed["balance"]["N"]))
        zf.writestr("balance_N1.csv", _rows_to_csv_bytes(parsed["balance"]["N1"]))
        zf.writestr("tft_N.csv", _rows_to_csv_bytes(parsed["tft"]["N"]))
        zf.writestr("tft_N1.csv", _rows_to_csv_bytes(parsed["tft"]["N1"]))
    return Response(
        buf.getvalue(),
        content_type="application/zip",
        headers=[("Content-Disposition", 'attachment; filename="tafiroha_csv_import.zip"')],
    )


def mappings_exercice(conn, exercice_id):
    """Codification applicable a cet exercice : regle du client, puis exception.

    La regle generale est enregistree par client et vaut pour tous ses
    exercices. Une exception peut la surcharger sur un exercice precis : elle
    prime, et elle seule. Resolue ici plutot qu'a chaque appelant, parce que
    load_balance est le point de passage unique de la balance vers le moteur
    de calcul — la codification s'applique donc partout sans toucher aux vues."""
    try:
        r = conn.execute(
            "SELECT client_id FROM exercices WHERE id=?", (exercice_id,)
        ).fetchone()
        if not r:
            return {}
        out = {int(x["cle_source"]): int(x["cle_cible"]) for x in conn.execute(
            "SELECT cle_source, cle_cible FROM client_compte_mapping WHERE client_id=?",
            (r["client_id"],)).fetchall()}
        for x in conn.execute(
                "SELECT cle_source, cle_cible FROM exercice_compte_mapping "
                "WHERE exercice_id=?", (exercice_id,)).fetchall():
            out[int(x["cle_source"])] = int(x["cle_cible"])
        return out
    except Exception:
        return {}


def load_balance(conn, exercice_id, periode):
    rows = conn.execute(
        "SELECT * FROM balance_lignes WHERE exercice_id=? AND periode=? ORDER BY compte",
        (exercice_id, periode),
    ).fetchall()
    return ce.build_balance_rows([dict(r) for r in rows],
                                 mappings_exercice(conn, exercice_id))


def load_tft_detail(conn, exercice_id, periode):
    rows = conn.execute(
        "SELECT * FROM tft_detail_lignes WHERE exercice_id=? AND periode=? ORDER BY compte",
        (exercice_id, periode),
    ).fetchall()
    return ce.build_balance_rows([dict(r) for r in rows],
                                 mappings_exercice(conn, exercice_id))


def load_note3_manual(conn, exercice_id):
    rows = conn.execute(
        "SELECT sheet, coord, valeur FROM note3_manuel WHERE exercice_id=?", (exercice_id,)
    ).fetchall()
    out = {}
    for r in rows:
        out.setdefault(r["sheet"], {})[r["coord"]] = r["valeur"]
    return out


def save_note3_manual(conn, exercice_id, sheet, cell_values):
    """Une case laissee vide est effacee, pas enregistree a zero.

    Enregistrer 0 pour toute case vide remplissait les notes de zeros au
    premier enregistrement — la case vide du modele devenait "0" a l'ecran et
    partait telle quelle dans le XML. Vider une case redevient aussi un moyen
    de corriger une saisie : la ligne est supprimee."""
    for coord, raw in cell_values.items():
        if str(raw).strip() == "" and not str(coord).startswith("_N_"):
            conn.execute(
                "DELETE FROM note3_manuel WHERE exercice_id=? AND sheet=? AND coord=?",
                (exercice_id, sheet, coord),
            )
            continue
        conn.execute(
            "INSERT INTO note3_manuel (exercice_id, sheet, coord, valeur) VALUES (?,?,?,?) "
            "ON CONFLICT(exercice_id, sheet, coord) DO UPDATE SET valeur=excluded.valeur",
            (exercice_id, sheet, coord, ce._num(raw)),
        )
    conn.commit()


def load_note_texte(conn, exercice_id):
    rows = conn.execute(
        "SELECT sheet, champ, texte FROM note_texte WHERE exercice_id=?", (exercice_id,)
    ).fetchall()
    out = {}
    for r in rows:
        out.setdefault(r["sheet"], {})[r["champ"]] = r["texte"]
    return out


def save_note_texte(conn, exercice_id, sheet, champ_values):
    for champ, texte in champ_values.items():
        conn.execute(
            "INSERT INTO note_texte (exercice_id, sheet, champ, texte) VALUES (?,?,?,?) "
            "ON CONFLICT(exercice_id, sheet, champ) DO UPDATE SET texte=excluded.texte",
            (exercice_id, sheet, champ, texte),
        )
    conn.commit()


# Definitions des lignes des NOTE 3A-3E (immobilisations), reprises de la
# structure du classeur Excel : (ligne, libelle, est_un_sous_total)
NOTE3A_LINES = [
    (11, "IMMOBILISATIONS INCORPORELLES", True),
    (12, "Frais de développement et de prospection", False),
    (13, "Brevets, licences, logiciels, et droits similaires", False),
    (14, "Fonds commercial et droit au bail", False),
    (15, "Autres immobilisations incorporelles", False),
    (16, "IMMOBILISATIONS CORPORELLES", True),
    (17, "Terrains hors immeuble de placement", False),
    (18, "Terrains - immeuble de placement", False),
    (19, "Bâtiments hors immeuble de placement", False),
    (20, "Bâtiments - immeuble de placement", False),
    (21, "Aménagements, agencements et installations", False),
    (22, "Matériel, mobilier et actifs biologiques", False),
    (23, "Matériel de transport", False),
    (24, "AVANCES ET ACOMPTES VERSES SUR IMMOBILISATIONS", True),
    (25, "Avances et acomptes sur immobilisations incorporelles", False),
    (26, "Avances et acomptes sur immobilisations corporelles", False),
    (27, "IMMOBILISATIONS FINANCIERES", True),
    (28, "Titres de participation", False),
    (29, "Autres immobilisations financières", False),
    (30, "TOTAL GENERAL", True),
]
NOTE3A_COLS = [
    ("D", "Montant brut ouverture", False),
    ("E", "Acquisitions/Apports/Créations", False),
    ("F", "Virements de poste à poste (entrée)", True),
    ("G", "Réévaluation", True),
    ("H", "Cessions/Mises hors service", False),
    ("I", "Virements de poste à poste (sortie)", True),
    ("J", "Montant brut clôture", False),
]

NOTE3C_LINES = [
    (11, "Frais de développement et de prospection", False),
    (12, "Brevets, licences, logiciels et droits similaires", False),
    (13, "Fonds commercial et droit au bail", False),
    (14, "Autres immobilisations incorporelles", False),
    (15, "IMMOBILISATIONS INCORPORELLES", True),
    (16, "Terrains hors immeuble de placement", False),
    (17, "Terrains - immeuble de placement", False),
    (18, "Bâtiments hors immeuble de placement", False),
    (19, "Bâtiments - immeuble de placement", False),
    (20, "Aménagements, agencements et installations", False),
    (21, "Matériel, mobilier et actifs biologiques", False),
    (22, "Matériel de transport", False),
    (23, "IMMOBILISATIONS CORPORELLES", True),
    (24, "TOTAL GENERAL", True),
]
NOTE3C_COLS = [
    ("D", "Amortissements cumulés ouverture", False),
    ("F", "Dotations de l'exercice", False),
    ("H", "Amortissements relatifs aux sorties", False),
    ("J", "Reprises d'amortissements", True),
    ("L", "Virements de poste à poste", True),
    ("N", "Cumul amortissements clôture", False),
]

NOTE3CBIS_LINES = NOTE3C_LINES
NOTE3CBIS_COLS = [
    ("D", "Provisions cumulées ouverture", False),
    ("F", "Dotations de l'exercice", False),
    ("H", "Reprises (sorties/reprises)", False),
    ("J", "Cumul provisions clôture", False),
]

NOTE3D_LINES = [
    (10, "Frais de développement et de prospection", False),
    (11, "Brevets, licences, logiciels et droits similaires", False),
    (12, "Fonds commercial et droit au bail", False),
    (13, "Autres immobilisations incorporelles", False),
    (14, "IMMOBILISATIONS INCORPORELLES", True),
    (15, "Terrains", False),
    (16, "Bâtiments", False),
    (17, "Aménagements, agencements et installations", False),
    (18, "Matériel, mobilier et actifs biologiques", False),
    (19, "Matériel de transport", False),
    (20, "IMMOBILISATIONS CORPORELLES", True),
    (21, "Titres de participations", False),
    (22, "Autres immobilisations financières", False),
    (23, "IMMOBILISATIONS FINANCIERES", True),
    (24, "TOTAL GENERAL", True),
]
NOTE3D_COLS = [
    ("D", "Montant brut", False),
    ("E", "Amortissements pratiqués", False),
    ("F", "Valeur comptable nette", False),
    ("G", "Prix de cession", True),
    ("H", "Plus-value ou moins-value", False),
]

NOTE3B_LINES = [
    (11, "Terrains", False),
    (12, "Bâtiments", False),
    (13, "Matériel, mobilier", False),
    (14, "Matériel de transport", False),
    (15, "TOTAL IMMOBILISATIONS EN LOCATION-ACQUISITION", True),
]
NOTE3B_COLS = [
    ("F", "Montant brut ouverture", True),
    ("G", "Acquisitions/Apports/Créations", True),
    ("H", "Virements de poste à poste (entrée)", True),
    ("I", "Réévaluation", True),
    ("J", "Cessions/Mises hors service", True),
    ("K", "Virements de poste à poste (sortie)", True),
    ("L", "Montant brut clôture", False),
]


# Definitions des NOTE 4 a 11 (lot A — actif circulant HAO, creances, stocks,
# clients, autres creances, titres de placement, valeurs a encaisser,
# disponibilites), structure derivee automatiquement des formules du
# classeur original (memes regles que NOTE3 : (ligne, libelle, sous-total)
# et (colonne, libelle, saisie_manuelle)).
NOTE4_LINES = [
    (9, "Titres de participation", False),
    (10, "Prêts et créances", False),
    (11, "Prêt au personnel", False),
    (12, "Créances sur l'état", False),
    (13, "Titres immobilisés", False),
    (14, "Dépôts et cautionnements", False),
    (15, "Intérêts courus", False),
    (16, "Créances rattachées à des avances et participations à des GIE", False),
    (17, "Immobilisations financières diverses", False),
    (18, "TOTAL BRUT", True),
    (19, "Dépréciations des titres de participation", False),
    (20, "Dépréciations des autres immobilisations financières", False),
    (21, "TOTAL NET DE DEPRECIATION", True),
]
NOTE4_COLS = [
    ("F", "Année N", False),
    ("G", "Année N-1", False),
    ("H", "Variation en %", False),
    ("I", "Créances à un an au plus", True),
    ("J", "Créances à plus d'un an et à deux ans au plus", True),
    ("K", "Créances à plus de deux ans", False),
]

NOTE5_LINES = [
    (10, "Créances sur cessions d'immobilisations", False),
    (11, "Autres créances hors activités ordinaires", False),
    (12, "TOTAL BRUT", True),
    (13, "Dépréciations des créances HAO", False),
    (14, "TOTAL NET DE DEPRECIATIONS", True),
]
NOTE5_COLS = [
    ("E", "Année N", False),
    ("G", "Année N-1", False),
    ("I", "Variation en %", False),
]
# Le classeur source comporte un second tableau sur la meme feuille NOTE 5,
# "DETTES CIRCULANTES HAO" (lignes 22-26), avec les memes colonnes E/G/I —
# absent jusqu'ici de l'application.
NOTE5_DETTES_LINES = [
    (22, "Fournisseurs d'investissements", False),
    (23, "Fournisseurs d'investissements effets à payer", False),
    (24, "Versements restant à effectuer sur titres de participation et titres immobilisés non libérés", False),
    (25, "Autres dettes hors activités ordinaires", False),
    (26, "TOTAL", True),
]

NOTE6_LINES = [
    (9, "Marchandises", False),
    (10, "Matières premières et fournitures liées", False),
    (11, "Autres approvisionnements", False),
    (12, "Produits en cours", False),
    (13, "Services en cours", False),
    (14, "Produits finis", False),
    (15, "Produits intermédiaires", False),
    (16, "Stocks en cours de route, en consignation ou en dépôt", False),
    (17, "TOTAL BRUT STOCKS ET EN COURS", True),
    (18, "Dépréciations des stocks", False),
    (19, "TOTAL NET DE DEPRECIATIONS", True),
]
NOTE6_COLS = [
    ("E", "Année N", False),
    ("G", "Année N-1", False),
    ("I", "Variation de stock en valeur", False),
    ("J", "Variation en %", False),
]

NOTE7_LINES = [
    (9, "Clients (hors réserves de propriété et Groupe)", False),
    (10, "Clients effets à recevoir (hors réserves de propriété et groupe)", False),
    (11, "Clients avec réserves de propriété", False),
    (12, "Clients et effets à recevoir Groupe", False),
    (13, "Créances sur cession d'immobilisations", False),
    (14, "Clients effets escomptés et non échus", False),
    (15, "Créances litigieuses ou douteuses", False),
    (16, "Clients produits à recevoir", False),
    (17, "TOTAL BRUT CLIENTS", True),
    (18, "Dépréciations des comptes clients", False),
    (19, "TOTAL NET DE DEPRECIATIONS", True),
    (20, "Clients, avances reçues hors groupe", False),
    (21, "Clients, avances reçues groupe", False),
    (22, "Autres clients créditeurs", False),
    (23, "TOTAL CLIENTS CREDITEURS", True),
]
NOTE7_COLS = [
    ("E", "Année N", False),
    ("F", "Année N-1", False),
    ("G", "Variation en %", False),
    ("H", "Créances à un an au plus", False),
    ("I", "Créances à plus d'un an et à deux ans au plus", True),
    ("J", "Créances à plus de deux ans", True),
]

NOTE8_LINES = [
    (9, "Personnel", False),
    (10, "Organismes sociaux", False),
    (11, "Etat et Collectivités publiques", False),
    (12, "Organismes internationaux", False),
    (13, "Apporteurs, associés et groupe", False),
    (14, "Compte transitoire ajustement spécial lié à la révision du SYSCOHADA (Voir Notes 8A & 8C)", False),
    (15, "Autres débiteurs divers", False),
    (16, "Comptes permanents non bloqués des établissements et des succursales", False),
    (17, "Comptes de liaison charges et produits", False),
    (18, "Comptes de liaison des sociétés en participation", False),
    (19, "TOTAL BRUT AUTRES CREANCES", True),
    (20, "Dépréciations des autres créances", False),
    (21, "TOTAL NET DE DEPRECIATIONS", True),
]
NOTE8_COLS = NOTE7_COLS

NOTE9_LINES = [
    (9, "Titres de trésor et bons de caisse à court terme", False),
    (10, "Actions", False),
    (11, "Obligations", False),
    (12, "Bons de souscription", False),
    (13, "Titres négociables hors régions", False),
    (14, "Intérêts courus", False),
    (15, "Autres valeurs assimilées", False),
    (16, "TOTAL BRUT TITRES", True),
    (17, "Dépréciations des titres", False),
    (18, "TOTAL NET DE DEPRECIATIONS", True),
]
NOTE9_COLS = NOTE5_COLS

NOTE10_LINES = [
    (9, "Effets à encaisser", False),
    (10, "Effets à l'encaissement", False),
    (11, "Chèques à encaisser", False),
    (12, "Chèques à l'encaissement", False),
    (13, "Cartes de crédit à encaisser", False),
    (14, "Autres valeurs à encaisser", False),
    (15, "TOTAL BRUT VALEURS A ENCAISSER", True),
    (16, "Dépréciations des valeurs à encaisser", False),
    (17, "TOTAL NET DE DEPRECIATIONS", True),
]
NOTE10_COLS = NOTE5_COLS

NOTE11_LINES = [
    (9, "Banques locales", False),
    (10, "Banques autres états région", False),
    (11, "Banques, dépôt à terme", False),
    (12, "Autres Banques", False),
    (13, "Banques intérêts courus", False),
    (14, "Chèques postaux", False),
    (15, "Autres établissement financiers", False),
    (16, "Etablissement financiers intérêts courus", False),
    (17, "Instruments de trésorerie", False),
    (18, "Instruments de monnaie électronique", False),
    (19, "Caisse", False),
    (20, "Régies d'avances et virements accréditifs", False),
    (21, "TOTAL BRUT DISPONIBILITES", True),
    (22, "Dépréciations", False),
    (23, "TOTAL NET DE DEPRECIATIONS", True),
]
NOTE11_COLS = NOTE5_COLS

NOTES_LOT_A = [
    ("NOTE 4", NOTE4_LINES, NOTE4_COLS, "NOTE 4 — IMMOBILISATIONS FINANCIERES (créances)"),
    ("NOTE 5", NOTE5_LINES, NOTE5_COLS, "NOTE 5 — ACTIF CIRCULANT HAO"),
    ("NOTE 5", NOTE5_DETTES_LINES, NOTE5_COLS, "NOTE 5 — DETTES CIRCULANTES HAO"),
    ("NOTE 6", NOTE6_LINES, NOTE6_COLS, "NOTE 6 — STOCKS ET EN-COURS"),
    ("NOTE 7", NOTE7_LINES, NOTE7_COLS, "NOTE 7 — CLIENTS"),
    ("NOTE 8", NOTE8_LINES, NOTE8_COLS, "NOTE 8 — AUTRES CREANCES"),
    ("NOTE 9", NOTE9_LINES, NOTE9_COLS, "NOTE 9 — TITRES DE PLACEMENT"),
    ("NOTE 10", NOTE10_LINES, NOTE10_COLS, "NOTE 10 — VALEURS A ENCAISSER"),
    ("NOTE 11", NOTE11_LINES, NOTE11_COLS, "NOTE 11 — DISPONIBILITES"),
]

# ---------------------------------------------------------------------------
# Lot B : NOTE 14, 15A, 16A, 17-20 (capitaux propres, dettes financieres,
# dettes circulantes). Comme NOTE 4-11, utilisent BalanceN ET BalanceN1.
# ---------------------------------------------------------------------------

NOTE14_LINES = [
    (9, "Primes d'émission", False),
    (10, "Prime d'apport", False),
    (11, "Prime de fusion", False),
    (12, "Prime de conversion", False),
    (13, "Autres primes", False),
    (14, "TOTAL PRIMES", True),
    (15, "Réserves légales", False),
    (16, "Réserves statutaires", False),
    (17, "Réserves de plus-values nettes à long terme", False),
    (18, "Réserves d'attribution gratuite d'actions au personnel salarié et aux dirigeants", False),
    (19, "Autres réserves réglementées", False),
    (20, "TOTAL RESERVES INDISPONIBLES", True),
    (21, "Réserves libres", False),
    (22, "Report à nouveau", False),
]
NOTE14_COLS = [
    ("F", "Année N", False),
    ("G", "Année N-1", False),
    ("H", "Variation en valeur", False),
    ("I", "Variation en %", False),
]

NOTE15A_LINES = [
    (9, "État", False),
    (10, "Régions", False),
    (11, "Départements", False),
    (12, "Communes et collectivités publiques décentralisées", False),
    (13, "Entités publiques ou mixtes", False),
    (14, "Entités et organismes privés", False),
    (15, "Organismes internationaux", False),
    (16, "Autres", False),
    (17, "TOTAL SUBVENTIONS", True),
    (18, "Amortissements dérogatoires", False),
    (19, "Plus-value de cession à réinvestir", False),
    (20, "Provisions spéciales de réévaluation", False),
    (21, "Provisions réglementées relatives aux immobilisations", False),
    (22, "Provisions réglementées relatives aux stocks", False),
    (23, "Provisions pour investissement", False),
    (24, "Autres provisions et fonds réglementés", False),
    (25, "TOTAL PROVISIONS REGLEMENTEES", True),
    (26, "TOTAL SUBVENTIONS ET PROVISIONS REGLEMENTEES", True),
]
NOTE15A_COLS = [
    ("E", "Année N", False),
    ("F", "Année N-1", False),
    ("G", "Variation en valeur", False),
    ("H", "Variation en %", False),
    ("I", "Régime fiscal", True),
    ("J", "Echéances", True),
]

NOTE16A_LINES = [
    (9, "Emprunts obligataires", False),
    (10, "Emprunts et dettes auprès des établissements de crédit", False),
    (11, "Avances reçues de l'Etat", False),
    (12, "Avances reçues et comptes courants bloqués", False),
    (13, "Dépôts et cautionnements reçus", False),
    (14, "Intérêts courus", False),
    (15, "Avances et dettes assorties de conditions particulières", False),
    (16, "Autres emprunts et dettes", False),
    (17, "Dettes liées à des participations et sociétés en participation", False),
    (18, "Comptes permanents bloqués des établissements et succursales", False),
    (19, "TOTAL EMPRUNTS ET DETTES FINANCIERES", True),
    (20, "Crédit bail immobilier", False),
    (21, "Crédit bail mobilier", False),
    (22, "Location vente", False),
    (23, "Intérêts courus", False),
    (24, "Autres dettes de location acquisition", False),
    (25, "TOTAL DETTES DE LOCATION ACQUISITION", True),
    (26, "Provisions pour litiges", False),
    (27, "Provisions pour garantie donnés aux clients", False),
    (28, "Provisions pour pertes sur marchés à achèvement futur", False),
    (29, "Provisions pour pertes de change", False),
    (30, "Provisions pour impôts", False),
    (31, "Provisions pour pensions et obligations assimilées - engagements de retraite", False),
    (32, "Actif du régime de retraite (1)", False),
    (33, "Provisions pour restructuration", False),
    (34, "Provisions pour amendes et pénalités", False),
    (35, "Provisions pour propre assureur", False),
    (36, "Provisions pour démantèlement et remise en état", False),
    (37, "Provisions de droits à réduction ou avantage en nature", False),
    (38, "Autres provisions", False),
    (39, "TOTAL PROVISIONS POUR RISQUES ET CHARGES", True),
]
NOTE16A_COLS = [
    ("E", "Année N", False),
    ("F", "Année N-1", False),
    ("G", "Variation en valeur", False),
    ("H", "Variation en %", False),
    ("I", "Dettes à un an au plus", True),
    ("J", "Dettes à plus d'un an et à deux ans au plus", True),
    ("K", "Dettes à plus de deux ans", False),
]

NOTE17_LINES = [
    (9, "Fournisseurs dettes en compte (hors groupe)", False),
    (10, "Fournisseurs, sous-traitants", False),
    (11, "Fournisseurs, réserve de propriété", False),
    (12, "Fournisseurs, retenue de garantie", False),
    (13, "Fournisseurs effets à payer (hors groupe)", False),
    (14, "Fournisseurs, dettes et effets à payer groupe", False),
    (15, "Fournisseurs, acquisitions courantes d'immobilisations", False),
    (16, "Fournisseurs factures non parvenues (hors groupe)", False),
    (17, "Fournisseurs factures non parvenues groupe", False),
    (18, "TOTAL FOURNISSEURS", True),
    (19, "Fournisseurs, avances et acomptes (hors groupe)", False),
    (20, "Fournisseurs, avances et acomptes groupe", False),
    (21, "Autres fournisseurs débiteurs", False),
    (22, "TOTAL FOURNISSEURS DEBITEURS", True),
]
NOTE17_COLS = [
    ("F", "Année N", False),
    ("G", "Année N-1", False),
    ("H", "Variation en %", False),
    ("I", "Dettes à un an au plus", False),
    ("J", "Dettes à plus d'un an et à deux ans au plus", True),
    ("K", "Dettes à plus de deux ans", True),
]

NOTE18_LINES = [
    (9, "Personnel rémunérations dues", False),
    (10, "Personnel, congés à payer", False),
    (11, "Charges sociales sur congés à payer", False),
    (12, "Autres personnel", False),
    (13, "Caisse de sécurité sociale", False),
    (14, "Caisse de retraite", False),
    (15, "Mutuelle de santé", False),
    (16, "Assurance Retraite", False),
    (17, "Autres charges sociales à payer", False),
    (18, "Autres cotisations et organismes sociaux", False),
    (19, "TOTAL DETTES SOCIALES", True),
    (20, "Etat, impôts sur les bénéfices", False),
    (21, "Etat, impôts et taxes", False),
    (22, "Etat, TVA", False),
    (23, "Etat, impôts retenus à la source", False),
    (24, "Autres dettes Etat", False),
    (25, "TOTAL DETTES FISCALES", True),
    (26, "TOTAL DETTES SOCIALES ET FISCALES", True),
]
NOTE18_COLS = [
    ("E", "Année N", False),
    ("F", "Année N-1", False),
    ("G", "Variation en valeur", False),
    ("H", "Variation en %", False),
    ("I", "Dettes à un an au plus", False),
    ("J", "Dettes à plus d'un an et à deux ans au plus", True),
    ("K", "Dettes à plus de deux ans", True),
]

NOTE19_LINES = [
    (9, "Organismes internationaux", False),
    (10, "Apporteurs, opérations sur le capital", False),
    (11, "Associés, compte courant", False),
    (12, "Associés dividendes à payer", False),
    (13, "Groupe, comptes courants", False),
    (14, "Autres dettes associés", False),
    (15, "TOTAL DETTES ASSOCIES", True),
    (16, "Créditeurs divers", False),
    (17, "Obligataires", False),
    (18, "Rémunérations d'administrateurs", False),
    (19, "Compte d'affacturage et de titrisation", False),
    (20, "Versements restant à effectuer sur titres de placement non libérés", False),
    (21, "Compte transitoire ajustement spécial lié à la révision du SYSCOHADA (Voir Note 8B)", False),
    (22, "Autres créditeurs divers", False),
    (23, "TOTAL  CREDITEURS DIVERS", True),
    (24, "Comptes permanents non bloqués des établissements et des succursales", False),
    (25, "Comptes de liaison charges et produits", False),
    (26, "Comptes de liaison des sociétés en participation", False),
    (27, "TOTAL  COMPTES DE LIAISON", True),
    (28, "TOTAL  AUTRES DETTES", True),
    (29, "Provisions pour risques et charges à court terme (voir note 28)", False),
]
NOTE19_COLS = NOTE18_COLS

NOTE20_LINES = [
    (9, "Escomptes de crédit de campagne", False),
    (10, "Escomptes de crédit ordinaires", False),
    (11, "TOTAL: BANQUES, CREDITS D'ESCOMPTE ET DE TRESORERIE", True),
    (12, "Banques locales", False),
    (13, "Banques autres états région", False),
    (14, "Autres Banques", False),
    (15, "Banques intérêts courus", False),
    (16, "Crédit de trésorerie", False),
    (17, "TOTAL: BANQUES, CREDITS DE TRESORERIE", True),
    (18, "TOTAL GENERAL", True),
]
NOTE20_COLS = [
    ("F", "Année N", False),
    ("G", "Année N-1", False),
    ("H", "Variation en %", False),
]

NOTES_LOT_B = [
    ("NOTE 14", NOTE14_LINES, NOTE14_COLS, "NOTE 14 — PRIMES ET RESERVES"),
    ("NOTE 15A", NOTE15A_LINES, NOTE15A_COLS, "NOTE 15A — SUBVENTIONS D'INVESTISSEMENT ET PROVISIONS REGLEMENTEES"),
    ("NOTE 16A", NOTE16A_LINES, NOTE16A_COLS, "NOTE 16A — DETTES FINANCIERES ET RESSOURCES ASSIMILES"),
    ("NOTE 17", NOTE17_LINES, NOTE17_COLS, "NOTE 17 — FOURNISSEURS D'EXPLOITATION"),
    ("NOTE 18", NOTE18_LINES, NOTE18_COLS, "NOTE 18 — DETTES FISCALES ET SOCIALES"),
    ("NOTE 19", NOTE19_LINES, NOTE19_COLS, "NOTE 19 — AUTRES DETTES ET PROVISIONS POUR RISQUES ET CHARGES A COURT TERME"),
    ("NOTE 20", NOTE20_LINES, NOTE20_COLS, "NOTE 20 — BANQUES, CREDIT D'ESCOMPTE ET DE TRESORERIE"),
]

# --------------------------------------------------------------- Lot C ----
# NOTE 21 a 29 (sauf 27B, a saisie manuelle, reportee au Lot D) : produits,
# achats, charges par nature, charges de personnel, provisions, charges et
# revenus financiers. Comme Lot A/B, utilisent BalanceN ET BalanceN1.
SIMPLE_VAR_COLS = [
    ("F", "Année N", False),
    ("G", "Année N-1", False),
    ("H", "Variation en %", False),
]

# NOTE 21 ligne 27 (Produits accessoires) est retiree de cette liste : dans le
# classeur Excel, F27/G27 = SUM(...) sur une ligne de detail masquee (28) via
# INDIRECT/ADDRESS, le meme principe self-referentiel que NOTE 3E/30/32/33.
# Elle est donc traitee a part comme un bloc a lignes dynamiques (voir
# compute_note21_produits_accessoires) et reinjectee dans le tableau au
# rendu (entre la ligne 26 et la ligne 29).
NOTE21_LINES_A = [
    (9, "Ventes de marchandises dans l'Etat partie", False),
    (10, "Ventes de marchandises dans les autres Etats parties de la Région (2)", False, ("F", "G")),
    (11, "Ventes de marchandises hors Région (2)", False),
    (12, "Ventes de marchandises groupe", False),
    (13, "Ventes de marchandises sur internet", False),
    (14, "TOTAL : VENTES MARCHANDISES", True),
    (15, "Ventes de produits fabriqués dans l'Etat partie", False),
    (16, "Ventes de produits fabriqués dans les autres Etats parties de la Région (2)", False, ("F", "G")),
    (17, "Ventes de produits fabriqués hors Région (2)", False),
    (18, "Ventes de produits fabriqués groupe", False),
    (19, "Ventes de produits fabriqués sur internet", False),
    (20, "TOTAL : VENTES DE PRODUITS FABRIQUES", True),
    (21, "Ventes de travaux et services dans l'Etat partie", False),
    (22, "Ventes de travaux et services dans les autres Etats parties de la Région (2)", False, ("F", "G")),
    (23, "Ventes de travaux et services hors Région (2)", False),
    (24, "Ventes de travaux et services groupe", False),
    (25, "Ventes de travaux et services sur internet", False),
    (26, "TOTAL : VENTES DE TRAVAUX ET SERVICES VENDUS", True),
]
# Production immobilisee, Subventions d'exploitation et Autres produits : le
# classeur d'origine laisse ces trois cellules vides, a ressaisir a la main.
# Le compte de resultat, lui, les calcule (RESULTAT lignes 20/21/22 : comptes
# 72, 71 et 75, credit moins debit). Les laisser manuelles exposait a une
# divergence entre la NOTE 21 et le compte de resultat, invisible et fausse.
# Elles sont donc calculees ici avec exactement les memes bornes.
NOTE21_LINES_B = [
    (29, "TOTAL : CHIFFRES D'AFFAIRES", True),
    (30, "Production immobilisée", False),
    (31, "Subventions d'exploitation", False),
    (32, "Autres produits (1)", False),
    (33, "TOTAL : AUTRES PRODUITS", True),
    (34, "TOTAL", True),
]
# Conservee pour compatibilite (libelles complets, non utilisee pour le rendu).
NOTE21_LINES = NOTE21_LINES_A + [
    (27, "Produits accessoires à détailler par nature d'activité économique", False),
] + NOTE21_LINES_B
NOTE21_COLS = SIMPLE_VAR_COLS

NOTE22_LINES = [
    (9, "Achats de marchandises dans l'Etat partie", False),
    (10, "Achats de marchandises dans les autres Etats parties de la Région (2)", False),
    (11, "Achats de marchandises hors Région (2)", False),
    (12, "Achats de marchandises groupe", False),
    (13, "TOTAL : ACHATS DE MARCHANDISES", True),
    (14, "Achats de matières premières et fournitures liées dans l'Etat partie", False),
    (15, "Achats de matières premières et fournitures liées dans les autres Etats parties de la Région (2)", False),
    (16, "Achats matières premières et fournitures liées hors Région (2)", False),
    (17, "Achats matières premières et fournitures liées groupe", False),
    (18, "TOTAL : ACHATS MATIERES PREMIERES ET FOURNITURES LIEES", True),
    (19, "Matières consommables", False),
    (20, "Matières combustibles", False),
    (21, "Produits d'entretien", False),
    (22, "Fournitures d'atelier, d'usine et de magasin", False),
    (23, "Eau", False),
    (24, "Electricité", False),
    (25, "Autres énergies", False),
    (26, "Fourniture d'entretien", False),
    (27, "Fourniture de bureau", False),
    (28, "Petit matériel et outillages", False),
    (29, "Achats études, prestations de services, de travaux matériels et équipements", False),
    (30, "Achats d'emballages", False),
    (31, "Frais sur achats (1)", False),
    (32, "Remises rabais, remises et ristournes (non ventilés)", False),
    (33, "TOTAL : AUTRES ACHATS", True),
]
NOTE22_COLS = SIMPLE_VAR_COLS

NOTE23_LINES = [
    (9, "Transports sur ventes", False),
    (10, "Transports pour le compte de tiers", False),
    (11, "Transport du personnel", False),
    (12, "Transports de plis", False),
    (13, "Voyage déplacement (transport)", False),
    (14, "Transport entre établissements ou chantiers", False),
    (15, "Transports administratifs", False),
    (16, "TOTAL", True),
]
NOTE23_COLS = SIMPLE_VAR_COLS

NOTE24_LINES = [
    (9, "Sous-traitance générale", False),
    (10, "Locations et charges locatives", False),
    (11, "Redevances de location acquisition", False),
    (12, "Entretien, réparations et maintenance", False),
    (13, "Primes d'assurance", False),
    (14, "Etudes, recherches et documentation", False),
    (15, "Publicité, publications, relations publiques", False),
    (16, "Frais de télécommunications", False),
    (17, "Frais bancaires", False),
    (18, "Rémunérations d'intermédiaires et de conseils", False),
    (19, "Frais de formation du personnel", False),
    (20, "Redevances pour brevets, licences, logiciels, concession et droits similaires", False),
    (21, "Cotisations", False),
    (22, "Rémunérations de personnel extérieur à l'entité", False),
    (23, "Autres charges externes", False),
    (24, "TOTAL", True),
]
NOTE24_COLS = SIMPLE_VAR_COLS

NOTE25_LINES = [
    (9, "Impôts et taxes directs", False),
    (10, "Impôts et taxes indirects", False),
    (11, "Droits d'enregistrement", False),
    (12, "Pénalités et amendes fiscales", False),
    (13, "Autres impôts et taxes", False),
    (14, "TOTAL", True),
]
NOTE25_COLS = SIMPLE_VAR_COLS

NOTE26_LINES = [
    (9, "Pertes sur créances clients", False),
    (10, "Pertes sur autres débiteurs", False),
    (11, "Quote-part de résultat sur opérations faites en commun", False),
    (12, "Valeur comptable des cessions courantes d'immobilisations", False),
    (13, "Perte de change sur créances et dettes commerciales", False),
    (14, "Pénalités et amendes pénales", False),
    (15, "Indemnités de fonction et autres rémunérations d'administrateurs", False),
    (16, "Dons et mécénat", False),
    (17, "Autres charges diverses", False),
    (18, "Charges pour dépréciations et provisions pour risques à court terme d'exploitation (voir note 28)", False),
    (19, "TOTAL", True),
]
NOTE26_COLS = SIMPLE_VAR_COLS

NOTE27A_LINES = [
    (9, "Rémunérations directes versées au personnel national", False),
    (10, "Rémunérations directes versées au personnel non national", False),
    (11, "Indemnités forfaitaires versées au personnel", False),
    (12, "Charges sociales (personnel national)", False),
    (13, "Charges sociales (personnel non national)", False),
    (14, "Rémunérations et charges sociales de l'exploitant individuel", False),
    (15, "Rémunération transférée de personnel extérieur", False),
    (16, "Autres charges sociales", False),
    (17, "TOTAL", True),
]
NOTE27A_COLS = SIMPLE_VAR_COLS

NOTE28_LINES = [
    (11, "Provisions réglementées", False),
    (12, "Provisions financières pour risques et charges", False, ("G", "H", "J", "K")),
    (13, "Dépréciations des immobilisations", False, ("G", "H", "J", "K")),
    (14, "TOTAL DOTATIONS", True),
    (15, "Dépréciations des stocks et en cours", False, ("H", "K")),
    (16, "Dépréciations des comptes fournisseurs", False, ("H", "K")),
    (17, "Dépréciations des comptes clients", False, ("H", "K")),
    (18, "Dépréciations autres créances d'exploitation", False, ("H", "K")),
    (19, "Dépréciations des comptes de créances HAO", False, ("F", "K")),
    (20, "Dépréciations des titres de placement", False, ("H", "K")),
    (21, "Dépréciations des valeurs à encaisser", False, ("H", "K")),
    (22, "Dépréciations des comptes banques", False, ("H", "K")),
    (23, "Dépréciations des comptes établissements financiers et assimilés", False, ("H", "K")),
    (24, "Dépréciations des comptes d'instruments de trésorerie", False, ("H", "K")),
    (25, "Provisions pour risques à court terme d'exploitation", False),
    (26, "Provisions pour risques à court terme HAO", False),
    (27, "Provisions pour risques à court terme à caractère financier", False),
    (28, "TOTAL CHARGES POUR DEPRECIATIONS ET PROVISIONS A COURT TERME", True),
    (29, "TOTAL", True),
]
NOTE28_COLS = [
    ("E", "Ouverture", False),
    ("F", "Dotations - exploitation", False),
    ("G", "Dotations - financières", False),
    ("H", "Dotations - HAO", False),
    ("I", "Reprises - exploitation", False),
    ("J", "Reprises - financières", False),
    ("K", "Reprises - HAO", False),
    ("L", "Clôture", False),
]

NOTE29_LINES = [
    (9, "Intérêts des emprunts", False),
    (10, "Intérêts dans loyers de locations acquisition", False),
    (11, "Escomptes accordés", False),
    (12, "Autres intérêts", False),
    (13, "Escomptes des effets de commerce", False),
    (14, "Pertes de change financières", False),
    (15, "Pertes sur cessions de titres de placement", False),
    (16, "Malis provenant d'attribution gratuite d'actions au personnel salarié et aux dirigeants", False),
    (17, "Pertes et charges sur risques financiers", False),
    (18, "Charges pour dépréciation et provisions à court terme à caractère financier (voir note 28)", False),
    (19, "SOUS TOTAL : FRAIS FINANCIERS (A)", True),
    (20, "Intérêts de prêts et créances diverses", False),
    (21, "Revenus de participations et autres titres immobilisés", False),
    (22, "Escomptes obtenus", False),
    (23, "Revenus de placement", False),
    (24, "Intérêts dans loyers de location-financement", False),
    (25, "Gains de change financiers", False),
    (26, "Gains sur cessions de titres de placement", False),
    (27, "Gains sur risques financiers", False),
    (28, "Reprises de charges pour dépréciation et provisions à court terme à caractère financier (voir note 28)", False),
    (29, "SOUS TOTAL : REVENUS FINANCIERS (B)", True),
    (30, "SOUS TOTAL (contrôle) : RESULTAT FINANCIER (B) - (A)", True),
]
NOTE29_COLS = SIMPLE_VAR_COLS

# NOTE 21 est retiree de cette liste generique : la ligne 27 (Produits
# accessoires) a besoin d'un bloc a lignes dynamiques + saisie des cellules
# en jaune (voir compute_note21, carte dediee "note-21" dans le template).
NOTES_LOT_C = [
    ("NOTE 22", NOTE22_LINES, NOTE22_COLS, "NOTE 22 — ACHATS"),
    ("NOTE 23", NOTE23_LINES, NOTE23_COLS, "NOTE 23 — TRANSPORTS"),
    ("NOTE 24", NOTE24_LINES, NOTE24_COLS, "NOTE 24 — SERVICES EXTERIEURS"),
    ("NOTE 25", NOTE25_LINES, NOTE25_COLS, "NOTE 25 — IMPOTS ET TAXES"),
    ("NOTE 26", NOTE26_LINES, NOTE26_COLS, "NOTE 26 — AUTRES CHARGES"),
    ("NOTE 27A", NOTE27A_LINES, NOTE27A_COLS, "NOTE 27A — CHARGES DE PERSONNEL"),
    ("NOTE 28", NOTE28_LINES, NOTE28_COLS, "NOTE 28 — DOTATIONS ET CHARGES POUR PROVISIONS ET DEPRECIATIONS"),
    ("NOTE 29", NOTE29_LINES, NOTE29_COLS, "NOTE 29 — CHARGES ET REVENUS FINANCIERS"),
]

# --------------------------------------------------------------- Lot D ----
# Feuilles annexes restantes (12, 13, 15B, 16B/16B BIS/16C, 27B,
# 30, 32, 33, 37) : contrairement a leur etiquette "saisie manuelle" dans le
# plan de travail, la plupart contiennent de vraies formules Excel (SUM,
# IFERROR, INDIRECT/ADDRESS dynamique comme NOTE 3E/NOTE 21) ; seules les
# cellules de detail (comptes, montants, hypotheses) sont a saisie manuelle.
# NOTE 35, 38, 39 sont purement textuelles (aucune formule ni donnee
# chiffree) et sont traitees a part (voir NOTES_TEXTE_DEFS plus bas).
# NOTE 8A/8B/8C ont ete retirees de l'application a la demande du client.

NOTE12_ECARTS_COLS = [
    ("E", "Devises", True),
    ("F", "Montant en devises", True),
    ("G", "Cours UML année acquisition", True),
    ("H", "Cours UML au 31/12", True),
    ("I", "Variation en valeur", False),
]
NOTE12_ECARTS_LINES = [
    (11, "Ecart de conversion actif (créances/dettes concernées)", False),
    (13, "Ecart de conversion passif (créances/dettes concernées)", False),
]
NOTE12_TRANSFERTS_COLS = [
    ("G", "Année N", True),
    ("H", "Année N-1", True),
    ("I", "Variation en %", False),
]
NOTE12_TRANSFERTS_LINES = [
    (18, "Transferts de charges d'exploitation", False),
    (20, "Transferts de charges financières", False),
]

# Listes imposees par la DGI pour la NOTE 13 (feuille "Referentiels" du
# classeur officiel) : 244 pays de residence et deux natures de titres. Une
# valeur hors liste fait rejeter le depot sur e-impots.
try:
    with open(os.path.join(BASE_DIR, "listes_note13.json"), encoding="utf-8") as _fh:
        LISTES_NOTE13 = json.load(_fh)
except Exception:
    LISTES_NOTE13 = {"pays_residence": [], "nature_actions": []}

# NOTE13_COLS / NOTE13_LINES : constantes devenues inutilisees. La structure
# reelle de la note est definie dans compute_note13, qui distingue colonnes de
# texte et colonnes numeriques — distinction que ces deux listes ignoraient.
# Elles sont retirees pour qu'une relecture ne s'y fie pas par erreur.

NOTE15B_COLS = [
    ("G", "Année N", True),
    ("H", "Année N-1", True),
    ("I", "Variation en valeur", False),
    ("J", "Variation en %", False),
    ("K", "Echéances", True),
]
NOTE15B_LINES = [
    (9, "Titres participatifs", False),
    (10, "Avances conditionnées", False),
    (11, "Titres subordonnés à durée indéterminée (T.S.D.I.)", False),
    (12, "Obligations remboursables en actions (O.R.A.)", False),
    (13, "Autres avances et dettes assorties de conditions particulières", False),
    (14, "TOTAL AUTRES FONDS PROPRES", True),
]

NOTE16B_HYP_COLS = [("H", "Année N", True), ("I", "Année N-1", True)]
NOTE16B_HYP_LINES = [
    (10, "Taux d'augmentation des salaires", False),
    (11, "Taux d'actualisation", False),
    (12, "Taux d'inflation", False),
    (13, "Probabilité d'être présent à la date de départ à la retraite", False),
    (14, "Probabilité d'être en vie à l'âge de départ à la retraite", False),
    (15, "Taux de rendement effectif des actifs du régime", False),
]
NOTE16B_VAR_COLS = [("H", "Année N", True), ("I", "Année N-1", True)]
NOTE16B_VAR_LINES = [
    (21, "Obligation au titre des engagements de retraite à l'ouverture", False),
    (22, "Coût des services rendus au cours de l'exercice", False),
    (23, "Coût financier", False),
    (24, "Pertes actuarielles / (gain)", False),
    (25, "Prestations payées au cours de l'exercice", False),
    (26, "Coût des services passés", False),
    (27, "Obligation au titre des engagements de retraite à la clôture", False),
]
NOTE16B_SENS_COLS = [
    ("F", "Année N — Augmentation", True),
    ("G", "Année N — Diminution", True),
    ("H", "Année N-1 — Augmentation", True),
    ("I", "Année N-1 — Diminution", True),
]
NOTE16B_SENS_LINES = [
    (34, "Taux d'actualisation (variation de ...%)", False),
    (35, "Taux de progression des salaires (variation de ...%)", False),
    (36, "Taux de départ du personnel (variation de ...%)", False),
]

NOTE16BBIS_ACTIFPASSIF_COLS = [("H", "Année N", True), ("I", "Année N-1", True)]
NOTE16BBIS_ACTIFPASSIF_LINES = [
    (10, "Valeur actuelle de l'obligation résultant de régimes financés", False),
    (11, "Valeur actuelle des actifs affectés aux plans de retraite", False),
    (12, "Excédent / Déficit de régime", False),
]
NOTE16BBIS_ACTIFS_COLS = [
    ("F", "Année N — Rendement attendu", False),
    ("G", "Année N — Juste valeur des actifs", True),
    ("H", "Année N-1 — Rendement attendu", False),
    ("I", "Année N-1 — Juste valeur des actifs", True),
]
NOTE16BBIS_ACTIFS_LINES = [
    (19, "Actions", False),
    (20, "Obligations", False),
    (21, "Autres", False),
    (22, "Total", True),
]

NOTE16C_COLS = [("G", "Année N", True), ("H", "Année N-1", True)]

NOTE27B_COLS = [
    # manual=False partout : l'editabilite reelle est pilotee ligne par
    # ligne via r.manual_cols (le groupe 2 "personnel exterieur" n'a pas
    # les colonnes masse salariale O/P/Q/R/S dans le classeur Excel, voir
    # compute_note27b).
    ("E", "Nationaux — M", False),
    ("F", "Nationaux — F", False),
    ("G", "Autres Etats Région — M", False),
    ("H", "Autres Etats Région — F", False),
    ("I", "Hors Région — M", False),
    ("J", "Hors Région — F", False),
    ("K", "TOTAL effectif", False),
    ("L", "Masse salariale — Nationaux M", False),
    ("M", "Masse salariale — Nationaux F", False),
    ("O", "Masse salariale — Autres Etats Région M", False),
    ("P", "Masse salariale — Autres Etats Région F", False),
    ("Q", "Masse salariale — Hors Région M", False),
    ("R", "Masse salariale — Hors Région F", False),
    ("S", "TOTAL masse salariale", False),
]
NOTE27B_LINES = [
    (12, "1. Cadres supérieurs", False),
    (13, "2. Techniciens supérieurs et cadres moyens", False),
    (14, "3. Techniciens, agents de maîtrise et ouvriers qualifiés", False),
    (15, "4. Employés, manœuvres, ouvriers et apprentis", False),
    (16, "TOTAL (1) — personnel propre (A)", True),
    (17, "Permanents", False),
    (18, "Saisonniers", False),
    (22, "Personnel extérieur — 1. Cadres supérieurs", False),
    (23, "Personnel extérieur — 2. Techniciens supérieurs et cadres moyens", False),
    (24, "Personnel extérieur — 3. Techniciens, agents de maîtrise et ouvriers qualifiés", False),
    (25, "Personnel extérieur — 4. Employés, manœuvres, ouvriers et apprentis", False),
    (26, "TOTAL (2) — personnel extérieur", True),
    (27, "Permanents", False),
    (28, "Saisonniers", False),
    (29, "TOTAL (1 + 2)", True),
]

NOTE30_COLS = [
    ("F", "Année N", True),
    ("G", "Année N-1", True),
    ("H", "Variation en %", False),
]
# NOTE30_LINES (9-29) a ete remplace par les deux listes ci-dessous : dans
# le classeur source, les lignes 9/18/19/29 sont des totaux calcules (SUM)
# et les lignes 10/20 ("Détail à préciser") ne reservent qu'une seule ligne
# mais avec une formule SUM dynamique (INDIRECT/ADDRESS) qui tolere
# l'insertion de lignes — voir compute_note30 plus bas (saisie manuelle
# avec "+ Ajouter une ligne" pour le detail, totaux 100% automatiques).
NOTE30_CHARGES_FIXED_LINES = [
    (11, "Charges liées aux opérations de restructuration"),
    (12, "Pertes sur créances HAO"),
    (13, "Dons et libéralités accordés"),
    (14, "Abandons de créances consentis"),
    (15, "Charges pour dépréciations et provisions pour risques à court terme HAO"),
    (16, "Dotations hors activités ordinaires"),
    (17, "Participation des travailleurs"),
]
NOTE30_PRODUITS_FIXED_LINES = [
    (21, "Produits liés aux opérations de restructuration"),
    (22, "Indemnités et subventions HAO"),
    (23, "Dons et libéralités obtenus"),
    (24, "Abandons de créances obtenus"),
    (25, "Transfert de charges H.A.O"),
    (26, "Reprises de charges pour dépréciations et provisions pour risques à court terme HAO"),
    (27, "Reprises des charges, provisions et dépréciations H.A.O"),
    (28, "Subventions d'équilibre"),
]

NOTE32_COLS = [
    ("E", "Vendue dans le pays — Qté", True),
    ("F", "Vendue dans le pays — Valeur", True),
    ("G", "Vendue autres pays OHADA — Qté", True),
    ("H", "Vendue autres pays OHADA — Valeur", True),
    ("I", "Vendue hors OHADA — Qté", True),
    ("J", "Vendue hors OHADA — Valeur", True),
    ("K", "Production immobilisée — Qté", True),
    ("L", "Production immobilisée — Valeur", True),
    ("M", "Stock ouverture — Qté", True),
    ("N", "Stock ouverture — Valeur", True),
]

NOTE33_COLS = [
    ("F", "Produits de l'Etat — Qté", True),
    ("G", "Produits de l'Etat — Valeur", True),
    ("H", "Importés, achetés dans l'Etat — Qté", True),
    ("I", "Importés, achetés dans l'Etat — Valeur", True),
    ("J", "Importés, achetés hors de l'Etat — Qté", True),
    ("K", "Importés, achetés hors de l'Etat — Valeur", True),
    ("L", "Variation des stocks (valeur)", True),
]

NOTE37_COLS = [
    ("H", "Montant", True),
    # Le taux ne se saisit que sur la derniere ligne : declare non saisissable
    # ici, il est ouvert ligne par ligne (voir NOTE37_LINES). Sans cela une
    # case de saisie du taux apparaissait sur les vingt lignes de la note.
    ("D", "Taux d'imposition (en pourcentage)", False),
]
NOTE37_LINES = [
    (9, "RESULTAT NET COMPTABLE DE L'EXERCICE", True),
    (11, "Amortissements non déductibles", False),
    (12, "Provisions non déductibles", False),
    (13, "Intérêts excédentaires des comptes courants d'associés", False),
    (14, "Rémunérations allouées à l'exploitant individuel et associés de personnes", False),
    (15, "Avantages en nature de l'exploitant individuel et associés de personnes", False),
    (16, "Impôts non déductibles (IMF, BIC, IGR... impôts non payés)", False),
    (17, "Amendes et pénalités de toute nature", False),
    (18, "Plus-values exonérées non réinvesties", False),
    (19, "Dons et subventions", False),
    (20, "Rémunérations des gérants majoritaires de SARL", False),
    (21, "Indemnités de fonction et autres rémunérations aux administrateurs", False),
    (22, "Autres charges non déductibles", False),
    (23, "TOTAL DES REINTEGRATIONS", True),
    (25, "Provisions antérieurement taxées ou définitivement exonérées réintégrées", False),
    (26, "Réfactions sur produits financiers", False),
    (27, "Réfactions sur produits d'actions", False),
    (28, "Déductions Art. 110 du CGI", False),
    (29, "Divers", False),
    (30, "TOTAL DES DEDUCTIONS", True),
    (31, "RESULTAT IMPOSABLE AVANT DEDUCTION DES DEFICITS", True),
    (32, "DEFICITS ANTERIEURS A L'EXERCICE", False),
    (33, "AMORTISSEMENTS REGULIEREMENT DIFFERES", False),
    (34, "AMORTISSEMENTS DE L'EXERCICE A DIFFERER", False),
    (35, "RESULTAT FISCAL DE L'EXERCICE", True),
    (36, "IMPOTS SUR LE RESULTAT (taux x résultat fiscal, colonne D)", True, ("D",)),
]

# Chaque entree : (sheet, lines, cols, titre). Le meme nom de feuille peut
# apparaitre plusieurs fois (ex. NOTE 12, NOTE 16B) quand le classeur
# original juxtapose plusieurs mini-tableaux de structure differente sur la
# meme feuille : ils partagent le meme cache de calcul (calcule une seule
# fois par feuille), seul l'affichage est scinde.
NOTES_LOT_D = [
    ("NOTE 12", NOTE12_ECARTS_LINES, NOTE12_ECARTS_COLS, "NOTE 12 — ECARTS DE CONVERSION"),
    ("NOTE 12", NOTE12_TRANSFERTS_LINES, NOTE12_TRANSFERTS_COLS, "NOTE 12 — TRANSFERTS DE CHARGES"),
    ("NOTE 15B", NOTE15B_LINES, NOTE15B_COLS, "NOTE 15B — AUTRES FONDS PROPRES"),
    ("NOTE 16B", NOTE16B_HYP_LINES, NOTE16B_HYP_COLS, "NOTE 16B — HYPOTHESES ACTUARIELLES (ENGAGEMENTS DE RETRAITE)"),
    ("NOTE 16B", NOTE16B_VAR_LINES, NOTE16B_VAR_COLS, "NOTE 16B — VARIATION DE LA VALEUR DE L'ENGAGEMENT DE RETRAITE"),
    ("NOTE 16B", NOTE16B_SENS_LINES, NOTE16B_SENS_COLS, "NOTE 16B — ANALYSE DE SENSIBILITE DES HYPOTHESES ACTUARIELLES"),
    ("NOTE 16B BIS", NOTE16BBIS_ACTIFPASSIF_LINES, NOTE16BBIS_ACTIFPASSIF_COLS, "NOTE 16B BIS — ACTIF/PASSIF NET DES REGIMES FINANCES"),
    ("NOTE 16B BIS", NOTE16BBIS_ACTIFS_LINES, NOTE16BBIS_ACTIFS_COLS, "NOTE 16B BIS — VALEUR ACTUELLE DES ACTIFS DU REGIME"),
    ("NOTE 37", NOTE37_LINES, NOTE37_COLS, "NOTE 37 — DETERMINATION DE L'IMPOT SUR LE RESULTAT"),
]
# NOTE 16C, 30, 32, 33 : retirees de la boucle generique ci-dessus et traitees
# a part (compute_note16c/30/32/33 plus bas) car elles ont besoin de lignes de
# detail dynamiques ("+ Ajouter une ligne") et d'un total calcule en Python
# (le classeur source ne reserve qu'une seule ligne de detail par section).
# NOTE 27B : retiree elle aussi de la boucle generique (compute_note27b plus
# bas) — contrairement a ce que suggerait le commentaire ci-dessus, cette
# feuille n'a PAS d'entree dans sheets_raw.json (aucune formule extraite),
# donc le mecanisme generique (cache de formules) renvoyait des totaux
# vides pour la colonne K et les lignes TOTAL (16, 26, 29) au lieu des
# vraies formules =SUM(E:J) / sommes par categorie du classeur source.
# NOTE 13 : retiree de meme (compute_note13 plus bas) — feuille absente de
# sheets_raw.json ; le classeur source ne reserve qu'une seule ligne de
# detail "Actionnaire / associe" (ligne 10, formule SUM totale dynamique
# tolerant l'insertion de lignes), avec K (Montant total) = L8 (valeur
# nominale, saisie unique) * J (Nombre), calcule et non saisi, plus une
# ligne fixe "Apporteurs, capital non appele" (ligne 11, montant K11 saisi
# directement) et un TOTAL (ligne 12) = somme des K du detail + K11.

# NOTE 35, 38, 39 : feuilles purement textuelles (aucune formule, aucune
# donnee chiffree dans le classeur d'origine) — zones de commentaire libre,
# stockees dans la table note_texte (par exercice/feuille/champ).
NOTES_TEXTE_DEFS = [
    ("NOTE 2", "NOTE 2 — INFORMATIONS OBLIGATOIRES", [
        ("conformite", "A - Déclaration de conformité au SYSCOHADA et faits marquants de l'exercice (2000 caractères max)"),
        ("regles_methodes", "B - Règles et méthodes comptables (2000 caractères max)"),
        ("derogations", "C - Dérogation aux postulats et conventions comptables (2000 caractères max)"),
        ("infos_complementaires", "D - Informations complémentaires relatives au bilan, au compte de résultat et au tableau des flux de trésorerie (2000 caractères max)"),
    ]),
    ("NOTE 35", "NOTE 35 — INFORMATIONS SOCIALES, ENVIRONNEMENTALES ET SOCIETALES", [
        ("emploi", "Emploi (effectif, embauches/licenciements, rémunérations)"),
        ("relations_sociales", "Relations sociales (dialogue social, accords collectifs)"),
        ("sante_securite", "Santé et sécurité au travail"),
        ("formation", "Formation"),
        ("egalite", "Égalité de traitement (femmes/hommes, personnes handicapées)"),
        ("env_general", "Politique générale en matière environnementale"),
        ("pollution_dechets", "Pollution et gestion des déchets"),
        ("ressources", "Utilisation durable des ressources"),
        ("climat", "Changement climatique (gaz à effet de serre)"),
        ("biodiversite", "Protection de la biodiversité"),
        ("impact_territorial", "Impact territorial, économique et social de l'activité"),
        ("relations_parties", "Relations avec les personnes/organisations intéressées par l'activité"),
        ("sous_traitance", "Sous-traitance et fournisseurs"),
    ]),
    ("NOTE 38", "NOTE 38 — EVENEMENTS POSTERIEURS A LA CLOTURE DE L'EXERCICE", [
        ("date_arrete", "Date d'arrêté des états financiers"),
        ("organe_publication", "Organe ayant autorisé la publication des comptes"),
        ("avec_ajustement", "A — Evénements postérieurs donnant lieu à des ajustements"),
        ("sans_ajustement", "B — Evénements postérieurs ne donnant pas lieu à des ajustements"),
        ("continuite", "C — Evénements remettant en cause la continuité d'exploitation"),
    ]),
    ("NOTE 39", "NOTE 39 — CHANGEMENTS DE METHODES, D'ESTIMATIONS ET CORRECTIONS D'ERREURS", [
        ("methodes", "A — Changements de méthodes comptables"),
        ("estimations", "B — Changements d'estimations"),
        ("corrections", "C — Corrections d'erreurs"),
    ]),
]

# ----------------------------------------------------------------------------
# SOMMAIRE : feuille maitresse d'identification de l'entite (lignes 27-49 du
# classeur). C'est la SEULE feuille ou ces champs sont saisis ; GARDE et les
# FICHE R1/R2 ne font que les reprendre par formule (=Sommaire!D27, etc.) en
# entete ou dans une cellule. Pas de colonne dediee dans la table clients pour
# ces champs complementaires -> mecanisme generique note_texte
# (sheet="SOMMAIRE", champ=cle ci-dessous), comme pour les notes 35/38/39.
SOMMAIRE_CHAMPS = [
    ("sigle", "Sigle usuel"),
    ("caisse_sociale", "N° de caisse sociale"),
    ("repertoire_entreprises", "N° répertoire des entreprises"),
    ("agrement_prioritaire", "Agrément prioritaire"),
    ("code_importateur", "N° Code Importateur"),
    ("forme_juridique", "Forme juridique"),
    ("telephone", "N° de téléphone"),
    ("email", "Email"),
    ("forme_juridique_autre", "Si autre forme juridique, préciser"),
    ("exercice_debut", "Exercice du"),
    ("exercice_fin", "Exercice clos le (au)"),
    ("activite_principale", "Désignation de l'activité"),
    ("exercice_precedent_debut", "Exercice précédent du"),
    ("exercice_precedent_fin", "Exercice précédent clos le"),
    ("boite_postale_code", "Boîte Postale — code"),
    ("boite_postale", "Boîte Postale — numéro"),
    ("boite_postale_ville", "Boîte Postale — ville"),
    ("date_arret_comptes", "Date d'arrêt des comptes"),
    ("commune", "Commune"),
    ("quartier", "Quartier"),
    ("annee_premier_exercice", "Année du premier exercice"),
    ("greffe", "Greffe"),
    ("rccm", "N° Registre du Commerce (RCCM)"),
    ("taux_bic_bnc", "Taux d'imposition BIC / BNC"),
    ("regime_fiscal", "Régime fiscal"),
    ("centre_depot", "Centre des Impôts (centre de dépôt)"),
    ("taux_imf", "Taux IMF"),
    ("pays_siege", "Pays Siège social"),
    ("code_activite", "Code activité principale"),
]

# ----------------------------------------------------------------------------
# Listes déroulantes pour les champs SOMMAIRE qui ont une liste fermée dans le
# classeur d'origine (feuille "Code" : tables FormeJuridique, RegimeFiscal,
# PaysSiege, et le Oui/Non d'Agrément prioritaire). La valeur enregistrée est
# le libellé (cohérent avec les fiches R1/R2 qui affichent le libellé), le
# code numérique d'origine est juste informatif ici.
OUI_NON_CHOICES = ["Oui", "Non"]

FORME_JURIDIQUE_CHOICES = [
    "SA publique", "SA", "SAS", "SARL", "SCS", "SNC", "SP", "GIE",
    "Association", "Autre forme juridique",
]

REGIME_FISCAL_CHOICES = ["Réel normal", "Réel simplifié", "Synthétique", "Forfait"]

PAYS_SIEGE_CHOICES = [
    "Bénin", "Burkina", "Cameroun", "Centrafrique", "Comores", "Congo",
    "Côte d'Ivoire", "Gabon", "Guinée Bissau", "Guinée Conakry",
    "Guinée Equatoriale", "Mali", "Niger", "Sénégal", "Tchad", "Togo",
    "Afrique du Sud", "Autres pays africains", "Suisse", "France",
    "Autres pays de l'Union Européenne", "U.S.A.", "Canada", "Brésil",
    "Autres pays américains", "Chine", "Inde", "Liban",
    "Autres pays asiatiques", "Russie", "Autres pays",
]

# Code statistique à 2 chiffres par pays (feuille "Code", table PaysSiege,
# colonnes 1+2 concaténées) — sert à calculer ZZ1 sur FICHE R2 (Q13).
PAYS_SIEGE_CODES = {
    "Bénin": "01", "Burkina": "02", "Cameroun": "09", "Centrafrique": "10",
    "Comores": "15", "Congo": "11", "Côte d'Ivoire": "03", "Gabon": "12",
    "Guinée Bissau": "04", "Guinée Conakry": "16", "Guinée Equatoriale": "13",
    "Mali": "05", "Niger": "06", "Sénégal": "07", "Tchad": "14", "Togo": "08",
    "Afrique du Sud": "20", "Autres pays africains": "21", "Suisse": "22",
    "France": "23", "Autres pays de l'Union Européenne": "39", "U.S.A.": "40",
    "Canada": "41", "Brésil": "43", "Autres pays américains": "49",
    "Chine": "50", "Inde": "52", "Liban": "53", "Autres pays asiatiques": "59",
    "Russie": "60", "Autres pays": "99",
}

CIAP_CHOICES = [
    ('A0101', 'AGRICULTURE VIVRIÈRE'),
    ('A010101', 'Culture de céréales'),
    ('A010102', 'Culture de tubercules'),
    ('A010103', 'Culture de fruits'),
    ('A010104', 'Culture de légumes et plantes à épices et aromatiques'),
    ('A0102', "AGRICULTURE DESTINÉE À L'INDUSTRIE OU À L'EXPORTATION"),
    ('A010201', 'Culture du cacao'),
    ('A010202', 'Culture du café'),
    ('A010203', 'Hévéaculture'),
    ('A010204', 'Culture du coton'),
    ('A010205', "Culture de la banane douce, de l'ananas et la mangue"),
    ('A010206', "Culture de l'anacarde"),
    ('A010207', 'Culture de la canne à sucre'),
    ('A010208', 'Culture de graines et fruits oléagineux'),
    ('A010209', 'Horticulture et Reproduction des plantes'),
    ('A010210', "Culture d'autres produits destinés à l'industrie ou à l'exportation"),
    ('A0103', 'ÉLEVAGE ET CHASSE'),
    ('A010301', 'Élevage'),
    ('A010302', 'Chasse'),
    ('A0104', "ACTIVITÉS ANNEXES À L'AGRICULTURE, L'ÉLEVAGE ET LA CHASSE"),
    ('A010401', "Activités de soutien à l'agriculture"),
    ('A010402', "Activités de soutien à l'élevage"),
    ('A010403', 'Activités de soutien à la chasse'),
    ('A0201', 'SYLVICULTURE ET EXPLOITATION FORESTIÈRE'),
    ('A020101', 'Sylviculture'),
    ('A020102', 'Exploitation Forestière'),
    ('A020103', 'Production de charbon de bois'),
    ('A020200', 'Cueillettes, récolte de produits forestiers non ligneux'),
    ('A0203', "ACTIVITÉS DE SOUTIEN À LA SYLVICULTURE ET À L'EXPLOITATION FORESTIÈRE"),
    ('A020300', "Activités de soutien à la sylviculture et à l'exploitation forestière"),
    ('A0301', 'PÊCHE'),
    ('A030101', 'Pêche maritime'),
    ('A030102', 'Pêche en eau douce'),
    ('A0302', 'AQUACULTURE, PISCICULTURE'),
    ('A030201', 'Pisciculture'),
    ('A030202', 'Aquaculture'),
    ('B0500', 'EXTRACTION DE CHARBON ET DE LIGNITE'),
    ('B050000', 'Extraction de charbon et de lignite'),
    ('B0600', "EXTRACTION D'HYDROCARBURES"),
    ('B060001', 'Extraction de pétrole brut'),
    ('B060002', 'Extraction de gaz naturel'),
    ('B0701', 'EXTRACTION DE MINERAIS DE FER'),
    ('B070100', 'Extraction de minerais de fer'),
    ('B0702', 'EXTRACTION DE MINERAIS DE MÉTAUX NON FERREUX'),
    ('B070201', 'Extraction de minerais de métaux précieux'),
    ('B070202', "Extraction d'autres minerais de métaux non ferreux"),
    ('B0801', "EXTRACTION DE PIERRES, DE SABLES ET D'ARGILES"),
    ('B080100', "Extraction de pierres, de sables et d'argiles"),
    ('B0802', 'ACTIVITÉS EXTRACTIVES N.C.A.'),
    ('B080201', 'Extraction de phosphates et de sels de potassium, naturels'),
    ('B080202', "Extractions de minéraux pour l'industrie chimique"),
    ('B080203', 'Extraction ou production de sel et de natron'),
    ('B080204', 'Extraction de pierres précieuses et semi-précieuses'),
    ('B080205', 'Autres extractions'),
    ('B0901', "ACTIVITÉS DE SOUTIEN À L'EXTRACTION D'HYDROCARBURES"),
    ('B090100', "Activités de soutien à l'extraction d'hydrocarbures"),
    ('B0902', 'ACTIVITÉS DE SOUTIEN AUX AUTRES INDUSTRIES EXTRACTIVES'),
    ('B090200', 'Activités de soutien aux autres industries extractives'),
    ('C1001', 'ABATTAGE, TRANSFORMATION ET CONSERVATION DE LA VIANDE'),
    ('C100101', 'Abattage, Transformation et conservation de la viande'),
    ('C100102', 'Préparation de produits à base de viande'),
    ('C1002', 'TRANSFORMATION ET CONSERVATION DE POISSONS, CRUSTACÉS ET MOLLUSQUES'),
    ('C100201', 'Congélation de poissons, crustacés et mollusques'),
    ('C100202', 'Séchage, salage ou fumage du poisson'),
    ('C100203', 'Autres transformation et conservation des poissons, crustacés et mollusques'),
    ('C1003', 'TRANSFORMATION ET CONSERVATION DE FRUITS ET LÉGUMES'),
    ('C100300', 'Transformation et conservation de fruits et légumes'),
    ('C1004', "FABRICATION DE CORPS GRAS D'ORIGINE ANIMALE ET VÉGÉTALE"),
    ('C100400', "Fabrication de corps gras d'origine animale et végétale"),
    ('C1005', 'TRAVAIL DES GRAINS ; FABRICATION DE PRODUITS AMYLACÉS'),
    ('C100501', 'Travail des grains'),
    ('C100502', 'Transformation du manioc et fabrication de produits amylacés'),
    ('C1006', 'FABRICATION DE PRODUITS ALIMENTAIRES À BASE DE CÉRÉALES N.C.A.'),
    ('C100601', 'Fabrication de pain et de pâtisseries fraîches'),
    ('C100602', 'Biscuiterie et pâtisserie de conservation'),
    ('C100603', 'Fabrication de pâtes alimentaires, de semoules et de produits farineux similaires'),
    ('C1007', 'TRANSFORMATION DU CACAO ET DU CAFÉ'),
    ('C100701', 'Transformation du cacao'),
    ('C100702', 'Transformation du café'),
    ('C1008', "FABRICATION D'AUTRES PRODUITS ALIMENTAIRES"),
    ('C100801', 'Fabrication de produits laitiers et de glaces'),
    ('C100802', 'Fabrication de sucre et de confiserie'),
    ('C100803', 'Fabrication de thé'),
    ('C100804', 'Fabrication de condiments et assaisonnements'),
    ('C100805', "Fabrication d'aliments pour animaux"),
    ('C100806', 'Fabrication de denrées diverses n.c.a.'),
    ('C1101', 'FABRICATION DE BOISSONS ALCOOLISÉES'),
    ('C110101', 'Fabrication de malt et de bière'),
    ('C110102', "Fabrication d'autres boissons alcoolisées"),
    ('C1102', "FABRICATION DE BOISSONS NON ALCOOLISÉES ET D'EAUX MINÉRALES"),
    ('C110200', "Fabrication de boissons non alcoolisées et d'eaux minérales"),
    ('C1200', 'FABRICATION DE PRODUITS À BASE DE TABAC'),
    ('C120000', 'Fabrication de produits à base de tabac'),
    ('C1301', 'FILATURE, TISSAGE ET ENNOBLISSEMENT DE TEXTILE'),
    ('C130101', 'Filature de textile'),
    ('C130102', 'Tissage de textile'),
    ('C130103', 'Ennoblissement de textile'),
    ('C1302', "FABRICATION D'AUTRES ARTICLES TEXTILES"),
    ('C130201', 'Fabrication de tapis et moquettes'),
    ('C130202', "Fabrication d'étoffes à mailles et d'articles textiles non vestimentaires"),
    ('C1401', 'FABRICATION DE VÊTEMENTS'),
    ('C140100', 'Fabrication de vêtements'),
    ('C1402', 'SERVICE DE COUTURE SUR MESURE'),
    ('C140200', 'Service de couture sur mesure'),
    ('C1501', "TRAVAIL DU CUIR ; FABRICATION D'ARTICLES DE VOYAGE"),
    ('C150101', 'Apprêt, tannage des cuirs et fourrures'),
    ('C150102', "Fabrication d'articles de voyage, de maroquinerie et de sellerie"),
    ('C1502', 'FABRICATION DE CHAUSSURES ET ARTICLES CHAUSSANTS'),
    ('C150200', 'Fabrication de chaussures et articles chaussants'),
    ('C1601', 'TRAVAIL DU BOIS'),
    ('C160100', 'Sciage, Rabotage'),
    ('C1602', "FABRICATION D'ARTICLES EN BOIS, LIÈGE, VANNERIE ET SPARTERIE"),
    ('C160201', 'Fabrication de feuilles de placage, de contreplaqués et de panneaux'),
    ('C160202', "Fabrication d'ouvrages de charpente, de menuiseries et d'emballages en bois"),
    ('C160203', "Fabrication d'articles divers en bois ou liège, vannerie et sparterie"),
    ('C1700', "FABRICATION DE PAPIER, CARTONS ET D'ARTICLES EN PAPIER OU EN CARTON"),
    ('C170001', 'Fabrication de pâte à papier, de papier et de carton'),
    ('C170002', 'Fabrication de carton ondulé et emballages en papier ou en carton'),
    ('C170003', "Fabrication d'articles en papier ou en carton"),
    ('C1801', 'IMPRIMERIE ET ACTIVITÉS CONNEXES'),
    ('C180100', 'Imprimerie et activités connexes'),
    ('C1802', "REPRODUCTION D'ENREGISTREMENTS"),
    ('C180200', "Reproduction d'enregistrement"),
    ('C1901', 'RAFFINAGE DU PÉTROLE'),
    ('C190100', 'Raffinage du pétrole'),
    ('C1902', 'COKÉFACTION'),
    ('C190200', 'Cokéfaction'),
    ('C2001', 'FABRICATION DE PRODUITS CHIMIQUES DE BASE'),
    ('C200101', "Fabrication de produits azotés et d'engrais"),
    ('C200102', "Fabrication d'autres produits chimiques de base"),
    ('C2002', 'FABRICATION DE PRODUITS CHIMIQUES FONCTIONNELS'),
    ('C200201', "Fabrication de savons, détergents et produits d'entretien"),
    ('C200202', 'Fabrication de parfums et de produits de toilette'),
    ('C200203', 'Fabrication de produits agrochimiques'),
    ('C200204', "Fabrication de peintures et vernis, adjuvants et encres d'imprimerie"),
    ('C200205', 'Fabrication de fibres artificielles ou synthétiques'),
    ('C200206', "Fabrication d'autres produits chimiques"),
    ('C2100', 'FABRICATION DE PRODUITS PHARMACEUTIQUES'),
    ('C210001', 'Industrie pharmaceutique'),
    ('C210002', 'Fabrication de médicaments traditionnels'),
    ('C2201', 'TRAVAIL DU CAOUTCHOUC'),
    ('C220101', 'Fabrication et rechapage de pneumatiques'),
    ('C220102', "Fabrication d'autres articles en caoutchouc"),
    ('C2202', 'TRAVAIL DU PLASTIQUE'),
    ('C220200', "Fabrication d'articles en plastique"),
    ('C2301', "FABRICATION DE VERRE ET D'ARTICLES EN VERRE"),
    ('C230100', "Fabrication de verre et d'articles en verre"),
    ('C2302', 'FABRICATION DE PRODUITS CÉRAMIQUES'),
    ('C230201', 'Fabrication de carreaux en céramique'),
    ('C230202', 'Fabrication de tuiles et briques'),
    ('C230203', "Fabrication d'autres produits céramiques"),
    ('C2303', 'FABRICATION DE CIMENTS ET AUTRES PRODUITS MINÉRAUX'),
    ('C230301', 'Fabrication de ciment, chaux et plâtre'),
    ('C230302', "Fabrication de matériaux et d'ouvrages en ciment, en béton ou en plâtre ; Travail de la pierre"),
    ('C230303', 'Fabrication de produits minéraux non métalliques n.c.a.'),
    ('C2401', "SIDÉRURGIE ET PREMIÈRE TRANSFORMATION DE L'ACIER"),
    ('C240100', "Sidérurgie et première transformation de l'acier"),
    ('C2402', 'MÉTALLURGIE ET PREMIÈRE TRANSFORMATION DES MÉTAUX NON FERREUX'),
    ('C240200', 'Métallurgie et première transformation des métaux non ferreux'),
    ('C2403', 'FONDERIE'),
    ('C240300', 'Fonderie'),
    ('C2501', 'FABRICATION DE STRUCTURES MÉTALLIQUES, CITERNES ET OUVRAGES CHAUDRONNÉS'),
    ('C250100', 'Fabrication de structures métalliques, citernes et ouvrages chaudronnés'),
    ('C2502', "FABRICATION D'AUTRES OUVRAGES EN MÉTAUX ; TRAVAIL DES MÉTAUX"),
    ('C250200', "Fabrication d'autres ouvrages en métaux ; travail des métaux"),
    ('C2601', "FABRICATION DE COMPOSANTS ÉLECTRONIQUES, D'ORDINATEURS ET DE PÉRIPHÉRIQUES"),
    ('C260101', 'Fabrication de composants, cartes électroniques et supports magnétiques'),
    ('C260102', "Fabrication d'ordinateurs et d'équipements périphériques"),
    ('C2602', "FABRICATION D'ÉQUIPEMENTS DE COMMUNICATION ET DE PRODUITS ÉLECTRONIQUES GRAND PUBLIC"),
    ('C260201', "Fabrication d'équipements de communication"),
    ('C260202', 'Fabrication de produits électroniques grand public'),
    ('C2603', "FABRICATION D'ÉQUIPEMENTS D'IMAGERIE MÉDICALE, DE PRÉCISION, D'OPTIQUE ET D'HORLOGERIE"),
    ('C260300', "Fabrication d'équipements d'imagerie médicale, de précision, d'optique et d'horlogerie"),
    ('C2701', 'FABRICATION DE MACHINES ET MATÉRIELS ÉLECTROTECHNIQUES'),
    ('C270100', 'Fabrication de machines et matériels électrotechniques'),
    ('C2702', "FABRICATION D'APPAREILS DOMESTIQUES"),
    ('C270200', "Fabrication d'appareils domestiques"),
    ('C2703', "FABRICATION D'AUTRES MATÉRIELS ÉLECTRIQUES"),
    ('C270300', "Fabrication d'autres matériels électriques"),
    ('C2801', "FABRICATION DE MACHINES D'USAGE GÉNÉRAL"),
    ('C280100', "Fabrication de machines d'usage général"),
    ('C2802', "FABRICATION DE MACHINES D'USAGE SPÉCIFIQUE"),
    ('C280200', "Fabrication de machines d'usage spécifique"),
    ('C2900', 'CONSTRUCTION DE VÉHICULES AUTOMOBILES'),
    ('C290000', 'Construction de véhicules automobiles'),
    ('C3001', 'CONSTRUCTION NAVALE, AÉRONAUTIQUE ET FERROVIAIRE'),
    ('C300101', 'Construction navale'),
    ('C300102', 'Construction aéronautique'),
    ('C300103', 'Construction ferroviaire'),
    ('C300104', 'Construction de véhicules militaires de combat'),
    ('C3002', "FABRICATION D'AUTRES ÉQUIPEMENTS DE TRANSPORT"),
    ('C300200', "Fabrication d'autres équipements de transport"),
    ('C3100', 'FABRICATION DE MEUBLES ET MATELAS'),
    ('C310001', 'Fabrication de matelas et sommiers'),
    ('C310002', 'Fabrication de meubles'),
    ('C3200', 'AUTRES INDUSTRIES'),
    ('C320001', 'Fabrication de bijoux'),
    ('C320002', "Fabrication d'instruments de musique"),
    ('C320003', 'Activités manufacturières n.c.a'),
    ('C3301', "RÉPARATION DE MACHINES ET D'ÉQUIPEMENTS PROFESSIONNELS"),
    ('C330100', "Réparation de machines et d'équipements professionnels"),
    ('C3302', "INSTALLATION DE MACHINES ET D'ÉQUIPEMENTS PROFESSIONNELS"),
    ('C330200', "Installation de machines et d'équipements professionnels"),
    ('D3501', "PRODUCTION, TRANSPORT ET DISTRIBUTION D'ÉLECTRICITÉ"),
    ('D350100', "Production, transport et distribution d'électricité"),
    ('D3502', 'PRODUCTION ET DISTRIBUTION DE COMBUSTIBLES GAZEUX ET DE GLACE'),
    ('D350200', 'Production et distribution de combustibles gazeux et de glace'),
    ('E3600', "CAPTAGE, TRAITEMENT ET DISTRIBUTION D'EAU"),
    ('E360000', "Captage, traitement et distribution d'eau"),
    ('E3700', 'COLLECTE ET TRAITEMENT DES EAUX USÉES'),
    ('E370000', 'Collecte et traitement des eaux usées'),
    ('E3800', 'COLLECTE, TRAITEMENT ET ÉLIMINATION DES DÉCHETS ; RÉCUPÉRATION'),
    ('E380001', 'Collecte, traitement et élimination des déchets'),
    ('E380002', 'Récupération'),
    ('E3900', 'DÉPOLLUTION ET GESTION DES DÉCHETS'),
    ('E390000', 'Dépollution et gestion des déchets'),
    ('F4101', 'PROMOTION IMMOBILIÈRE'),
    ('F410100', 'Promotion immobilière'),
    ('F4102', 'CONSTRUCTION DE BÂTIMENTS COMPLETS'),
    ('F410200', 'Construction de bâtiments complets'),
    ('F4200', 'GÉNIE CIVIL'),
    ('F420001', 'Construction de routes et de voies ferrées'),
    ('F420002', 'Construction de réseaux et de lignes'),
    ('F420003', "Construction d'autres ouvrages de génie civil"),
    ('F4300', 'ACTIVITÉS SPÉCIALISÉES DE CONSTRUCTION'),
    ('F430001', 'Démolition et préparation des sites'),
    ('F430002', "Travaux d'installation"),
    ('F430003', 'Travaux de finition'),
    ('F430004', 'Autres travaux spécialisés de construction'),
    ('G4501', 'COMMERCE DE VÉHICULES AUTOMOBILES'),
    ('G450100', 'Commerce de véhicules automobiles'),
    ('G4502', 'ENTRETIEN ET RÉPARATION DE VÉHICULES AUTOMOBILES'),
    ('G450200', 'Entretien et réparation de véhicules automobiles'),
    ('G4503', "COMMERCE DE PIÈCES DÉTACHÉES ET D'ACCESSOIRES AUTOMOBILES"),
    ('G450300', "Commerce de pièces détachées et d'accessoires automobiles"),
    ('G4504', 'COMMERCE ET RÉPARATION DE MOTOCYCLES'),
    ('G450400', 'Commerce et réparation de motocycles'),
    ('G4601', 'ACTIVITÉS DES INTERMÉDIAIRES DU COMMERCE DE GROS'),
    ('G460100', 'Activités des Intermédiaires du commerce de gros'),
    ('G4602', "COMMERCE DE GROS DE PRODUITS AGRICOLES BRUTS, D'ANIMAUX VIVANTS, PRODUITS ALIMENTAIRES, BOISSONS ET TABAC"),
    ('G460201', "Commerce de gros de produits agricoles bruts et d'aliments pour animaux"),
    ('G460202', "Commerce de gros d'animaux vivants, de peaux et cuirs"),
    ('G460203', 'Commerce de gros de produits alimentaires, boissons et tabacs manufacturés'),
    ('G4603', 'COMMERCE DE GROS DE BIENS DE CONSOMMATION NON ALIMENTAIRES'),
    ('G460301', 'Commerce de gros de textiles, habillement et chaussures'),
    ('G460302', 'Commerce de gros de produits pharmaceutiques et médicaux'),
    ('G460303', 'Commerce de gros de biens de consommation non alimentaires divers'),
    ('G4604', 'COMMERCE DE GROS DE PRODUITS INTERMÉDIAIRES NON AGRICOLES'),
    ('G460401', 'Commerce de gros de carburants et combustibles'),
    ('G460402', 'Commerce de gros de bois'),
    ('G460403', 'Commerce de gros de matériaux de construction, quincaillerie et fournitures pour plomberie'),
    ('G460404', "Commerce de gros d'autres produits intermédiaires non agricoles"),
    ('G4605', "COMMERCE DE GROS DE MACHINES, D'ÉQUIPEMENTS ET FOURNITURES"),
    ('G460501', "Commerce de gros de machines, d'équipements et fournitures"),
    ('G460502', "Commerce de gros d'autres équipements industriels et fournitures diverses"),
    ('G4606', 'COMMERCE DE GROS NON SPÉCIALISÉ'),
    ('G460600', 'Commerce de gros non spécialisé'),
    ('G4701', 'COMMERCE DE DÉTAIL EN MAGASIN NON SPÉCIALISÉ'),
    ('G470100', 'Commerce de détail en magasin non spécialisé'),
    ('G4702', 'COMMERCE DE DÉTAIL EN MAGASIN SPÉCIALISÉ'),
    ('G470201', 'Commerce de détail en magasin spécialisé de produits alimentaires, boissons et tabacs manufacturés'),
    ('G470202', 'Commerce de détail en magasin spécialisé de produits pharmaceutiques et médicaux, de parfumerie et de produits de beauté'),
    ('G470203', 'Commerce de détail en magasin spécialisé de textiles, habillement, chaussures et articles en cuir'),
    ('G470204', "Commerce de détail en magasin spécialisé d'articles et appareils d'équipement domestique"),
    ('G470205', 'Commerce de détail en magasin spécialisé de quincaillerie, peintures, verre, tapis et revêtement de sols et murs'),
    ('G470206', 'Commerce de détail en magasin spécialisé de livres, journaux et articles de sport et de loisirs'),
    ('G470207', "Commerce de détail en magasin spécialisé d'équipements informatiques et de matériels de télécommunication, audio ou vidéo"),
    ('G470208', 'Commerce de détail en magasin spécialisé de carburants automobiles'),
    ('G470209', "Commerce de détail en magasin spécialisé d'autres produits n.c.a."),
    ('G4703', 'COMMERCE DE DÉTAIL HORS MAGASIN'),
    ('G470301', 'Commerce de détail sur éventaires et marchés de viandes et poissons'),
    ('G470302', 'Commerce de détail sur éventaires et marchés de fruits et légumes frais'),
    ('G470303', "Commerce de détail sur éventaires et marchés de céréales, tubercules et d'autres produits alimentaires, boissons et tabacs manufacturés"),
    ('G470304', 'Commerce de détail sur éventaires et marchés de textiles, habillement, chaussures et articles en cuir'),
    ('G470305', "Commerce de détail sur éventaires et marchés d'articles non alimentaires divers"),
    ('G470306', 'Autres commerces de détail hors magasin'),
    ('H4901', 'TRANSPORTS FERROVIAIRES'),
    ('H490100', 'Transports ferroviaires'),
    ('H4902', 'TRANSPORTS ROUTIERS'),
    ('H490201', 'Transports routiers de passagers'),
    ('H490202', 'Transports routiers de marchandises'),
    ('H4903', 'TRANSPORTS PAR CONDUITES'),
    ('H490300', 'Transports par conduites'),
    ('H5001', 'TRANSPORTS MARITIMES ET CÔTIERS'),
    ('H500100', 'Transports maritimes et côtiers'),
    ('H5002', 'TRANSPORTS FLUVIAUX'),
    ('H500200', 'Transports fluviaux'),
    ('H5100', 'TRANSPORTS AÉRIENS'),
    ('H510001', 'Transports aériens de passagers'),
    ('H510002', 'Transports aériens de fret et transports spatiaux'),
    ('H5201', 'ENTREPOSAGE'),
    ('H520100', 'Entreposage'),
    ('H5202', 'ACTIVITÉS AUXILIAIRES DES TRANSPORTS'),
    ('H520201', 'Manutention'),
    ('H520202', "Exploitation d'infrastructures de transport"),
    ('H520203', 'Organisation du transport de fret'),
    ('H5300', 'ACTIVITÉS DE POSTE ET DE COURRIER'),
    ('H530001', 'Activités de service postal universel'),
    ('H530002', 'Autres activités de courrier et de distribution'),
    ('I5500', 'HÉBERGEMENT'),
    ('I550000', 'Hébergement'),
    ('I5601', 'RESTAURATION'),
    ('I560100', 'Restauration'),
    ('I5602', 'ACTIVITÉS DES DÉBITS DE BOISSONS'),
    ('I560200', 'Activités des débits de boissons'),
    ('J5801', "ÉDITION DE LIVRES ET PÉRIODIQUES ET AUTRES ACTIVITÉS D'ÉDITION"),
    ('J580100', 'Édition de livres et périodiques'),
    ('J5802', 'ÉDITION DE LOGICIELS'),
    ('J580200', 'Édition de logiciels'),
    ('J5901', 'PRODUCTION VIDÉO : CINÉMA ET TÉLÉVISION'),
    ('J590100', 'Production vidéo : cinéma et télévision'),
    ('J5902', 'PRODUCTION AUDIO ET ÉDITION MUSICALE'),
    ('J590200', 'Production audio et édition musicale'),
    ('J6000', 'PROGRAMMATION TÉLÉVISUELLE ; RADIODIFFUSION'),
    ('J600001', 'Édition et diffusion de programmes radio'),
    ('J600002', 'Programmation télévisuelle ; Télédiffusion'),
    ('J6100', 'TÉLÉCOMMUNICATIONS'),
    ('J610000', 'Télécommunications'),
    ('J6200', 'ACTIVITÉS INFORMATIQUES : CONSEIL, PROGRAMMATION'),
    ('J620001', 'Programmation informatique'),
    ('J620002', 'Conseil et autres activités informatiques'),
    ('J6300', "ACTIVITÉS DE FOURNITURE D'INFORMATION"),
    ('J630001', 'Traitement de données, hébergement et activités connexes ; Création de portails Internet'),
    ('J630002', "Autres activités liées à l'information"),
    ('K6401', 'INTERMÉDIATION MONÉTAIRE'),
    ('K640101', 'Activités de banque centrale'),
    ('K640102', 'Autres intermédiations monétaires (Banques commerciales)'),
    ('K6402', 'ACTIVITÉS DES FONDS DE PLACEMENTS, HOLDINGS ET SIMILAIRES'),
    ('K640200', 'Activités des fonds de placements, holdings et similaires'),
    ('K6403', 'ACTIVITÉS DE CRÉDITS ET AUTRES INTERMÉDIATIONS NON MONÉTAIRES'),
    ('K640301', 'Activités de micro finance'),
    ('K640302', 'Autres activités de crédits et autres intermédiations non monétaires'),
    ('K6500', 'ASSURANCE'),
    ('K650001', 'Assurance vie et caisses de retraite'),
    ('K650002', 'Assurance dommage et réassurance'),
    ('K6600', "ACTIVITÉS D'AUXILIAIRES FINANCIERS ET D'ASSURANCE"),
    ('K660001', 'Gestion de Fonds pour tiers'),
    ('K660002', "Activités de transfert de fonds et d'auxiliaires financiers"),
    ('K660003', "Activités d'auxiliaires d'assurance"),
    ('L6801', 'LOCATION IMMOBILIÈRE ET ACTIVITÉS SUR BIENS PROPRES'),
    ('L680100', 'Location immobilière et activités sur biens propres'),
    ('L6802', 'ACTIVITÉS DES AGENCES IMMOBILIÈRES'),
    ('L680200', 'Activités des agences immobilières'),
    ('M6901', 'ACTIVITÉS JURIDIQUES'),
    ('M690100', 'Activités juridiques'),
    ('M6902', 'ACTIVITÉS COMPTABLES'),
    ('M690200', 'Activités comptables'),
    ('M7000', 'ACTIVITÉS DES SIÈGES SOCIAUX ; CONSEIL EN GESTION'),
    ('M700001', 'Activités des sièges sociaux'),
    ('M700002', 'Conseil de gestion'),
    ('M7100', "ACTIVITÉS D'ARCHITECTURE, D'INGÉNIERIE ET TECHNIQUES"),
    ('M710001', "Activités d'architecture et d'ingénierie"),
    ('M710002', 'Activités de contrôle et analyses techniques'),
    ('M7201', 'RECHERCHE-DÉVELOPPEMENT EN SCIENCES PHYSIQUES ET NATURELLES'),
    ('M720100', 'Recherche-développement en sciences physiques et naturelles'),
    ('M7202', 'RECHERCHE-DÉVELOPPEMENT EN SCIENCES HUMAINES ET SOCIALES'),
    ('M720200', 'Recherche-développement en sciences humaines et sociales'),
    ('M7300', 'PUBLICITÉ ET ÉTUDES DE MARCHÉS'),
    ('M730001', 'Publicité'),
    ('M730002', 'Études de marché et sondages'),
    ('M7400', 'AUTRES ACTIVITÉS SPÉCIALISÉES SCIENTIFIQUES ET TECHNIQUES'),
    ('M740001', 'Activités spécialisées de design'),
    ('M740002', 'Activités photographiques'),
    ('M740003', 'Autres activités spécialisées, scientifiques et techniques n.c.a.'),
    ('M7500', 'ACTIVITÉS VÉTÉRINAIRES'),
    ('M750000', 'Activités vétérinaires'),
    ('N7700', 'LOCATION ET LOCATION-BAIL'),
    ('N770001', 'Location de véhicules automobiles'),
    ('N770002', "Location de machines et d'équipements n.c.a."),
    ('N770003', "Location d'articles personnels et domestiques n.c.a."),
    ('N770004', 'Gestion des droits de propriété industrielle'),
    ('N7800', 'ACTIVITÉS LIÉES AUX RESSOURCES HUMAINES'),
    ('N780000', 'Activités liées aux ressources humaines'),
    ('N7900', 'ACTIVITÉS DES AGENCES DE RÉSERVATION ET VOYAGISTES'),
    ('N790000', 'Activités des agences de réservation et voyagistes'),
    ('N8000', 'ENQUÊTES ET SÉCURITÉ'),
    ('N800000', 'Enquêtes et sécurité'),
    ('N8100', 'SOUTIEN AUX BÂTIMENTS ; AMÉNAGEMENT PAYSAGER'),
    ('N810001', 'Activités combinées de soutien aux bâtiments'),
    ('N810002', 'Activités de nettoyage'),
    ('N810003', 'Aménagement paysager'),
    ('N8200', 'ACTIVITÉS DE SOUTIEN AUX ENTREPRISES ; ACTIVITÉS DE BUREAU'),
    ('N820001', "Activités de bureau, routage et centres d'appels"),
    ('N820002', 'Organisation de foires, salons et congrès'),
    ('N820003', 'Activités de soutien aux entreprises n.c.a.'),
    ('O8401', "ACTIVITÉS D'ADMINISTRATION GÉNÉRALE, ÉCONOMIQUE ET SOCIALE"),
    ('O840100', "Activités d'administration générale, économique et sociale"),
    ('O8402', 'ACTIVITÉS DE PRÉROGATIVE PUBLIQUE'),
    ('O840200', 'Activités de prérogative publique'),
    ('O8403', 'ACTIVITÉS DE SÉCURITÉ SOCIALE OBLIGATOIRE'),
    ('O840300', 'Activités de sécurité sociale obligatoire'),
    ('P8501', 'ENSEIGNEMENT PRÉ-PRIMAIRE ET PRIMAIRE'),
    ('P850100', 'Enseignement pré-primaire et primaire'),
    ('P8502', 'ENSEIGNEMENT SECONDAIRE'),
    ('P850201', 'Enseignement secondaire général'),
    ('P850202', 'Enseignement secondaire technique ou professionnel'),
    ('P8503', 'ENSEIGNEMENT SUPÉRIEUR ET POST-SECONDAIRE NON SUPÉRIEUR'),
    ('P850301', 'Enseignement supérieur'),
    ('P850302', 'Enseignement post-secondaire non supérieur'),
    ('P8504', "AUTRES ACTIVITÉS D'ENSEIGNEMENT"),
    ('P850400', "Autres activités d'enseignement"),
    ('Q8601', 'ACTIVITÉS HOSPITALIÈRES'),
    ('Q860100', 'Activités hospitalières'),
    ('Q8602', 'ACTIVITÉ DES MÉDECINS ET DES DENTISTES'),
    ('Q860200', 'Activité des médecins et des dentistes'),
    ('Q8603', 'ACTIVITÉS PARAMÉDICALES ET DE SOUTIEN'),
    ('Q860301', 'Activités des tradipraticiens'),
    ('Q860302', 'Autres activités pour la santé humaine'),
    ('Q8700', "ACTIVITÉS D'HÉBERGEMENT MÉDICO-SOCIAL ET SOCIAL"),
    ('Q870000', "Activités d'hébergement médico-social et social"),
    ('Q8800', 'ACTION SOCIALE SANS HÉBERGEMENT'),
    ('Q880000', 'Action sociale sans hébergement'),
    ('R9000', 'ACTIVITÉS CRÉATIVES, ARTISTIQUES ET DE SPECTACLE'),
    ('R900000', 'Activités créatives, artistiques et de spectacle'),
    ('R9100', 'CONSERVATION ET VALORISATION DU PATRIMOINE'),
    ('R910000', 'Conservation et valorisation du patrimoine'),
    ('R9200', "ORGANISATION DE JEUX DE HASARD ET D'ARGENT"),
    ('R920000', "Organisation de jeux de hasard et d'argent"),
    ('R9301', 'ACTIVITÉS LIÉES AU SPORT'),
    ('R930100', 'Activités liées au sport'),
    ('R9302', 'ACTIVITÉS RÉCRÉATIVES ET DE LOISIRS'),
    ('R930200', 'Activités récréatives et de loisirs'),
    ('S9401', 'ACTIVITÉS DES ORGANISATIONS ÉCONOMIQUES, PATRONALES ET PROFESSIONNELLES'),
    ('S940100', 'Activités des organisations économiques, patronales et professionnelles'),
    ('S9402', 'ACTIVITÉS DES SYNDICATS DES TRAVAILLEURS'),
    ('S940200', 'Activités des syndicats des travailleurs'),
    ('S9403', 'ACTIVITÉS DES AUTRES ORGANISATIONS ASSOCIATIVES'),
    ('S940301', 'Activités des organisations religieuses'),
    ('S940302', 'Activités des organisations politiques'),
    ('S940303', 'Activités des autres organisations associatives'),
    ('S9501', "RÉPARATION D'ORDINATEURS ET D'ÉQUIPEMENTS DE COMMUNICATION"),
    ('S950101', "Réparation d'ordinateurs et d'équipements périphériques"),
    ('S950102', "Réparation d'équipements de communication"),
    ('S9502', 'RÉPARATION DE BIENS PERSONNELS ET DOMESTIQUES'),
    ('S950200', 'Réparation de biens personnels et domestiques'),
    ('S9600', "FOURNITURE D'AUTRES SERVICES PERSONNELS"),
    ('S960001', 'Lavage et nettoyage de textiles'),
    ('S960002', 'Coiffure et soins de beauté'),
    ('S960003', 'Services funéraires'),
    ('S960004', 'Autres services personnels n.c.a'),
    ('T9700', "ACTIVITÉS DES MÉNAGES EN TANT QU'EMPLOYEURS DE PERSONNEL DOMESTIQUE"),
    ('T970000', "Activités des ménages en tant qu'employeurs de personnel domestique"),
    ('T9800', 'ACTIVITÉS INDIFFÉRENCIÉES AUTOPRODUITES DES MÉNAGES'),
    ('T980001', 'Activités indifférenciées des ménages en tant que producteurs de biens pour usage propre'),
    ('T980002', 'Activités indifférenciées des ménages en tant que producteurs de services pour usage propre'),
    ('U9900', 'ACTIVITÉS DES ORGANISATIONS EXTRATERRITORIALES'),
    ('U990000', 'Activités des organisations extraterritoriales'),
]

TYPE_CONTROLE_CHOICES = [
    "Entité sous contrôle public",
    "Entité sous contrôle privé national",
    "Entité sous contrôle privé étranger",
]

# ----------------------------------------------------------------------------
# GARDE : page de garde proprement dite. Tous ses champs d'identite sont des
# formules pointant vers Sommaire (donc en lecture seule ici, voir SOMMAIRE_
# CHAMPS ci-dessus) ; les seuls champs propres a GARDE sont la liste des
# "Documents déposés" (avec marqueur de dépôt) et le bloc "Réservé à la
# Direction Générale des Impôts" (date de dépôt, agent, signature, nombre de
# pages/exemplaires) -> note_texte (sheet="GARDE").
GARDE_DOCUMENTS = [
    ("fiche_identification", "Fiche d'identification et renseignements divers"),
    ("bilan", "Bilan"),
    ("compte_resultat", "Compte de résultat"),
    ("tft", "Tableau des flux de trésorerie"),
    ("notes_annexes", "Notes annexes"),
    ("etat_dgi_ins", "Etats supplémentaires DGI"),
]

# Champs propres a FICHE R1 (personne a contacter, expert-comptable,
# commissaire aux comptes, signataire, domiciliations bancaires) : ne
# proviennent pas de Sommaire, donc directement en note_texte (sheet=
# "FICHE R1"), sans repli sur GARDE.
# La DGI attend la personne a contacter et l'expert-comptable eclates en
# sous-zones (codes ZO1..ZO5 et ZP1..ZP4 de la FICHE R1). Les deux zones
# libres d'origine sont conservees : elles restent lisibles a l'ecran et
# servent de repli a l'export pour les dossiers deja saisis.
FICHE_R1_CHAMPS = [
    ("contact_nom", "Personne à contacter — nom"),
    ("contact_adresse", "Personne à contacter — adresse"),
    ("contact_telephone", "Personne à contacter — téléphone"),
    ("contact_email", "Personne à contacter — e-mail"),
    ("contact_qualite", "Personne à contacter — qualité"),
    ("expert_comptable", "Expert-comptable — nom"),
    ("expert_adresse", "Expert-comptable — adresse"),
    ("expert_telephone", "Expert-comptable — téléphone"),
    ("expert_email", "Expert-comptable — e-mail"),
    ("commissaire_comptes", "Commissaire aux comptes (attestation du visa / mission)"),
    ("capacite_production", "% de capacité de production utile"),
    ("approuves_par", "États financiers approuvés par (organe)"),
    ("signataire_nom", "Nom du signataire des états financiers"),
    ("signataire_qualite", "Qualité du signataire"),
    ("signataire_date", "Date de signature"),
]

# Les trois tableaux de saisie des fiches R2 et R3 s'ouvrent sur une seule
# ligne et s'etendent au bouton "+ Ajouter une ligne". La ligne "Divers" de la
# FICHE R2 n'est pas numerotee : elle est rangee a part (activite_divers_*) et
# reste donc toujours la derniere, quel que soit le nombre d'activites ajoutees.
FICHE_R2_ACTIVITES_ROWS = 1
FICHE_R3_DIRIGEANTS_ROWS = 1
FICHE_R3_ADMIN_ROWS = 1

# Feuille "COMMENTAIRE" du classeur Excel : un encadre de saisie libre (2000
# caracteres max) par note (ou par sous-rubrique pour les notes 5, 12, 16B et
# 16B BIS qui comportent plusieurs zones). Reutilise le mecanisme generique
# note_texte (table note_texte, sheet=cle de note, champ=cle ci-dessous)
# deja en place pour NOTES_TEXTE_DEFS — aucune nouvelle table necessaire.
# Format : (note_key, libelle_du_groupe_ou_None, [(champ, libelle_zone), ...])
COMMENTAIRE_DEFS = [
    ("NOTE 1", None, [("commentaire_0", "Dettes garanties par des sûretés réelles")]),
    ("NOTE 3A", None, [("commentaire_0", "Immobilisations (brutes)")]),
    ("NOTE 3B", None, [("commentaire_0", "Biens pris en location-acquisition")]),
    ("NOTE 3C", None, [("commentaire_0", "Immobilisations (amortissements)")]),
    ("NOTE 3C BIS", None, [("commentaire_0", "Immobilisations (dépréciations)")]),
    ("NOTE 3D", None, [("commentaire_0", "Immobilisations (plus-values et moins-values de cession)")]),
    ("NOTE 4", None, [("commentaire_0", "Immobilisations financières")]),
    ("NOTE 5", "Actif circulant et dettes circulantes HAO", [
        ("commentaire_0", "Actif circulant HAO"),
        ("commentaire_1", "Dettes circulantes HAO"),
    ]),
    ("NOTE 6", None, [("commentaire_0", "Stocks et en cours")]),
    ("NOTE 7", None, [("commentaire_0", "Clients")]),
    ("NOTE 8", None, [("commentaire_0", "Autres créances")]),
    ("NOTE 9", None, [("commentaire_0", "Titres de placement")]),
    ("NOTE 10", None, [("commentaire_0", "Valeurs à encaisser")]),
    ("NOTE 11", None, [("commentaire_0", "Disponibilités")]),
    ("NOTE 12", "Ecarts de conversion et transferts de charges", [
        ("commentaire_0", "Ecarts de conversion"),
        ("commentaire_1", "Transferts de charges"),
    ]),
    ("NOTE 13", None, [("commentaire_0", "Capital")]),
    ("NOTE 14", None, [("commentaire_0", "Primes et réserves")]),
    ("NOTE 15A", None, [("commentaire_0", "Total subventions d'investissement et provisions réglementées")]),
    ("NOTE 15B", None, [("commentaire_0", "Autres fonds propres")]),
    ("NOTE 16A", None, [("commentaire_0", "Dettes financières et ressources assimilées")]),
    ("NOTE 16B", "Engagements de retraite et avantages assimilés : partie 1", [
        ("commentaire_0", "Hypothèses actuarielles"),
        ("commentaire_1", "Variation de la valeur de l'engagement de retraite au cours de l'exercice"),
        ("commentaire_2", "Analyse de sensibilité des hypothèses actuarielles"),
    ]),
    ("NOTE 16B BIS", "Engagements de retraite et avantages assimilés : partie 2", [
        ("commentaire_0", "Actif/passif net comptabilisé au titre des régimes financés"),
        ("commentaire_1", "Valeur actuelle des actifs du régime"),
    ]),
    ("NOTE 16C", None, [("commentaire_0", "Actifs et passifs éventuels")]),
    ("NOTE 17", None, [("commentaire_0", "Fournisseurs d'exploitation")]),
    ("NOTE 18", None, [("commentaire_0", "Dettes fiscales et sociales")]),
    ("NOTE 19", None, [("commentaire_0", "Autres dettes et provisions pour risques à court terme")]),
    ("NOTE 20", None, [("commentaire_0", "Banques, crédit d'escompte et de trésorerie")]),
    ("NOTE 21", None, [("commentaire_0", "Chiffre d'affaires et autres produits")]),
    ("NOTE 22", None, [("commentaire_0", "Achats")]),
    ("NOTE 23", None, [("commentaire_0", "Transports")]),
    ("NOTE 24", None, [("commentaire_0", "Services extérieurs")]),
    ("NOTE 25", None, [("commentaire_0", "Impôts et taxes")]),
    ("NOTE 26", None, [("commentaire_0", "Autres charges")]),
    ("NOTE 27A", None, [("commentaire_0", "Charges de personnel")]),
    ("NOTE 27B", None, [("commentaire_0", "Effectifs, masse salariale et personnel extérieur")]),
    ("NOTE 28", None, [("commentaire_0", "Dotations et charges pour provisions et dépréciations")]),
    ("NOTE 29", None, [("commentaire_0", "Charges et revenus financiers")]),
    ("NOTE 30", None, [("commentaire_0", "Autres charges et produits HAO")]),
    ("SUPPL6", None, [("commentaire_0", "Détail des avantages en nature et en espèces alloués au personnel")]),
]


# ============================================================ DGI-INS =====
# Module complementaire propre a la Cote d'Ivoire (etats destines a la DGI/
# INS, distincts des notes annexes OHADA). Feuilles du classeur source :
# "GARDE (DGI-INS)" (page de garde), "NOTES DGI - INS" (fiche recapitulative
# auto-calculee), "COMP-CHARGES", "COMP-TVA", "COMP-TVA (2)", "SUPPL1" a
# "SUPPL7". Les sheets "BIC"/"BNC"/"BA"/"301"/"302" cites dans la fiche
# recapitulative ne correspondent a aucun onglet reel du classeur (etats
# distincts, hors perimetre de ce fichier) et ne sont donc pas implementes.
#
# Comme NOTE 1/13/31, ces feuilles sont entierement (ou presque) a saisie
# manuelle dans le classeur d'origine : seules les lignes TOTAL portent une
# formule SUM. On reutilise donc le mecanisme generique note3_manuel
# (formulaire note3_sheet=<nom de la feuille>, champs cell_<coord>).

def _manual_num(raw, coord):
    val = raw.get(coord)
    if val in (None, ""):
        return 0.0
    try:
        return float(val)
    except (TypeError, ValueError):
        return 0.0


COMP_TVA_COLS = [("G", "Exercice N"), ("H", "Exercice N-1")]
COMP_TVA_LINES = [
    (10, "T.V.A. facturée sur ventes de la période", "manual"),
    (11, "T.V.A. facturée sur prestations de services de la période", "manual"),
    (12, "T.V.A. facturée sur travaux de la période", "manual"),
    (13, "T.V.A. facturée sur production livrée à soi-même de la période", "manual"),
    (14, "T.V.A. sur factures à établir de la période", "manual"),
    (15, "T.V.A. facturée de la période", "total"),
    (16, "T.V.A. exigible de la période", "manual"),
    (17, "T.V.A. récupérable sur immobilisations de la période", "manual"),
    (18, "T.V.A. récupérable sur achats de la période", "manual"),
    (19, "T.V.A. récupérable sur transport de la période", "manual"),
    (20, "T.V.A. récupérable sur services extérieurs et autres charges de la période", "manual"),
    (21, "T.V.A. récupérable sur factures non parvenues de la période", "manual"),
    (22, "T.V.A. transférée par d'autres entités de la période", "manual"),
    (23, "T.V.A. Récupérable de la période", "total"),
    (24, "T.V.A. Récupérée de la période", "manual"),
    (25, "Prorata de déduction", "manual"),
    (26, "État, T.V.A. due", "manual"),
    (27, "État, crédit de T.V.A. à reporter", "manual"),
    (28, "T.V.A. Due ou crédit de T.V.A.", "total"),
]
COMP_TVA_TOTAL_RANGES = {15: (10, 14), 23: (17, 22), 28: (26, 27)}

COMP_TVA2_COLS = COMP_TVA_COLS
COMP_TVA2_LINES = [
    (10, "T.V.A. supportée non déductible sur les immobilisations", "manual"),
    (11, "T.V.A. supportée non déductible sur les achats de biens et de services", "manual"),
    (12, "Total T.V.A. supportée non déductible de la période", "total"),
]
COMP_TVA2_TOTAL_RANGES = {12: (10, 11)}


def _compute_simple_manual_sheet(manual, sheet, lines, cols, total_ranges):
    raw = (manual or {}).get(sheet, {})
    rows = []
    has_data = False
    for row, label, kind in lines:
        vals = {}
        for col, _lbl in cols:
            coord = "%s%d" % (col, row)
            if kind == "total":
                lo, hi = total_ranges[row]
                vals[col] = sum(_manual_num(raw, "%s%d" % (col, r)) for r in range(lo, hi + 1))
            else:
                v = raw.get(coord, "")
                if v not in (None, ""):
                    has_data = True
                vals[col] = v
        rows.append({"row": row, "label": label, "kind": kind, "vals": vals})
    return {"rows": rows, "cols": cols, "has_data": has_data}


def compute_comp_tva(manual):
    return _compute_simple_manual_sheet(manual, "COMP-TVA", COMP_TVA_LINES, COMP_TVA_COLS, COMP_TVA_TOTAL_RANGES)


def compute_comp_tva2(manual):
    return _compute_simple_manual_sheet(manual, "COMP-TVA (2)", COMP_TVA2_LINES, COMP_TVA2_COLS, COMP_TVA2_TOTAL_RANGES)


# SUPPL3 — COMPLEMENT INFORMATIONS ENTITES INDIVIDUELLES (entrepreneurs
# individuels) : 4 lignes, une seule colonne valeur (I, fusionnee I:J), aucun
# total dans le classeur source.
SUPPL3_COLS = [("I", "Valeur (F CFA)")]
SUPPL3_LINES = [
    (9, "Apports financiers au cours de l'exercice", "manual"),
    (10, "Prélèvements financiers au cours de l'exercice", "manual"),
    (11, "Avantages en nature valeur réelle", "manual"),
    (12, "Rémunérations conjoint exploitant", "manual"),
]


def compute_suppl3(manual):
    return _compute_simple_manual_sheet(manual, "SUPPL3", SUPPL3_LINES, SUPPL3_COLS, {})


# SUPPL1 — ELEMENTS STATISTIQUES UEMOA. Feuille la plus complexe du module
# DGI-INS : deux tableaux a lignes dynamiques juxtaposes (memes lignes 14 a
# 65 dans le classeur, mais ensembles de donnees independants), plus deux
# petits tableaux fixes complementaires en bas de page (COMPLEMENT NOTE 27B
# personnel UEMOA, COMPLEMENT NOTE 33 achats production UEMOA).
SUPPL1_ANNEXE_COLS = [
    ("D", "Montant autres États de l'UEMOA", True),
    ("F", "Montant autres États de la Région hors UEMOA", True),
]
SUPPL1_ANNEXE_DEFAULTS = {
    0: "Redevances pour brevets, concessions, licences, marques et droits similaires",
    1: "Redevances pour location de terrains agricoles",
    2: "Biens acquis d'occasion",
}

SUPPL1_PRODUIT_COLS = [
    ("K", "Qté vendue autres États UEMOA", True),
    ("L", "Valeur vendue autres États UEMOA", True),
    ("M", "Qté vendue autres États hors UEMOA", True),
    ("N", "Valeur vendue autres États hors UEMOA", True),
]


def compute_suppl1(manual, note_texte):
    raw = (manual or {}).get("SUPPL1", {})
    texte = (note_texte or {}).get("SUPPL1", {})

    annexe_rows, annexe_totals, annexe_n = _dyn_table(
        raw, texte, SUPPL1_ANNEXE_COLS, "_N_ANNEXE", "AX", "desig_ax", default_n=3)
    for r in annexe_rows:
        if not r["designation"]:
            r["designation"] = SUPPL1_ANNEXE_DEFAULTS.get(r["idx"], "")

    produit_rows, produit_totals, produit_n = _dyn_table(
        raw, texte, SUPPL1_PRODUIT_COLS, "_N_PRODUIT", "PR", "desig_pr", default_n=1)
    for r in produit_rows:
        r["unite"] = texte.get("unite_pr_%d" % r["idx"], "")
    nv_vals = {}
    for col, _label, _manual in SUPPL1_PRODUIT_COLS:
        v = raw.get("NV_PR_%s" % col, "")
        nv_vals[col] = v
        produit_totals[col] += ce._num(v)

    # COMPLEMENT NOTE 27B — personnel propre dans l'UEMOA (effectifs M/F,
    # masse salariale M/F), 4 categories + TOTAL + PERMANENTS/SAISONNIERS.
    n27b_lines = [
        (70, "Cadres supérieurs"),
        (71, "Techniciens supérieurs et cadres moyens"),
        (72, "Techniciens, agents de maîtrise et ouvriers qualifiés"),
        (73, "Employés, manœuvres, ouvriers et apprentis"),
    ]
    n27b_cols = [("B", "Effectifs M"), ("C", "Effectifs F"), ("D", "Masse salariale M"), ("F", "Masse salariale F")]
    n27b_rows = []
    n27b_totals = {c: 0.0 for c, _l in n27b_cols}
    for row, label in n27b_lines:
        vals = {}
        for col, _l in n27b_cols:
            v = raw.get("%s%d" % (col, row), "")
            vals[col] = v
            n27b_totals[col] += _manual_num(raw, "%s%d" % (col, row))
        n27b_rows.append({"row": row, "label": label, "vals": vals})
    n27b_permanents = {c: _manual_num(raw, "%s75" % c) for c, _l in n27b_cols}
    n27b_saisonniers = {c: n27b_totals[c] - n27b_permanents[c] for c, _l in n27b_cols}

    # COMPLEMENT NOTE 33 — achats destinés à la production dans l'UEMOA,
    # colonne unique M (Exercice N), totaux partiels (M71, M76).
    n33_lines = [
        (68, "Achats de marchandises dans l'UEMOA"),
        (69, "Achats de marchandises au groupe dans l'UEMOA"),
        (70, "Achats de marchandises"),
        (71, "Total achats de marchandises"),
        (72, "Achats de matières premières dans l'UEMOA"),
        (73, "Achats de matières premières au groupe dans l'UEMOA"),
        (74, "Achats de matières premières"),
        (75, "(report)"),
        (76, "Total achats de matières premières"),
    ]
    n33_rows = []
    for row, label in n33_lines:
        if row in (71, 76):
            lo = row - 3
            val = sum(_manual_num(raw, "M%d" % r) for r in range(lo, row))
            n33_rows.append({"row": row, "label": label, "kind": "total", "value": val})
        elif row == 75:
            continue
        else:
            n33_rows.append({"row": row, "label": label, "kind": "manual", "value": raw.get("M%d" % row, "")})

    return {
        "annexe_rows": annexe_rows, "annexe_cols": SUPPL1_ANNEXE_COLS, "annexe_totals": annexe_totals, "annexe_n": annexe_n,
        "produit_rows": produit_rows, "produit_cols": SUPPL1_PRODUIT_COLS, "produit_totals": produit_totals,
        "produit_n": produit_n, "produit_nv": nv_vals,
        "n27b_rows": n27b_rows, "n27b_cols": n27b_cols, "n27b_totals": n27b_totals,
        "n27b_permanents": n27b_permanents, "n27b_saisonniers": n27b_saisonniers,
        "n33_rows": n33_rows,
    }


# SUPPL6 — DETAIL DES AVANTAGES EN NATURE ET EN ESPECES ALLOUES AU PERSONNEL :
# 17 lignes a saisie manuelle (colonnes G=forfait/bareme, H=montant reel) +
# TOTAL (1) = SUM(9:25).
SUPPL6_COLS = [("G", "Forfait (Barème) F.CFA"), ("H", "Montant réel F.CFA")]
SUPPL6_LINES = [
    (9, "Loyers logement du personnel", "manual"),
    (10, "Frais d'hôtels & restaurant logement du personnel", "manual"),
    (11, "Frais de cantine", "manual"),
    (12, "Eau logement du personnel", "manual"),
    (13, "Electricité logement du personnel", "manual"),
    (14, "Télécommunication logement du personnel", "manual"),
    (15, "Frais de téléphone mobile", "manual"),
    (16, "Gardiennage logement du personnel", "manual"),
    (17, "Frais de transport en commun du personnel", "manual"),
    (18, "Voyages congés personnel", "manual"),
    (19, "Charge patronale assurance vie allouée au personnel", "manual"),
    (20, "Charge patronale retraite complémentaire", "manual"),
    (21, "Charge patronale autres caisses sociales étrangères", "manual"),
    (22, "Cotisation club golf et autres", "manual"),
    (23, "Frais de scolarité des enfants", "manual"),
    (24, "Dons au personnel", "manual"),
    (25, "Divers autres à préciser", "manual"),
    (26, "TOTAL (1)", "total"),
]
SUPPL6_TOTAL_RANGES = {26: (9, 25)}


def compute_suppl6(manual):
    return _compute_simple_manual_sheet(manual, "SUPPL6", SUPPL6_LINES, SUPPL6_COLS, SUPPL6_TOTAL_RANGES)


# SUPPL7 — CREANCES & DETTES ECHUES DE L'EXERCICE : 2 lignes (une par
# sous-tableau), colonnes H=Principal, I=Interets, sans formule (saisie
# manuelle pure dans le classeur source).
SUPPL7_COLS = [("H", "Principal"), ("I", "Intérêts")]
SUPPL7_LINES = [
    (9, "Créances échues de l'exercice", "manual"),
    (11, "Dettes échues de l'exercice", "manual"),
]


def compute_suppl7(manual):
    return _compute_simple_manual_sheet(manual, "SUPPL7", SUPPL7_LINES, SUPPL7_COLS, {})


# SUPPL5 — DETAIL DES FRAIS ACCESSOIRES SUR ACHATS : grille fixe 6 lignes x 7
# colonnes. 5 colonnes "rubriques" (D,F,H,J,L) + P (immobilisations) sont a
# saisie manuelle ; la colonne N (Total rubriques) est calculee par ligne
# (=SUM des 5 rubriques) et non par le mecanisme generique de total par
# plage de lignes. La ligne 15 (TOTAL) est calculee par colonne (somme des
# lignes 9-14, y compris colonne N).
SUPPL5_RUBRIQUE_COLS = ["D", "F", "H", "J", "L"]
SUPPL5_COLS = [
    ("D", "Achats de marchandises"),
    ("F", "Achats de matières premières et fournitures liées"),
    ("H", "Achats stockés de matières et fournitures consommables"),
    ("J", "Achats d'emballages"),
    ("L", "Autres achats"),
    ("N", "Total rubriques"),
    ("P", "Immobilisations"),
]
SUPPL5_LINES = [
    (9, "Droits de douane"),
    (10, "Frets et transports sur achats"),
    (11, "Assurances transport sur achats"),
    (12, "Commissions et courtages sur achats"),
    (13, "Rémunération du transitaire"),
    (14, "Autres frais accessoires d'achat"),
]


def compute_suppl5(manual):
    raw = (manual or {}).get("SUPPL5", {})
    cols_all = [c for c, _l in SUPPL5_COLS]
    rows = []
    for row, label in SUPPL5_LINES:
        vals = {}
        for col in SUPPL5_RUBRIQUE_COLS + ["P"]:
            vals[col] = raw.get("%s%d" % (col, row), "")
        vals["N"] = sum(_manual_num(raw, "%s%d" % (c, row)) for c in SUPPL5_RUBRIQUE_COLS)
        rows.append({"row": row, "label": label, "kind": "manual", "vals": vals, "computed_cols": ["N"]})
    total_vals = {}
    for col in cols_all:
        total_vals[col] = sum(_manual_num(raw, "%s%d" % (col, r)) if col != "N"
                               else sum(_manual_num(raw, "%s%d" % (c, r)) for c in SUPPL5_RUBRIQUE_COLS)
                               for r, _l in SUPPL5_LINES)
    rows.append({"row": 15, "label": "Total frais accessoires d'achats", "kind": "total", "vals": total_vals, "computed_cols": cols_all})
    return {"rows": rows, "cols": SUPPL5_COLS}


# SUPPL2 — REPARTITION DU RESULTAT FISCAL DES SOCIETES DE PERSONNES : tableau
# a lignes dynamiques (un associe par ligne). Reutilise _dyn_table pour les
# 3 colonnes numeriques (G/H/I) ; les champs texte (adresse, NCC, reference
# de note) sont stockes via note_texte avec des cles dediees (memes
# conventions que desig_prefix="desig" gere par _dyn_table pour le nom).
SUPPL2_COLS = [
    ("G", "Part résultats avant réintégration rémunération et part IMF", True),
    ("H", "Rémunération, avantages en nature et part IMF", True),
    ("I", "Total imposable au nom de chaque associé", True),
]


def compute_suppl2(manual, note_texte):
    raw = (manual or {}).get("SUPPL2", {})
    texte = (note_texte or {}).get("SUPPL2", {})
    rows, totals, n = _dyn_table(raw, texte, SUPPL2_COLS, "_N_DETAIL", "D", "desig", default_n=1)
    for r in rows:
        i = r["idx"]
        r["adresse"] = texte.get("adresse_%d" % i, "")
        r["ncc"] = texte.get("ncc_%d" % i, "")
        r["ref"] = texte.get("ref_%d" % i, "")
    return {"rows": rows, "n": n, "totals": totals, "cols": SUPPL2_COLS}


# SUPPL4 — TABLEAU DES AMORTISSEMENTS ET INVENTAIRE DES IMMOBILISATIONS :
# tableau a lignes dynamiques. Colonnes E/G/H/I/L a saisie manuelle (taux,
# valeur d'acquisition, amortissements anterieurs/exercice, prix de cession) ;
# A (numero de compte), B (designation) et F (date de mise en service) sont
# du texte libre (note_texte) ; J (total amortissements), K (valeur
# residuelle), M (plus-value) et N (moins-value) sont calcules par ligne,
# exactement comme dans le classeur source (J=H+I, K=G-J,
# M=SI(L>K,L-K,""), N=SI(L<K,K-L,"")).
SUPPL4_COLS = [
    ("E", "Taux amort. %", True),
    ("G", "Valeur d'acquisition", True),
    ("H", "Amortissements antérieurs", True),
    ("I", "Amortissements de l'exercice", True),
    ("L", "Prix de cession", True),
]


def compute_suppl4(manual, note_texte):
    raw = (manual or {}).get("SUPPL4", {})
    texte = (note_texte or {}).get("SUPPL4", {})
    rows, totals, n = _dyn_table(raw, texte, SUPPL4_COLS, "_N_DETAIL", "D", "desig", default_n=1)
    for col in ("J", "K", "M", "N"):
        totals[col] = 0.0
    for r in rows:
        i = r["idx"]
        r["compte"] = texte.get("compte_%d" % i, "")
        r["date_service"] = texte.get("date_%d" % i, "")
        g = ce._num(r["vals"].get("G"))
        h = ce._num(r["vals"].get("H"))
        i_amort = ce._num(r["vals"].get("I"))
        l = ce._num(r["vals"].get("L"))
        j = h + i_amort
        k = g - j
        m = (l - k) if l > k else ""
        n_ = (k - l) if (l not in (0, "", None) and l < k) else ""
        r["vals"]["J"] = j
        r["vals"]["K"] = k
        r["vals"]["M"] = m
        r["vals"]["N"] = n_
        totals["J"] += j
        totals["K"] += k
        totals["M"] += ce._num(m)
        totals["N"] += ce._num(n_)
    return {"rows": rows, "n": n, "totals": totals, "cols": SUPPL4_COLS}


# COMP-CHARGES — ETAT COMPLEMENTAIRE N°1 : DETAIL DES CHARGES (276 lignes).
# Feuille entierement calculee a partir de la balance (SUMIFS par plage de
# compte, sur le modele de NOTE 31) : aucune saisie manuelle. Chaque ligne de
# detail (kind="range") calcule Debit-Credit sur la plage [lo,hi) de comptes ;
# les lignes de sous-total (codes lettres RA-RN) sont kind="sum" (plage de
# lignes contigue), "summulti" (plusieurs plages de lignes, cas des sauts de
# page Excel) ou "ref" (simple report d'une autre ligne, cas des lignes de
# variation de stock qui dupliquent la ligne de detail correspondante). La
# ligne 275 (TOTAL DES CHARGES ORDINAIRES) est kind="sumrefs" (somme d'une
# liste explicite de lignes de sous-total) et la ligne 276 (ecart de
# verification) est kind="ecart" (SUMIFS global comptes 60000-70000 moins le
# total ligne 275 — doit etre nul si la note est complete). Extrait
# automatiquement des formules du classeur via openpyxl (cf. memoire projet).
COMP_CHARGES_LINES = [
    (11, 6011, 'Achats de marchandises dans la région', 'range', (60110, 60120)),
    (12, 6012, 'Achats de marchandises hors région', 'range', (60120, 60130)),
    (13, 6013, 'Achats de marchandises aux entités du groupe dans la région', 'range', (60130, 60140)),
    (14, 6014, 'Achats de marchandises aux entités du groupe hors région', 'range', (60140, 60150)),
    (15, 6015, 'Frais sur achats', 'range', (60150, 60160)),
    (16, 6019, 'Rabais, remises et ristournes obtenus (non ventilés)', 'range', (60190, 60200)),
    (17, 'RA', 'Achats de marchandises', 'sum', (11, 16)),
    (18, 6031, 'Variation des stocks de marchandises', 'range', (60310, 60320)),
    (19, 'RB', 'Variation de stocks', 'ref', 18),
    (20, 6021, 'Achats de matières premières et fournitures liées dans la région', 'range', (60210, 60220)),
    (21, 6022, 'Achats de matières premières et fournitures liées hors région', 'range', (60220, 60230)),
    (22, 6023, 'Achats de matières premières et fournitures liées aux entités du groupe dans la région', 'range', (60230, 60240)),
    (23, 6024, 'Achats de matières premières et fournitures liées aux entités du groupe hors région', 'range', (60240, 60250)),
    (24, 6025, 'Frais sur achats', 'range', (60250, 60260)),
    (25, 6029, 'Rabais, remises et ristournes obtenus (non ventilés)', 'range', (60290, 60300)),
    (26, 'RC', 'Achats de matières premières et fournitures liées', 'sum', (20, 25)),
    (27, 6032, 'Variation des stocks de matières premières et fournitures liées', 'range', (60320, 60330)),
    (28, 'RD', 'Variation de stocks de matières premières', 'ref', 27),
    (29, 6041, 'Matières consommables', 'range', (60410, 60420)),
    (30, 6042, 'Matières combustibles', 'range', (60420, 60430)),
    (31, 6043, "Produits d'entretien", 'range', (60430, 60440)),
    (32, 6044, "Fournitures d'atelier et d'usine", 'range', (60440, 60450)),
    (33, 6045, 'Frais sur achats', 'range', (60450, 60460)),
    (34, 6046, 'Fournitures de magasin', 'range', (60460, 60470)),
    (35, 6047, 'Fournitures de bureau', 'range', (60470, 60480)),
    (36, 6049, 'Rabais, remises et ristournes obtenus (non ventilés)', 'range', (60490, 60500)),
    (37, 6051, 'Fournitures non stockables-Eau', 'range', (60510, 60520)),
    (38, 6052, 'Fournitures non stockables-Electricité', 'range', (60520, 60530)),
    (39, 6053, 'Fournitures non stockables-Autres énergies', 'range', (60530, 60540)),
    (40, 6054, "Fournitures d'entretien non stockables", 'range', (60540, 60550)),
    (41, 6055, 'Fournitures de bureau non stockables', 'range', (60550, 60560)),
    (42, 6056, 'Achats de petit matériel et outillage', 'range', (60560, 60570)),
    (43, 6057, "Achats d'études et prestations de services", 'range', (60570, 60580)),
    (44, 6058, 'Achats de travaux, matériels et équipements', 'range', (60580, 60590)),
    (45, 6059, 'Rabais, remises et ristournes obtenus (non ventilés)', 'range', (60590, 60600)),
    (46, 6081, 'Emballages perdus', 'range', (60810, 60820)),
    (47, 6082, 'Emballages récupérables non identifiables', 'range', (60820, 60830)),
    (48, 6083, 'Emballages à usage mixte', 'range', (60830, 60840)),
    (49, 6085, 'Frais sur achats', 'range', (60850, 60860)),
    (50, 6089, 'Rabais, remises et ristournes obtenus (non ventilés)', 'range', (60890, 60900)),
    (51, 'RE', 'Autres achats', 'sum', (29, 50)),
    (52, 6033, "Variation des stocks d'autres approvisionnements", 'range', (60330, 60340)),
    (53, 'RF', "Variation de stocks d'autres approvisionnements", 'ref', 52),
    (54, 612, 'Transports sur ventes', 'range', (61200, 61300)),
    (55, 613, 'Transports pour le compte de tiers', 'range', (61300, 61400)),
    (56, 614, 'Transports du personnel', 'range', (61400, 61500)),
    (57, 616, 'Transports de plis', 'range', (61600, 61700)),
    (58, 6181, 'Voyages et déplacements', 'range', (61810, 61820)),
    (59, 6182, 'Transports entre établissements et chantiers', 'range', (61820, 61830)),
    (60, 6183, 'Transports administratifs', 'range', (61830, 61840)),
    (61, 619, 'Rabais, remises et ristournes obtenus (non ventilés)', 'range', (61900, 62000)),
    (62, 'RG', 'Transports', 'sum', (54, 60)),
    (63, 621, 'Sous-traitance générale', 'range', (62100, 62200)),
    (64, 6221, 'Location de terrains', 'range', (62210, 62220)),
    (65, 6222, 'Location de bâtiments', 'range', (62220, 62230)),
    (66, 6223, 'Location de matériels et outillages', 'range', (62230, 62240)),
    (67, 6224, 'Malis sur emballages', 'range', (62240, 62250)),
    (68, 6225, "Locations d'emballages", 'range', (62250, 62260)),
    (69, 6226, 'Fermages et loyers du foncier', 'range', (62260, 62270)),
    (70, 6228, 'Locations  et charges locatives diverses', 'range', (62280, 62290)),
    (71, 6232, 'Crédit-bail immobilier', 'range', (62320, 62330)),
    (72, 6233, 'Crédit-bail mobilier', 'range', (62330, 62340)),
    (73, 6234, 'Location-vente', 'range', (62340, 62350)),
    (85, 6238, 'Autres contrats de location-acquisition', 'range', (62380, 62390)),
    (86, 6241, 'Entretien et réparation des biens immobiliers', 'range', (62410, 62420)),
    (87, 6242, 'Entretien et réparation des biens mobiliers', 'range', (62420, 62430)),
    (88, 6243, 'Maintenance', 'range', (62430, 62440)),
    (89, 6244, 'Charges de démentellement et remise en état', 'range', (62440, 62450)),
    (90, 6248, 'Autre entretiens et réparation', 'range', (62480, 62490)),
    (91, 6251, 'Assurances multirisques ', 'range', (62510, 62520)),
    (92, 6252, 'Assurances matériels de transport', 'range', (62520, 62530)),
    (93, 6253, "Assurances risques d'exploitation", 'range', (62530, 62540)),
    (94, 6254, 'Assurances responsabilité du producteur', 'range', (62540, 62550)),
    (95, 6255, 'Assurances insolvabilité clients', 'range', (62550, 62560)),
    (96, 6257, 'Assurances transport sur ventes', 'range', (62570, 62580)),
    (97, 6258, "Autres primes d'assurances", 'range', (62580, 62590)),
    (98, 6261, 'Etudes et recherches', 'range', (62610, 62620)),
    (99, 6265, 'Documentation générale', 'range', (62650, 62660)),
    (100, 6266, 'Documentation technique', 'range', (62660, 62670)),
    (101, 6271, 'Annonces, insertions', 'range', (62710, 62720)),
    (102, 6272, 'Catalogues, imprimés publicitaires', 'range', (62720, 62730)),
    (103, 6273, 'Échantillons', 'range', (62730, 62740)),
    (104, 6274, 'Foires et expositions', 'range', (62740, 62750)),
    (105, 6275, 'Publications', 'range', (62750, 62760)),
    (106, 6276, 'Cadeaux à la clientèle', 'range', (62760, 62770)),
    (107, 6277, 'Frais de colloques, séminaires, conférences', 'range', (62770, 62780)),
    (108, 6278, 'Autres charges de publicité et relations publiques', 'range', (62780, 62790)),
    (109, 6281, 'Frais de téléphone', 'range', (62810, 62820)),
    (110, 6282, 'Frais de télex', 'range', (62820, 62830)),
    (111, 6283, 'Frais de télécopie', 'range', (62830, 62840)),
    (112, 6284, "Frais d'internet", 'range', (62840, 62850)),
    (113, 6288, 'Autres frais de télécommunications', 'range', (62880, 62890)),
    (114, 6311, 'Frais sur titres (vente, garde)', 'range', (63110, 63120)),
    (115, 6312, 'Frais sur effets', 'range', (63120, 63130)),
    (116, 6313, 'Location de coffres', 'range', (63130, 63140)),
    (117, 6314, "Commissions d'affacturage et de titrisation", 'range', (63140, 63150)),
    (118, 6315, 'Commissions sur cartes de crédit', 'range', (63150, 63160)),
    (119, 6316, "Frais d'émission d'emprunts", 'range', (63160, 63170)),
    (120, 6317, 'Frais sur instruments monnaie électronique', 'range', (63170, 63180)),
    (121, 6318, 'Autres frais bancaires', 'range', (63180, 63190)),
    (122, 6322, 'Commissions et courtages sur ventes', 'range', (63220, 63230)),
    (123, 6324, 'Honoraires des professions règlementées', 'range', (63240, 63250)),
    (124, 6325, "Frais d'actes et de contentieux", 'range', (63250, 63260)),
    (125, 6326, "Rémunérations d'affacturage et de titrisation", 'range', (63260, 63270)),
    (126, 6327, 'Rémunérations des autres prestataires de services', 'range', (63270, 63280)),
    (127, 6328, 'Divers frais', 'range', (63280, 63290)),
    (128, 633, 'Frais de formation du personnel', 'range', (63300, 63400)),
    (129, 6342, 'Redevances pour brevets, licences', 'range', (63420, 63430)),
    (130, 6343, 'Redevances pour logiciels', 'range', (63430, 63440)),
    (131, 6344, 'Redevances pour marques', 'range', (63440, 63450)),
    (132, 6345, 'Redevances pour sites internet', 'range', (63450, 63460)),
    (133, 6346, 'Redevances pour concessions, droits et valeurs similaires', 'range', (63460, 63470)),
    (134, 6351, 'Cotisations', 'range', (63510, 63520)),
    (135, 6358, 'Concours divers', 'range', (63580, 63590)),
    (136, 6371, 'Personnel intérimaire', 'range', (63710, 63720)),
    (137, 6372, "Personnel détaché ou prêté à l'entité", 'range', (63720, 63730)),
    (138, 6381, 'Frais de recrutement du personnel', 'range', (63810, 63820)),
    (139, 6382, 'Frais de déménagement', 'range', (63820, 63830)),
    (140, 6383, 'Réceptions', 'range', (63830, 63840)),
    (141, 6384, 'Missions', 'range', (63840, 63850)),
    (142, 6385, 'Charges de copropriété', 'range', (63850, 63860)),
    (143, 6388, 'Charges externes diverses', 'range', (63880, 63890)),
    (144, 'RH', 'Services extérieurs', 'summulti', [(63, 73), (85, 143)]),
    (145, 6411, 'Impôts fonciers et taxes annexes', 'range', (64110, 64120)),
    (146, 6412, 'Patentes, licences et taxes annexes', 'range', (64120, 64130)),
    (147, 6413, 'Taxes sur appointements et salaires', 'range', (64130, 64140)),
    (148, 6414, "Taxes d'apprentissage", 'range', (64140, 64150)),
    (160, 6415, 'Formation professionnelle continue', 'range', (64150, 64160)),
    (161, 6418, 'Autres impôts et taxes directs', 'range', (64180, 64190)),
    (162, 645, 'Impôts et taxes indirects', 'range', (64500, 64600)),
    (163, 6461, 'Droits de mutation', 'range', (64610, 64620)),
    (164, 6462, 'Droits de timbre', 'range', (64620, 64630)),
    (165, 6463, 'Taxes sur les véhicules de société', 'range', (64630, 64640)),
    (166, 6464, 'Vignettes', 'range', (64640, 64650)),
    (167, 6468, "Autres droits d'enregistrement", 'range', (64680, 64690)),
    (168, 6471, "Pénalités d'assiette, impôts directs", 'range', (64710, 64720)),
    (169, 6472, "Pénalités d'assiette, impôts indirects", 'range', (64720, 64730)),
    (170, 6473, 'Pénalités de recouvrement, impôts directs', 'range', (64730, 64740)),
    (171, 6474, 'Pénalités de recouvrement, impôts indirects', 'range', (64740, 64750)),
    (172, 6478, 'Autres pénalités et amendes fiscales', 'range', (64780, 64790)),
    (173, 648, 'Autres impôts et taxes', 'range', (64800, 64900)),
    (174, 'RI', 'Impôts et taxes', 'summulti', [(145, 148), (160, 173)]),
    (175, 6511, 'Pertes sur créances clients', 'range', (65110, 65120)),
    (176, 6515, 'Pertes sur autres débiteurs', 'range', (65150, 65160)),
    (177, 6521, 'Quote-part transférée de bénéfices (comptabilité du gérant)', 'range', (65210, 65220)),
    (178, 6525, 'Pertes imputées par transfert (comptabilité des associés non gérants)', 'range', (65250, 65260)),
    (179, 6541, "Valeur comptable des cessions courantes d'immobilisations incorporelles", 'range', (65410, 65420)),
    (180, 6542, "Valeur comptable des cessions courantes d'immobilisations corporelles", 'range', (65420, 65430)),
    (181, 656, 'Perte de change sur créances et dettes commerciales', 'range', (65600, 65700)),
    (182, 657, 'Pénalités et amendes pénales', 'range', (65700, 65800)),
    (183, 6581, "Indemnités de fonction et autres rémunérations d'administrateurs", 'range', (65810, 65820)),
    (184, 6582, 'Dons', 'range', (65820, 65830)),
    (185, 6583, 'Mécénat', 'range', (65830, 65840)),
    (186, 6588, 'Autres charges diverses', 'range', (65880, 65890)),
    (187, 6591, "Charges pour dépréciation et provisions d'exploitation sur risques à court terme", 'range', (65910, 65920)),
    (188, 6593, "Charges pour dépréciation et provisions pour risque à court terme d'exploitation sur stocks", 'range', (65930, 65940)),
    (189, 6594, "Charges pour dépréciation et provisions pour risque à court terme d'exploitation sur créances", 'range', (65940, 65950)),
    (190, 6598, "Autres charges pour dépréciations et provisions pour risques à court terme d'exploitation", 'range', (65980, 65990)),
    (191, 'RJ', 'Autres charges', 'sum', (175, 190)),
    (192, 6611, 'Appointements salaires et commissions versés au personnel national', 'range', (66110, 66120)),
    (193, 6612, 'Primes et gratifications versées au personnel national', 'range', (66120, 66130)),
    (194, 6613, 'Congés payés versés au personnel national', 'range', (66130, 66140)),
    (195, 6614, "Indemnités de préavis, de licenciement et de recherche d'embauche versées au personnel national", 'range', (66140, 66150)),
    (196, 6615, 'Indemnités de maladie versées aux travailleurs nationaux', 'range', (66150, 66160)),
    (197, 6616, 'Supplément familial versé au personnel national', 'range', (66160, 66170)),
    (198, 6617, 'Avantages en nature du personnel national', 'range', (66170, 66180)),
    (199, 6618, 'Autres rénumérations directes versées au personnel national', 'range', (66180, 66190)),
    (200, 6621, 'Appointements salaires et commissions versés au personnel non national', 'range', (66210, 66220)),
    (201, 6622, 'Primes et gratifications versées au personnel non national', 'range', (66220, 66230)),
    (202, 6623, 'Congés payés versés au personnel non national', 'range', (66230, 66240)),
    (203, 6624, "Indemnités de préavis, de licenciement et de recherche d'embauche versées au personnel non national", 'range', (66240, 66250)),
    (204, 6625, 'Indemnités de maladie versées aux travailleurs non nationaux', 'range', (66250, 66260)),
    (205, 6626, 'Supplément familial versé au personnel non national', 'range', (66260, 66270)),
    (206, 6627, 'Avantages en nature du personnel non national', 'range', (66270, 66280)),
    (207, 6628, 'Autres rénumérations directes versées au personnel non national', 'range', (66280, 66290)),
    (208, 6631, 'Indemnités forfaitaires de logement versées au personnel', 'range', (66310, 66320)),
    (209, 6632, 'Indemnités forfaitaires de représentation versées au personnel', 'range', (66320, 66330)),
    (210, 6633, "Indemnités forfaitaires d'expatriation versées au personnel", 'range', (66330, 66340)),
    (211, 6634, 'Indemnités forfaitaires de transport versées au personnel', 'range', (66340, 66350)),
    (212, 6638, 'Autres indemnités et avantages divers versés au personnel', 'range', (66380, 66390)),
    (213, 6641, 'Charges sociales sur rémunération du personnel national', 'range', (66410, 66420)),
    (214, 6642, 'Charges sociales sur rémunération du personnel non national', 'range', (66420, 66430)),
    (215, 6661, "Rémunérations du travail de l'exploitant individuel", 'range', (66610, 66620)),
    (216, 6662, "Charges sociales de l'exploitant individuel", 'range', (66620, 66630)),
    (217, 6671, 'Rémunérations transférée du personnel intérimaire', 'range', (66710, 66720)),
    (218, 6672, "Rémunérations transférée du personnel détaché ou prêté à l'entité", 'range', (66720, 66730)),
    (219, 6681, "Versements aux Syndicats et Comités d'entreprise, d'établissement", 'range', (66810, 66820)),
    (220, 6682, "Versements aux Comités d'hygiène et de sécurité", 'range', (66820, 66830)),
    (221, 6683, 'Versements et contributions aux autres œuvres sociales', 'range', (66830, 66840)),
    (233, 6684, 'Médecine du travail et pharmacie', 'range', (66840, 66850)),
    (234, 6685, 'Assurances et organismes de santé', 'range', (66850, 66860)),
    (235, 6686, 'Assurances retraite et fonds de pension', 'range', (66860, 66870)),
    (236, 6687, 'Majorations et pénalités sociales', 'range', (66870, 66880)),
    (237, 6688, 'Charges sociales diverses', 'range', (66880, 66890)),
    (238, 'RK', 'Charges de personnel', 'summulti', [(192, 221), (233, 237)]),
    (239, 6711, 'Intérêts des emprunts obligataires', 'range', (67110, 67120)),
    (240, 6712, 'Intérêts des emprunts auprès des établissements de crédit', 'range', (67120, 67130)),
    (241, 6713, 'Intérêts des dettes liées à des participations', 'range', (67130, 67140)),
    (242, 6714, 'Intérêts des primes de remboursement des obligations', 'range', (67140, 67150)),
    (243, 6721, 'Intérêts dans loyers de location acquisition/crédit-bail immobilier', 'range', (67210, 67220)),
    (244, 6722, 'Intérêts dans loyers de location acquisition/crédit-bail mobilier', 'range', (67220, 67230)),
    (245, 6723, 'Intérêts dans loyers de location acquisition/location-vente', 'range', (67230, 67240)),
    (246, 6728, 'Intérêts dans loyers des autres locations acquisition', 'range', (67280, 67290)),
    (247, 673, 'Escomptes accordés', 'range', (67300, 67400)),
    (248, 6741, 'Intérêts sur avances reçues et dépôts créditeurs', 'range', (67410, 67420)),
    (249, 6742, 'Intérêts sur Comptes courants bloqués', 'range', (67420, 67430)),
    (250, 6743, 'Intérêts sur obligations cautionnées', 'range', (67430, 67440)),
    (251, 6744, 'Intérêts sur dettes commerciales', 'range', (67440, 67450)),
    (252, 6745, 'Intérêts bancaires et sur opérations de financement (escompte…)', 'range', (67450, 67460)),
    (253, 6748, 'Intérêts sur dettes diverses                     ', 'range', (67480, 67490)),
    (254, 675, 'Escomptes des effets de commerce', 'range', (67500, 67600)),
    (255, 676, 'Pertes de change financières', 'range', (67600, 67700)),
    (256, 6771, 'Pertes sur cessions de titre de placement', 'range', (67710, 67720)),
    (257, 6772, 'Malis provenant d’attribution gratuite d’actions au personnel salarié et aux dirigeants', 'range', (67720, 67730)),
    (258, 6781, 'Pertes et charges sur rentes viagères', 'range', (67810, 67820)),
    (259, 6782, 'Pertes et charges sur opérations financières', 'range', (67820, 67830)),
    (260, 6784, 'Pertes et charges sur instrument de trésorerie', 'range', (67840, 67850)),
    (261, 6791, 'Charges pour dépréciations et provisions sur risques financiers à court terme', 'range', (67910, 67920)),
    (262, 6795, 'Charges pour dépréciations et provisions sur titres de placement', 'range', (67950, 67960)),
    (263, 6798, 'Autres charges pour dépréciations et provisions pour risques à court terme financières', 'range', (67980, 67990)),
    (264, 'RM', 'Frais financiers et charges assimiliés', 'sum', (239, 263)),
    (265, 6812, 'Dotations aux amortissements des immobilisations incorporelles', 'range', (68120, 68130)),
    (266, 6813, 'Dotations aux amortissements des immobilisations corporelles', 'range', (68130, 68140)),
    (267, 6911, 'Dotations aux provisions pour risques et charges', 'range', (69110, 69120)),
    (268, 6913, 'Dotations aux dépréciations des immobilisations incorporelles', 'range', (69130, 69140)),
    (269, 6914, 'Dotations aux dépréciations des immobilisations corporelles', 'range', (69140, 69150)),
    (270, 'RL', 'Dotations aux amortissements, aux provisions et dépréciations', 'sum', (265, 269)),
    (271, 6971, 'Dotations aux provisions pour risques et charges financières', 'range', (69710, 69720)),
    (272, 6972, 'Dotations aux dépréciations des immobilisations financières', 'range', (69720, 69730)),
    (273, 'RN', 'Dotations aux provisions et aux dépréciations financières', 'sum', (271, 272)),
    (275, '', 'TOTAL DES CHARGES ORDINAIRES', 'sumrefs', [17, 19, 26, 28, 51, 53, 62, 144, 174, 191, 238, 264, 270, 273]),
    (276, '', 'Ecart (charges 60-69 hors note - total)', 'ecart', (60000, 70000, 275)),
]


def compute_comp_charges(balN, balN1):
    SUMIFS_ = ce.make_sumifs(balN, balN1 or [])

    def sf(table, field, lo, hi):
        return SUMIFS_(table, field, ">=", lo, "<", hi)

    def range_val(table, lo, hi):
        return sf(table, "BS_Debit", lo, hi) - sf(table, "BS_Credit", lo, hi)

    gvals, hvals = {}, {}
    rows = []
    for row, code, label, kind, params in COMP_CHARGES_LINES:
        if kind == "range":
            lo, hi = params
            g = range_val("BalanceN", lo, hi)
            h = range_val("BalanceN1", lo, hi)
        elif kind == "sum":
            lo, hi = params
            g = sum(gvals.get(r, 0.0) for r in range(lo, hi + 1))
            h = sum(hvals.get(r, 0.0) for r in range(lo, hi + 1))
        elif kind == "summulti":
            g = sum(sum(gvals.get(r, 0.0) for r in range(lo, hi + 1)) for lo, hi in params)
            h = sum(sum(hvals.get(r, 0.0) for r in range(lo, hi + 1)) for lo, hi in params)
        elif kind == "ref":
            g = gvals.get(params, 0.0)
            h = hvals.get(params, 0.0)
        elif kind == "sumrefs":
            g = sum(gvals.get(r, 0.0) for r in params)
            h = sum(hvals.get(r, 0.0) for r in params)
        elif kind == "ecart":
            lo, hi, total_row = params
            g = range_val("BalanceN", lo, hi) - gvals.get(total_row, 0.0)
            h = range_val("BalanceN1", lo, hi) - hvals.get(total_row, 0.0)
        else:
            g = h = 0.0
        gvals[row] = g
        hvals[row] = h
        var_valeur = g - h
        if h:
            var_pct = (g - h) / h
        elif g:
            var_pct = 1 if g > 0 else -1
        else:
            var_pct = ""
        rows.append({
            "row": row,
            "code": code,
            "label": label,
            "g": g,
            "h": h,
            "var_valeur": var_valeur,
            "var_pct": var_pct,
            "is_total": not isinstance(code, int),
        })
    return {"rows": rows}


# "NOTES DGI - INS" — fiche recapitulative des etats supplementaires
# presentes. Reproduit la logique decrite dans la note de bas de page de la
# feuille source (A35) : "les pages ayant au moins un tableau renseigne
# seront considerees comme applicables, les autres comme non-applicables."
# BIC/BNC/BA/301/302 sont des formulaires externes a ce classeur (regimes
# fiscaux autres que le reel normal) : ils sont hors perimetre de cette
# application et affiches comme tels plutot que comme "non applicable" par
# defaut (cf. memoire projet [[project_tafiroha_dgi_ins_module]]).
NOTES_DGI_INS_RECAP_DEFS = [
    ("COMP-CHARGES", "ETAT COMPLEMENTAIRE : DETAIL DES CHARGES"),
    ("COMP-TVA (1)", "ETAT COMPLEMENTAIRE : TVA"),
    ("COMP-TVA (2)", "ETAT COMPLEMENTAIRE POUR l'INS : TVA SUPPORTEE NON DEDUCTIBLE"),
    ("SUPPL 1", "ELEMENTS STATISTIQUES UEMOA"),
    ("SUPPL 2", "REPARTITION DU RESULTAT FISCAL DES SOCIETES DE PERSONNES"),
    ("SUPPL 3", "COMPLEMENT INFORMATIONS ENTITES INDIVIDUELLES"),
    ("SUPPL 4", "TABLEAU DES AMORTISSEMENTS ET INVENTAIRE DES IMMOBILISATIONS"),
    ("SUPPL 5", "DETAIL DES FRAIS ACCESSOIRES SUR ACHATS"),
    ("SUPPL 6", "DETAIL DES AVANTAGES EN NATURE ET EN ESPECES IMPOSES ALLOUES AU PERSONNEL"),
    ("SUPPL 7", "CREANCES ET DETTES ECHUES DE L'EXERCICE"),
    ("BIC", "DETERMINATION DU BENEFICE INDUSTRIEL OU COMMERCIAL"),
    ("BNC", "DETERMINATION DU BENEFICE NON COMMERCIAL"),
    ("BA", "DETERMINATION DU BENEFICE AGRICOLE"),
    ("301", "DECLARATION DES REMUNERATIONS VERSEES AUX SALARIES DE L'ENTREPRISE"),
    ("302", "DECLARATION DES REMUNERATIONS VERSEES A DES CONTRIBUABLES N'AYANT PAS LA QUALITE DE SALARIES DE L'ENTREPRISE"),
]
NOTES_DGI_INS_HORS_PERIMETRE = {"BIC", "BNC", "BA", "301", "302"}


def _has_any_manual(manual, sheet):
    raw = (manual or {}).get(sheet, {})
    return any(ce._num(v) for v in raw.values())


def _has_any_texte(note_texte, sheet):
    raw = (note_texte or {}).get(sheet, {})
    return any(v not in (None, "") for v in raw.values())


def compute_notes_dgi_ins_recap(comp_charges, comp_tva, comp_tva2, suppl1, suppl2,
                                 suppl3, suppl4, suppl5, suppl6, suppl7,
                                 manual, note_texte):
    applicable = {
        "COMP-CHARGES": any(ce._num(r["g"]) for r in comp_charges["rows"]),
        "COMP-TVA (1)": bool(comp_tva.get("has_data")),
        "COMP-TVA (2)": bool(comp_tva2.get("has_data")),
        "SUPPL 1": _has_any_manual(manual, "SUPPL1") or _has_any_texte(note_texte, "SUPPL1"),
        "SUPPL 2": _has_any_manual(manual, "SUPPL2") or _has_any_texte(note_texte, "SUPPL2"),
        "SUPPL 3": bool(suppl3.get("has_data")),
        "SUPPL 4": _has_any_manual(manual, "SUPPL4") or _has_any_texte(note_texte, "SUPPL4"),
        "SUPPL 5": any(ce._num(v) for r in suppl5["rows"] if r["kind"] == "manual" for v in r["vals"].values()),
        "SUPPL 6": bool(suppl6.get("has_data")),
        "SUPPL 7": bool(suppl7.get("has_data")),
    }
    rows = []
    for code, label in NOTES_DGI_INS_RECAP_DEFS:
        hors_perimetre = code in NOTES_DGI_INS_HORS_PERIMETRE
        rows.append({
            "code": code,
            "label": label,
            "applicable": None if hors_perimetre else applicable.get(code, False),
            "hors_perimetre": hors_perimetre,
        })
    return {"rows": rows}


def compute_notes_lot_d(balN, balN1, manual, note_texte=None):
    """NOTE 12, 15B, 16B/16B BIS, 37 :
    contrairement a leur etiquette de feuilles "a saisie manuelle", ces
    feuilles contiennent de vraies formules (SUM, IFERROR, INDIRECT/ADDRESS
    dynamique) ; seules les cellules de detail sont a saisie manuelle. Ne
    portent pas sur la balance (pas de SUMIFS), mais compute_workbook a
    quand meme besoin de balN/balN1 pour son interface standard."""
    sheets = list(dict.fromkeys(name for name, _, _, _ in NOTES_LOT_D))
    # NOTE 37 D36 : le classeur y lit le taux d'imposition sur la feuille
    # Sommaire (=Sommaire!M43). Cette feuille n'existe pas dans le moteur, le
    # taux est saisi sur le Sommaire de l'application : on l'injecte comme
    # valeur manuelle pour que H36 = H35 * D36 puisse se calculer.
    manual = dict(manual or {})
    taux = ((note_texte or {}).get("SOMMAIRE", {}) or {}).get("taux_bic_bnc", "")
    if str(taux).strip():
        # Le taux est manipule en pourcentage (25), pas en taux (0,25) : c'est
        # ce que le collaborateur saisit sur le Sommaire, et le seul format que
        # l'affichage entier de l'application restitue sans l'arrondir a zero.
        # La formule H36 divise donc par 100, la ou le classeur multipliait un
        # taux reel affiche au format pourcentage par Excel.
        t = ce._num(str(taux).replace("%", "").replace(",", "."))
        if 0 < t < 1:
            t = t * 100.0
        n37 = dict(manual.get("NOTE 37", {}))
        n37.setdefault("D36", t)
        manual["NOTE 37"] = n37
    caches = ce.compute_workbook(sheets, balN or [], balN1 or [], manual=manual, row_range=(6, 60))
    groups = {}
    order = []
    for sheet, lines, cols, title in NOTES_LOT_D:
        if sheet not in groups:
            groups[sheet] = []
            order.append(sheet)
        groups[sheet].append({
            "title": title,
            "cols": cols,
            "rows": build_note3_table(caches.get(sheet, {}), lines, cols),
        })
    # Une feuille (ex: NOTE 16B, NOTE 16B BIS) peut comporter plusieurs
    # tableaux distincts dans le classeur source (hypothèses, variation,
    # sensibilité, etc.) : on les regroupe ici sous une seule carte par
    # feuille au lieu d'une carte (et d'un id HTML) dupliquée par tableau.
    return [{"sheet": sheet, "tables": groups[sheet]} for sheet in order]


def build_note3_table(cache, lines, cols):
    rows = []
    for line in lines:
        if len(line) == 4:
            row, label, is_total, manual_cols = line
        else:
            row, label, is_total = line
            manual_cols = ()
        vals = {}
        for col, _label, _manual in cols:
            vals[col] = cache.get("%s%d" % (col, row))
        rows.append({"row": row, "label": label, "total": is_total, "vals": vals,
                     "manual_cols": manual_cols})
    return rows


def _dyn_table(raw, texte, cols, count_key, coord_prefix, desig_prefix, default_n=1):
    """Construit un tableau a lignes de detail dynamiques (bouton "+ Ajouter
    une ligne"). raw = note3_manuel[sheet] (valeurs numeriques), texte =
    note_texte[sheet] (libelles/designations en texte libre). Chaque ligne i
    stocke ses valeurs sous coord_prefix+"_"+col+"_"+i et sa designation sous
    desig_prefix+"_"+i. Renvoie (rows, totals, n)."""
    n = int(ce._num(raw.get(count_key, default_n))) or default_n
    n = max(n, default_n)
    totals = {col: 0.0 for col, _label, _manual in cols}
    rows = []
    for i in range(n):
        vals = {}
        for col, _label, _manual in cols:
            coord = "%s_%s_%d" % (coord_prefix, col, i)
            v = raw.get(coord, "")
            vals[col] = v
            totals[col] += ce._num(v)
        designation = texte.get("%s_%d" % (desig_prefix, i), "")
        rows.append({"idx": i, "designation": designation, "vals": vals})
    return rows, totals, n


def compute_note32(manual, note_texte):
    """NOTE 32 — PRODUCTION DE L'EXERCICE. Feuille absente de sheets_raw.json
    (aucune formule extraite) : le classeur source ne reserve qu'une seule
    ligne de detail (ligne 11) + une ligne NON VENTILE (ligne 12) avant le
    TOTAL (ligne 13, =SUM dynamique INDIRECT/ADDRESS qui tolere l'insertion
    de lignes). On reproduit ce TOTAL en Python et on permet d'ajouter
    librement des lignes de detail supplementaires."""
    raw = (manual or {}).get("NOTE 32", {})
    texte = (note_texte or {}).get("NOTE 32", {})
    rows, totals, n = _dyn_table(raw, texte, NOTE32_COLS, "_N_DETAIL", "D", "desig", default_n=1)
    nv_vals = {}
    for col, _label, _manual in NOTE32_COLS:
        v = raw.get("NV_%s" % col, "")
        nv_vals[col] = v
        totals[col] += ce._num(v)
    return {"rows": rows, "n": n, "nv_vals": nv_vals, "totals": totals, "cols": NOTE32_COLS}


def compute_note33(manual, note_texte):
    """NOTE 33 — ACHATS DESTINES A LA PRODUCTION. Meme logique que NOTE 32 :
    ligne de detail (12) + NON VENTILE (13) + TOTAL (14) calcule en Python."""
    raw = (manual or {}).get("NOTE 33", {})
    texte = (note_texte or {}).get("NOTE 33", {})
    rows, totals, n = _dyn_table(raw, texte, NOTE33_COLS, "_N_DETAIL", "D", "desig", default_n=1)
    nv_vals = {}
    for col, _label, _manual in NOTE33_COLS:
        v = raw.get("NV_%s" % col, "")
        nv_vals[col] = v
        totals[col] += ce._num(v)
    return {"rows": rows, "n": n, "nv_vals": nv_vals, "totals": totals, "cols": NOTE33_COLS}


def compute_note16c(manual, note_texte):
    """NOTE 16C — ACTIFS ET PASSIFS EVENTUELS. Deux groupes independants
    ("Actif éventuel" / "Passif éventuel"), chacun avec sa propre ligne de
    litige(s) dynamique et son propre total (= SUM des litiges du groupe),
    calcule en Python (pas de formule extraite, classeur ne reserve qu'une
    ligne par groupe)."""
    raw = (manual or {}).get("NOTE 16C", {})
    texte = (note_texte or {}).get("NOTE 16C", {})
    actif_rows, actif_totals, n_actif = _dyn_table(raw, texte, NOTE16C_COLS, "_N_ACTIF", "ACTIF", "actif_desig", default_n=1)
    passif_rows, passif_totals, n_passif = _dyn_table(raw, texte, NOTE16C_COLS, "_N_PASSIF", "PASSIF", "passif_desig", default_n=1)
    return {
        "actif_rows": actif_rows, "actif_totals": actif_totals, "n_actif": n_actif,
        "passif_rows": passif_rows, "passif_totals": passif_totals, "n_passif": n_passif,
        "cols": NOTE16C_COLS,
    }


def _note30_group(raw, texte, fixed_lines, count_key, coord_prefix, desig_prefix,
                   total_row, total_label, sous_total_row, sous_total_label):
    val_cols = [("F", "Année N", True), ("G", "Année N-1", True)]
    detail_rows, detail_totals, n_detail = _dyn_table(
        raw, texte, val_cols, count_key, coord_prefix, desig_prefix, default_n=1)
    _inject_pct_column(detail_rows, "F", "G", "H")

    total = {"row": total_row, "label": total_label,
              "vals": {"F": detail_totals["F"], "G": detail_totals["G"]}}
    _inject_pct_column([total], "F", "G", "H")

    fixed_rows = []
    fixed_sum = {"F": 0.0, "G": 0.0}
    for row, label in fixed_lines:
        vals = {"F": raw.get("F%d" % row, ""), "G": raw.get("G%d" % row, "")}
        fixed_rows.append({"row": row, "label": label, "vals": vals})
        fixed_sum["F"] += ce._num(vals["F"])
        fixed_sum["G"] += ce._num(vals["G"])
    _inject_pct_column(fixed_rows, "F", "G", "H")

    sous_total = {"row": sous_total_row, "label": sous_total_label, "vals": {
        "F": total["vals"]["F"] + fixed_sum["F"], "G": total["vals"]["G"] + fixed_sum["G"],
    }}
    _inject_pct_column([sous_total], "F", "G", "H")

    return {"total": total, "detail_rows": detail_rows, "n_detail": n_detail,
            "fixed_rows": fixed_rows, "sous_total": sous_total}


def compute_note30(manual, note_texte):
    """NOTE 30 — AUTRES CHARGES ET PRODUITS HAO. Feuille absente de
    sheets_raw.json : dans le classeur source, la ligne "constatées (compte
    831)" [resp. "841"] est un simple renvoi (=SUM) vers l'unique ligne
    "Détail à préciser" (10/20), et le SOUS TOTAL (18/29) = ce renvoi +
    somme des rubriques nommées fixes (11-17 / 21-28). Aucune de ces lignes
    n'est liee a la balance (pas de SUMIFS). On reproduit ce calcul en
    Python et on permet d'ajouter librement des lignes de detail (la
    formule SUM dynamique du classeur, par INDIRECT/ADDRESS, tolere
    l'insertion de lignes) ; les rubriques nommees restent en saisie
    manuelle simple, et la colonne Variation en % est entierement
    calculee."""
    raw = (manual or {}).get("NOTE 30", {})
    texte = (note_texte or {}).get("NOTE 30", {})
    charges = _note30_group(
        raw, texte, NOTE30_CHARGES_FIXED_LINES, "_N_CHARGES", "CH", "desig_ch",
        9, "Charges HAO constatées (compte 831) à détailler",
        18, "SOUS TOTAL : AUTRES CHARGES HAO",
    )
    produits = _note30_group(
        raw, texte, NOTE30_PRODUITS_FIXED_LINES, "_N_PRODUITS", "PR", "desig_pr",
        19, "Produits HAO constatés (compte 841) à détailler",
        29, "SOUS TOTAL : AUTRES PRODUITS HAO",
    )
    return {"charges": charges, "produits": produits}


def compute_note27b(manual):
    """NOTE 27B — EFFECTIFS, MASSE SALARIALE ET PERSONNEL EXTERIEUR. Feuille
    absente de sheets_raw.json (aucune formule extraite) : on reproduit ici
    les vraies formules et la vraie disposition du classeur (verifiees
    cellule par cellule via openpyxl), qui n'est PAS symetrique entre les
    deux groupes :
    - Groupe 1 "personnel propre" (lignes 12-18, TOTAL (1) ligne 16) :
      colonnes E..J (effectif Nationaux/Autres Etats Région/Hors Région,
      M puis F), K = SUM(E:J), L/M (masse salariale Nationaux M/F),
      O/P/Q/R (masse salariale Autres Etats Région et Hors Région, M/F),
      S = L+M+O+P+Q+R. TOTAL (1) = SUM des lignes 12-15 sur toutes ces
      colonnes (E..S).
    - Groupe 2 "personnel extérieur" (lignes 22-28, TOTAL (2) ligne 26) :
      le classeur ne reserve QUE E..J (effectif) et L/M (masse salariale
      Nationaux M/F) à ce groupe ; K = SUM(E:J) ; il n'existe aucune
      colonne O/P/Q/R/S pour ce groupe (ces cellules sont occupees par le
      bloc annexe B/C decrit plus bas). TOTAL (2) = SUM des lignes 22-25
      sur E..J, K, L, M uniquement.
    - TOTAL (1+2) ligne 29 = ligne16 + ligne26, uniquement sur E..K (la
      masse salariale n'est pas cumulee sur cette ligne dans le classeur).
    - Bloc annexe (cellules O22/O24/O25, R22, R24, R25) : "B - Montants
      comptabilisés non rapportés dans l'état 301" (saisie manuelle, R22),
      "C - Montants des avantages en nature et en espèces comptabilisés
      en comptes de charges de personnel" (saisie manuelle, R24), "Total
      frais de personnel ligne RK (A+B+C)" = S16 + R22 + R24 (R25,
      calculé), où A = S16 = total masse salariale du personnel propre.
    """
    raw = (manual or {}).get("NOTE 27B", {})
    group1_cols = ["E", "F", "G", "H", "I", "J", "L", "M", "O", "P", "Q", "R"]
    group2_cols = ["E", "F", "G", "H", "I", "J", "L", "M"]
    sum_cols = ["E", "F", "G", "H", "I", "J"]
    masse_cols_g1 = ["L", "M", "O", "P", "Q", "R"]
    blank_cols_g2 = ["O", "P", "Q", "R", "S"]
    agg_cols_g1 = ["E", "F", "G", "H", "I", "J", "K", "L", "M", "O", "P", "Q", "R", "S"]
    agg_cols_g2 = ["E", "F", "G", "H", "I", "J", "K", "L", "M"]

    def row_vals_g1(row):
        vals = {c: raw.get("%s%d" % (c, row), "") for c in group1_cols}
        vals["K"] = sum(ce._num(vals[c]) for c in sum_cols)
        vals["S"] = sum(ce._num(vals[c]) for c in masse_cols_g1)
        return vals

    def row_vals_g2(row):
        vals = {c: raw.get("%s%d" % (c, row), "") for c in group2_cols}
        vals["K"] = sum(ce._num(vals[c]) for c in sum_cols)
        for c in blank_cols_g2:
            vals[c] = ""
        return vals

    rows = []
    group1 = []
    for row, label in [
        (12, "1. Cadres supérieurs"),
        (13, "2. Techniciens supérieurs et cadres moyens"),
        (14, "3. Techniciens, agents de maîtrise et ouvriers qualifiés"),
        (15, "4. Employés, manœuvres, ouvriers et apprentis"),
    ]:
        r = {"row": row, "label": label, "total": False, "vals": row_vals_g1(row), "manual_cols": group1_cols}
        rows.append(r)
        group1.append(r)

    total1 = {c: sum(ce._num(r["vals"][c]) for r in group1) for c in agg_cols_g1}
    rows.append({"row": 16, "label": "TOTAL (1) — personnel propre (A)", "total": True, "vals": total1, "manual_cols": []})

    for row, label in [(17, "Permanents"), (18, "Saisonniers")]:
        rows.append({"row": row, "label": label, "total": False, "vals": row_vals_g1(row), "manual_cols": group1_cols})

    group2 = []
    for row, label in [
        (22, "Personnel extérieur — 1. Cadres supérieurs"),
        (23, "Personnel extérieur — 2. Techniciens supérieurs et cadres moyens"),
        (24, "Personnel extérieur — 3. Techniciens, agents de maîtrise et ouvriers qualifiés"),
        (25, "Personnel extérieur — 4. Employés, manœuvres, ouvriers et apprentis"),
    ]:
        r = {"row": row, "label": label, "total": False, "vals": row_vals_g2(row), "manual_cols": group2_cols}
        rows.append(r)
        group2.append(r)

    total2 = {c: sum(ce._num(r["vals"][c]) for r in group2) for c in agg_cols_g2}
    for c in blank_cols_g2:
        total2[c] = ""
    rows.append({"row": 26, "label": "TOTAL (2) — personnel extérieur", "total": True, "vals": total2, "manual_cols": []})

    for row, label in [(27, "Permanents"), (28, "Saisonniers")]:
        rows.append({"row": row, "label": label, "total": False, "vals": row_vals_g2(row), "manual_cols": group2_cols})

    total29 = {c: ce._num(total1[c]) + ce._num(total2[c]) for c in ["E", "F", "G", "H", "I", "J", "K"]}
    for c in ["L", "M", "O", "P", "Q", "R", "S"]:
        total29[c] = ""
    rows.append({"row": 29, "label": "TOTAL (1 + 2)", "total": True, "vals": total29, "manual_cols": []})

    note_rk_b = ce._num(raw.get("R22", ""))
    note_rk_c = ce._num(raw.get("R24", ""))
    side_block = {
        "b_label": "B - Montants comptabilisés non rapportés dans l'état 301",
        "b": note_rk_b,
        "c_label": "C - Montants des avantages en nature et en espèces comptabilisés en comptes de charges de personnel",
        "c": note_rk_c,
        "total_label": "Total frais de personnel ligne RK (A + B + C)",
        "total": ce._num(total1.get("S")) + note_rk_b + note_rk_c,
    }

    return rows, side_block


def compute_note13(manual, note_texte):
    """NOTE 13 — CAPITAL. Feuille absente de sheets_raw.json (aucune
    formule extraite). Structure réelle du classeur : L8 = valeur nominale
    unitaire des actions/parts (saisie unique, hors tableau) ; ligne 10 =
    détail des actionnaires/associés — une seule ligne réservée dans le
    modèle mais avec une formule SUM totale dynamique (INDIRECT/ADDRESS)
    qui tolère l'insertion de lignes, d'où le "+ Ajouter une ligne" ; pour
    chaque ligne de détail, K (Montant total) = L8 * J (Nombre), calculé
    et non saisi ; ligne 11 = "Apporteurs, capital non appelé", ligne fixe
    sans détail nominatif, K11 saisi directement ; ligne 12 = TOTAL,
    K12 = somme des K du détail (ligne 10..) + K11."""
    raw = (manual or {}).get("NOTE 13", {})
    texte = (note_texte or {}).get("NOTE 13", {})
    valeur_nominale = ce._num(raw.get("L8", ""))

    # Cinq de ces sept colonnes sont du TEXTE : numero de compte contribuable
    # (alphanumerique), nationalite, autres nationalites, pays de residence et
    # nature des actions. Elles passaient par note3_manuel, qui convertit tout
    # en nombre : "INDIENNE" devenait 0 et la saisie etait perdue. Elles sont
    # desormais rangees dans note_texte, comme le nom de l'associe. Seuls le
    # nombre de titres et les cessions restent numeriques.
    #   type : "texte" ou "nombre" ; liste : cle du referentiel DGI, si impose
    cols = [
        ("E", "N° compte contribuable", "texte", None),
        # Le referentiel officiel traite "Nationalite & Pays de residence"
        # comme une seule liste de pays : e-impots refuse toute autre valeur
        # ("IVOIRIENNE" etait rejete, il faut "Cote d'Ivoire").
        ("F", "Nationalité", "texte", "pays_residence"),
        ("G", "Autres nationalités à préciser", "texte", "pays_residence"),
        ("H", "Pays de résidence", "texte", "pays_residence"),
        ("I", "Nature des actions/parts", "texte", "nature_actions"),
        ("J", "Nombre", "nombre", None),
        ("L", "Cessions/remb. en cours d'exercice", "nombre", None),
    ]

    n = int(ce._num(raw.get("_N_ASSOCIES", 1))) or 1
    n = max(n, 1)
    detail_rows = []
    k_sum = 0.0
    for i in range(n):
        vals = {}
        for col, _label, typ, _liste in cols:
            if typ == "texte":
                vals[col] = texte.get("assoc_%s_%d" % (col, i), "")
            else:
                vals[col] = raw.get("ASSOC_%s_%d" % (col, i), "")
        vals["K"] = valeur_nominale * ce._num(vals["J"])
        k_sum += vals["K"]
        designation = texte.get("assoc_nom_%d" % i, "")
        detail_rows.append({"idx": i, "designation": designation, "vals": vals})

    apporteurs_k = raw.get("K11", "")
    total_k = k_sum + ce._num(apporteurs_k)

    return {
        "valeur_nominale": raw.get("L8", ""),
        "cols": cols,
        "detail_rows": detail_rows,
        "n": n,
        "apporteurs_k": apporteurs_k,
        "total_k": total_k,
    }


# ---------------------------------------------------------------- NOTE 1 ---
# DETTES GARANTIES PAR DES SURETES REELLES ET LES ENGAGEMENTS FINANCIERS.
# Feuille absente de sheets_raw.json (non extraite a l'origine, hors
# perimetre initial) : entierement a saisie manuelle, sans aucune formule
# sur les lignes de detail dans le classeur source — seules les SOUS
# TOTAL/TOTAL sont calcules (simples SUM). Reutilise le mecanisme generique
# note3_manuel (formulaire note3_sheet=NOTE 1), comme NOTE 31/34/Lot D.
NOTE1_T1_LINES = [
    (10, "Emprunts et dettes financières diverses :", 16, "header"),
    (11, "Emprunts obligataires convertibles", None, "manual"),
    (12, "Autres emprunts obligataires", None, "manual"),
    (13, "Emprunts et dettes des établissements de crédit", None, "manual"),
    (14, "Autres dettes financières", None, "manual"),
    (15, "SOUS TOTAL (1)", None, "total"),
    (16, "Dettes de location-acquisition :", 16, "header"),
    (17, "Dettes de crédit-bail immobilier", None, "manual"),
    (18, "Dettes de crédit-bail mobilier", None, "manual"),
    (19, "Dettes sur contrats de location-vente", None, "manual"),
    (20, "Autres dettes sur contrats de location-acquisition", None, "manual"),
    (21, "SOUS TOTAL (2)", None, "total"),
    (22, "Dettes du passif circulant :", None, "header"),
    (23, "Fournisseurs et comptes rattachés", 17, "manual"),
    (24, "Clients", 7, "manual"),
    (25, "Personnel", 18, "manual"),
    (26, "Sécurité sociale et organismes sociaux", 18, "manual"),
    (27, "Etat", 18, "manual"),
    (28, "Organismes internationaux", 19, "manual"),
    (29, "Associés et groupe", 19, "manual"),
    (30, "Créditeurs divers", 19, "manual"),
    (31, "SOUS TOTAL (3)", None, "total"),
    (32, "TOTAL (1) + (2) + (3)", None, "total"),
]
NOTE1_T1_TOTAL_RANGES = {15: (11, 14), 21: (17, 20), 31: (23, 30)}

NOTE1_T2_COLS = [("G", "Engagements réciproques"), ("H", "Engagements donnés"), ("I", "Engagements reçus")]
NOTE1_T2_LINES = [
    (34, "Engagements consentis à des entités liées"),
    (35, "Primes de remboursement des obligations non échues"),
    (36, "Avals, cautions, garanties"),
    (37, "Hypothèques, nantissements, gages, autres"),
    (38, "Effets escomptés non échus"),
    (39, "Créances commerciales et professionnelles cédées"),
    (40, "Abandons de créances conditionnels"),
    (41, "Achats de marchandises à terme"),
    (42, "Achats à terme de devises non couverts"),
    (43, "Commandes fermes des clients"),
    (44, "Autres engagements réciproques"),
]


def compute_note1(manual):
    raw = (manual or {}).get("NOTE 1", {})

    def num(coord):
        val = raw.get(coord)
        if val in (None, ""):
            return 0.0
        try:
            return float(val)
        except (TypeError, ValueError):
            return 0.0

    rows1 = []
    for row, label, note_ref, kind in NOTE1_T1_LINES:
        if kind == "manual":
            rows1.append({"row": row, "label": label, "note_ref": note_ref, "kind": kind,
                          "F": raw.get("F%d" % row, "")})
        elif kind == "header":
            rows1.append({"row": row, "label": label, "note_ref": note_ref, "kind": kind, "F": None})
        else:
            if row == 32:
                total = num("F15") + num("F21") + num("F31")
            else:
                lo, hi = NOTE1_T1_TOTAL_RANGES[row]
                total = sum(num("F%d" % r) for r in range(lo, hi + 1))
            rows1.append({"row": row, "label": label, "note_ref": note_ref, "kind": kind, "F": total})

    rows2 = []
    totals2 = {"G": 0.0, "H": 0.0, "I": 0.0}
    for row, label in NOTE1_T2_LINES:
        vals = {}
        for col, _label in NOTE1_T2_COLS:
            vals[col] = raw.get("%s%d" % (col, row), "")
            totals2[col] += num("%s%d" % (col, row))
        rows2.append({"row": row, "label": label, "vals": vals})

    return {"table1": rows1, "table2": rows2, "table2_cols": NOTE1_T2_COLS, "totals2": totals2}


# --------------------------------------------------------------- NOTE 31 ---
# REPARTITION DU RESULTAT ET AUTRES ELEMENTS CARACTERISTIQUES DES CINQ
# DERNIERS EXERCICES : colonnes G=N, H=N-1, I=N-2, J=N-3, K=N-4. Seules G/H
# ont des formules dans le classeur d'origine (l'application n'importe que
# les balances N et N-1) ; I/J/K sont donc toujours a saisie manuelle.
# Certaines lignes (12-16, 24-25, 27-28) sont entierement a saisie manuelle,
# meme sur G/H, dans le classeur d'origine (aucune formule, y compris pour
# l'exercice N). Plutot que de coder cette distinction en dur, le caractere
# manuel de chaque cellule est determine dynamiquement en verifiant la
# presence d'une formule dans sheets_raw.json — exactement le critere que le
# moteur de calcul utilise lui-meme pour decider si une cellule est calculee
# ou remplacee par une saisie manuelle (voir compute_workbook/GG).
NOTE31_COLS = ["G", "H", "I", "J", "K"]
NOTE31_COL_LABELS = {"G": "N", "H": "N-1", "I": "N-2", "J": "N-3", "K": "N-4"}
NOTE31_LINES = [
    (10, "STRUCTURE DU CAPITAL A LA CLOTURE DE L'EXERCICE (2)", True),
    (11, "Capital social", False),
    (12, "Actions ordinaires", False),
    (13, "Actions à dividendes prioritaires (A.D.P) sans droit de vote", False),
    (14, "Actions nouvelles à émettre :", False),
    (15, "- par conversion d'obligations", False),
    (16, "- par exercice de droits de souscription", False),
    (17, "OPERATIONS ET RESULTATS DE L'EXERCICE (3)", True),
    (18, "Chiffre d'affaires hors taxes", False),
    (19, "Résultat des activités ordinaires (R.A.O) hors dotations et reprises (exploitation et financières)", False),
    (20, "Participation des travailleurs aux bénéfices", False),
    (21, "Impôt sur le résultat", False),
    (22, "Résultat net (4)", False),
    (23, "RESULTAT ET DIVIDENDE DISTRIBUES", True),
    (24, "Résultat distribué (5)", False),
    (25, "Dividende attribué à chaque action", False),
    (26, "PERSONNEL ET POLITIQUE SALARIALE", True),
    (27, "Effectif moyen des travailleurs au cours de l'exercice (6)", False),
    (28, "Effectif moyen de personnel extérieur", False),
    (29, "Masse salariale distribuée au cours de l'exercice (7)", False),
    (30, "Avantages sociaux versés au cours de l'exercice (8) [Sécurité sociale, œuvres sociales]", False),
    (31, "Personnel extérieur facturé à l'entité (9)", False),
]


def build_note31_table(balN, balN1, manual, resultat):
    """NOTE 31 — feuille absente de sheets_raw.json (aucune formule
    extraite, comme NOTE 27B/NOTE 13) : on reproduit ici directement en
    Python les formules du classeur (SUMIFS sur la balance + references
    croisees RESULTAT!I44/J44 et RESULTAT!I52/J52) pour les colonnes G (N)
    et H (N-1), seules calculables a partir de la balance. I/J/K (N-2 a
    N-4) ainsi que les lignes 12-16/24-25/27-28 restent a saisie manuelle,
    comme dans le classeur source. Les lignes TOTAL (10, 17, 23, 26)
    sont sommees sur les 5 colonnes (G a K), manuel compris."""
    raw_manual = (manual or {}).get("NOTE 31", {})
    SUMIFS_ = ce.make_sumifs(balN, balN1 or [])

    def sf(table, field, lo, hi):
        return SUMIFS_(table, field, ">=", lo, "<", hi)

    def ca_ht(table):
        total = 0.0
        for lo, hi in [(70100, 70200), (70200, 70500), (70500, 70700), (70700, 70800)]:
            total += sf(table, "BS_Credit", lo, hi) - sf(table, "BS_Debit", lo, hi)
        return total

    def rao(table, resultat_key):
        adj = 0.0
        for lo, hi in [(79100, 79200), (79800, 80000), (68100, 68200),
                       (69100, 69200), (79700, 79800), (69700, 69800)]:
            adj += sf(table, "BS_Credit", lo, hi) - sf(table, "BS_Debit", lo, hi)
        return ce._num((resultat or {}).get(resultat_key)) - adj

    computed = {
        "G11": sf("BalanceN", "BS_Credit", 10100, 10200),
        "H11": sf("BalanceN1", "BS_Credit", 10100, 10200),
        "G18": ca_ht("BalanceN"),
        "H18": ca_ht("BalanceN1"),
        "G19": rao("BalanceN", "I44"),
        "H19": rao("BalanceN1", "J44"),
        "G20": -sf("BalanceN", "BS_Credit", 87000, 88000) + sf("BalanceN", "BS_Debit", 87000, 88000),
        "H20": -sf("BalanceN1", "BS_Credit", 87000, 88000) + sf("BalanceN1", "BS_Debit", 87000, 88000),
        "G21": -sf("BalanceN", "BS_Credit", 89000, 90000) + sf("BalanceN", "BS_Debit", 89000, 90000),
        "H21": -sf("BalanceN1", "BS_Credit", 89000, 90000) + sf("BalanceN1", "BS_Debit", 89000, 90000),
        "G22": ce._num((resultat or {}).get("I52")),
        "H22": ce._num((resultat or {}).get("J52")),
        "G29": sf("BalanceN", "BS_Debit", 66100, 66400),
        "H29": sf("BalanceN1", "BS_Debit", 66100, 66400),
        "G30": sf("BalanceN", "BS_Debit", 66400, 66500) + sf("BalanceN", "BS_Debit", 66800, 66900),
        "H30": sf("BalanceN1", "BS_Debit", 66400, 66500) + sf("BalanceN1", "BS_Debit", 66800, 66900),
        "G31": sf("BalanceN", "BS_Debit", 66700, 66800),
        "H31": sf("BalanceN1", "BS_Debit", 66700, 66800),
    }

    def cell_num(col, row):
        coord = "%s%d" % (col, row)
        if coord in computed:
            return ce._num(computed[coord])
        return ce._num(raw_manual.get(coord))

    for col in NOTE31_COLS:
        computed["%s10" % col] = sum(cell_num(col, r) for r in range(11, 17))
        computed["%s17" % col] = sum(cell_num(col, r) for r in range(18, 23))
        computed["%s23" % col] = sum(cell_num(col, r) for r in range(24, 26))
        computed["%s26" % col] = sum(cell_num(col, r) for r in range(27, 32))

    rows = []
    for row, label, is_total in NOTE31_LINES:
        vals = {}
        manual_cols = []
        for col in NOTE31_COLS:
            coord = "%s%d" % (col, row)
            if coord in computed:
                vals[col] = computed[coord]
            else:
                v = raw_manual.get(coord, "")
                vals[col] = v
                manual_cols.append(col)
        rows.append({"row": row, "label": label, "total": is_total, "vals": vals, "manual_cols": manual_cols})
    return rows


def compute_note31(balN, balN1, manual, resultat):
    """NOTE 31 reutilise le meme mecanisme de saisie manuelle (table
    note3_manuel, formulaire note3_sheet=NOTE 31) que toutes les autres
    notes ; seule la determination de quelles cellules sont manuelles
    differe (par cellule plutot que par colonne entiere, voir ci-dessus)."""
    if not balN:
        return []
    return build_note31_table(balN, balN1, manual, resultat)


# --------------------------------------------------------------- NOTE 34 ---
# FICHE DE SYNTHESE DES PRINCIPAUX INDICATEURS FINANCIERS : feuille de
# references croisees pure (BILAN/RESULTAT/TFT), sans aucune cellule a
# saisie manuelle dans le classeur d'origine — la seule note de ce type
# parmi toutes les notes annexes. Plutot que de transpiler ses formules
# (references croisees + formules matricielles vers la feuille "Table TFT"
# via des plages nommees), on les reimplemente directement en Python a
# partir des caches BILAN/RESULTAT/TFT deja calcules par l'application (la
# meme demarche que celle utilisee pour NOTE 3D/NOTE 21 — formules
# dynamiques traitees specialement) : plus simple et plus sur que d'etendre
# le moteur de calcul generique pour un cas unique (references nommees vers
# une feuille de detail TFTN/TFTN1, formules matricielles).
NOTE34_LINES = [
    (11, "Chiffre d'affaires", False, "pct"),
    (12, "Marge commerciale", False, "pct"),
    (13, "Valeur ajoutée", False, "pct"),
    (14, "Excédent brut d'exploitation (EBE)", False, "pct"),
    (15, "Résultat d'exploitation", False, "pct"),
    (16, "Résultat financier", False, "pct"),
    (17, "Résultat des activités ordinaires", False, "pct"),
    (18, "Résultat hors activités ordinaires", False, "pct"),
    (19, "Résultat net", False, "pct"),
    (21, "Excédent brut d'exploitation (EBE)", False, None),
    (22, "+ Valeurs comptables des cessions courantes d'immobilisation (compte 654)", False, None),
    (23, "- Produits des cessions courantes d'immobilisation (compte 754)", False, None),
    (24, "= CAPACITE D'AUTOFINANCEMENT D'EXPLOITATION", True, "pct"),
    (25, "+ Revenus financiers", False, None),
    (26, "+ Gains de change financiers", False, None),
    (27, "+ Transferts de charges financières", False, None),
    (28, "+ Produits HAO", False, None),
    (29, "+ Transferts de charges HAO", False, None),
    (30, "- Frais financiers", False, None),
    (31, "- Pertes de change financières", False, None),
    (32, "- Charges HAO", False, None),
    (33, "- Participations", False, None),
    (34, "- Impôts sur les résultats", False, None),
    (35, "= CAPACITE D'AUTOFINANCEMENT GLOBALE (C.A.F.G.)", True, "pct"),
    (36, "- Distributions de dividendes opérées durant l'exercice", False, "pct"),
    (37, "= AUTOFINANCEMENT", True, "pct"),
    (39, "Rentabilité économique = Résultat d'exploitation (a)/Capitaux propres + dettes financières", False, "points"),
    (40, "Rentabilité financière = Résultat net/Capitaux propres", False, "points"),
    (42, "+ Capitaux propres et ressources assimilées", False, "pct"),
    (43, "+ Dettes financières et autres ressources assimilées (b)", False, "pct"),
    (44, "= ressources stables", True, "pct"),
    (45, "- Actif immobilisé (b)", False, "pct"),
    (46, "= FONDS DE ROULEMENT (1)", True, "pct"),
    (47, "+ Actif circulant d'exploitation (b)", False, "pct"),
    (48, "- Passif circulant d'exploitation (b)", False, "pct"),
    (49, "= BESOIN DE FINANCEMENT D'EXPLOITATION (2)", True, "pct"),
    (50, "+ Actif circulant HAO (b)", False, "pct"),
    (51, "- Passif circulant HAO (b)", False, "pct"),
    (52, "= BESOIN DE FINANCEMENT HAO (3)", True, "pct"),
    (53, "BESOIN DE FINANCEMENT GLOBAL (4) = (2) + (3)", True, "pct"),
    (54, "TRESORERIE NETTE (5) = (1) - (4)", True, "pct"),
    (55, "CONTRÔLE : TRESORERIE NETTE = (TRESORERIE - ACTIF) - (TRESORERIE - PASSIF)", True, "pct"),
    (57, "+ Flux de trésorerie des activités opérationnelles", False, "pct"),
    (58, "- Flux de trésorerie des activités d'investissement", False, "pct"),
    (59, "+ Flux de trésorerie des activités de financement", False, "pct"),
    (60, "= VARIATION de LA TRESORERIE NETTE de LA PERIODE", True, "pct"),
    (62, "Endettement financier brut (Dettes financières* + Trésorerie - passif)", False, "pct"),
    (63, "- Trésorerie - actif", False, "pct"),
    (64, "= ENDETTEMENT FINANCIER NET", True, "pct"),
]


def _note34_pct(f, g):
    if g:
        return (f - g) / g
    if f:
        return 1.0 if f > 0 else -1.0
    return ""


def _note34_points(f, g):
    fv = f if isinstance(f, (int, float)) else 0
    gv = g if isinstance(g, (int, float)) else 0
    return "%d points" % round(100 * (fv - gv))


def _note34_iferror_div(num, den):
    try:
        if not den:
            return ""
        return num / den
    except Exception:
        return ""


def compute_note34(bilan, resultat, tft, balN, balN1, tftn, tftn1):
    if not balN:
        return []

    def b(coord):
        return ce._num(bilan.get(coord))

    def r(coord):
        return ce._num(resultat.get(coord))

    def t(coord):
        return ce._num(tft.get(coord))

    def s(rows, lo, hi, field):
        total = 0.0
        for row in rows or []:
            if lo <= row.get("table", 0) < hi:
                total += row.get(field, 0) or 0
        return total

    def sn(lo, hi, field):
        return s(balN, lo, hi, field)

    def sn1(lo, hi, field):
        return s(balN1, lo, hi, field)

    named = ce.tft_named_split(tftn, tftn1)
    out = {}

    for row, cf, cg, div in [
        (11, "I18", "J18", 1000), (12, "I14", "J14", 1000), (13, "I32", "J32", 1000),
        (14, "I34", "J34", 1000), (15, "I37", "J37", 1000), (16, "I43", "J43", 1000),
        (17, "I44", "J44", 1000), (18, "I49", "J49", 1000), (19, "I52", "J52", 1000),
    ]:
        out["F%d" % row] = r(cf) / div
        out["G%d" % row] = r(cg) / div

    out["F21"], out["G21"] = out["F14"], out["G14"]
    out["F22"] = sn(65400, 65500, "BS_Debit")
    out["G22"] = sn1(65400, 65500, "BS_Debit")
    out["F23"] = -sn(75400, 75500, "BS_Credit")
    out["G23"] = -sn1(75400, 75500, "BS_Credit")
    out["F24"] = out["F21"] + out["F22"] - out["F23"]
    out["G24"] = out["G21"] + out["G22"] - out["G23"]

    out["F25"] = (sn(77000, 78000, "BS_Credit") - sn(77000, 78000, "BS_Debit")
                  - (sn(77600, 77700, "BS_Credit") - sn(77600, 77800, "BS_Debit"))) / 1000
    out["G25"] = (sn1(77000, 78000, "BS_Credit") - sn1(77000, 78000, "BS_Debit")
                  - (sn1(77600, 77700, "BS_Credit") - sn1(77600, 77800, "BS_Debit"))) / 1000
    out["F26"] = (sn(77600, 77700, "BS_Credit") - sn(77600, 77800, "BS_Debit")) / 1000
    out["G26"] = (sn1(77600, 77700, "BS_Credit") - sn1(77600, 77800, "BS_Debit")) / 1000
    out["F27"] = (sn(78700, 78800, "BS_Credit") - sn(78700, 78800, "BS_Debit")) / 1000
    out["G27"] = (sn1(78700, 78800, "BS_Credit") - sn1(78700, 78800, "BS_Debit")) / 1000
    out["F28"] = (sn(84000, 85000, "BS_Credit") - sn(84000, 85000, "BS_Debit")
                  - (sn(84800, 84900, "BS_Credit") - sn(84800, 84900, "BS_Debit"))
                  + sn(88000, 89000, "BS_Credit") - sn(88000, 89000, "BS_Debit")) / 1000
    out["G28"] = (sn1(84000, 85000, "BS_Credit") - sn1(84000, 85000, "BS_Debit")
                  - (sn1(84800, 84900, "BS_Credit") - sn1(84800, 84900, "BS_Debit"))
                  + sn1(88000, 89000, "BS_Credit") - sn1(88000, 89000, "BS_Debit")) / 1000
    out["F29"] = sn(84800, 84900, "BS_Credit") - sn(84800, 84900, "BS_Debit")
    out["G29"] = sn1(84800, 84900, "BS_Credit") - sn1(84800, 84900, "BS_Debit")
    out["F30"] = (sn(67000, 68000, "BS_Credit") - sn(67000, 68000, "BS_Debit")
                  - (sn(67600, 67700, "BS_Credit") - sn(67600, 67700, "BS_Debit"))) / 1000
    out["G30"] = (sn1(67000, 68000, "BS_Credit") - sn1(67000, 68000, "BS_Debit")
                  - (sn1(67600, 67700, "BS_Credit") - sn1(67600, 67700, "BS_Debit"))) / 1000
    out["F31"] = (sn(67600, 67700, "BS_Credit") - sn(67600, 67700, "BS_Debit")) / 1000
    out["G31"] = (sn1(67600, 67700, "BS_Credit") - sn1(67600, 67700, "BS_Debit")) / 1000
    out["F32"] = (sn(83000, 84000, "BS_Debit") - sn(83000, 84000, "BS_Credit")) / 1000
    out["G32"] = (sn1(83000, 84000, "BS_Debit") - sn1(83000, 84000, "BS_Credit")) / 1000
    out["F33"] = (sn(87000, 88000, "BS_Credit") - sn(87000, 88000, "BS_Debit")) / 1000
    out["G33"] = (sn1(87000, 88000, "BS_Credit") - sn1(87000, 88000, "BS_Debit")) / 1000
    out["F34"] = (sn(89000, 90000, "BS_Credit") - sn(89000, 90000, "BS_Debit")) / 1000
    out["G34"] = (sn1(89000, 90000, "BS_Credit") - sn1(89000, 90000, "BS_Debit")) / 1000

    out["F35"] = sum(out["F%d" % i] for i in range(24, 35))
    out["G35"] = sum(out["G%d" % i] for i in range(24, 35))

    out["F36"] = t("I31") / 1000
    out["G36"] = t("J31") / 1000
    out["F37"] = out["F35"] + out["F36"]
    out["G37"] = out["G35"] + out["G36"]

    TAUX_IS = 0.25  # Sommaire!M43 dans le classeur d'origine (valeur fixe, non éditable)
    out["F39"] = _note34_iferror_div(r("I37") * (1 - TAUX_IS), b("M21") + b("M25"))
    out["G39"] = _note34_iferror_div(r("J37") * (1 - TAUX_IS), b("N21") + b("N25"))
    out["F40"] = _note34_iferror_div(out["F19"], b("M21"))
    out["G40"] = _note34_iferror_div(out["G19"], b("N21"))

    out["F42"] = b("M21") / 1000
    out["G42"] = b("N21") / 1000
    out["F43"] = (b("M25") + sn(47940, 47950, "BS_Credit") - sn(47840, 47850, "BS_Debit")) / 1000
    out["G43"] = (b("N25") + sn1(47940, 47950, "BS_Credit") - sn1(47840, 47850, "BS_Debit")) / 1000
    out["F44"] = out["F42"] + out["F43"]
    out["G44"] = out["G42"] + out["G43"]
    out["F45"] = -b("H26") / 1000
    out["G45"] = -b("I26") / 1000
    out["F46"] = out["F44"] + out["F45"]
    out["G46"] = out["G44"] + out["G45"]

    out["F47"] = (b("H28") + b("H29") + named["ECEN"]) / 1000
    out["G47"] = (b("I28") + b("I29") + named["ECN"]) / 1000
    out["F48"] = (-b("M28") - b("M29") - b("M30") - b("M31") - b("M32") - named["EPN"]) / 1000
    out["G48"] = (-b("N28") - b("N29") - b("N30") - b("N31") - b("N32") - named["EPA"]) / 1000
    out["F49"] = out["F47"] + out["F48"]
    out["G49"] = out["G47"] + out["G48"]
    out["F50"] = (b("H27") + named["ECHN"]) / 1000
    out["G50"] = (b("I27") + named["ECH"]) / 1000
    out["F51"] = (-b("M27") - named["EPH"]) / 1000
    out["G51"] = (-b("N27") - named["EPB"]) / 1000
    out["F52"] = out["F50"] + out["F51"]
    out["G52"] = out["G50"] + out["G51"]
    out["F53"] = out["F49"] + out["F52"]
    out["G53"] = out["G49"] + out["G52"]
    out["F54"] = out["F46"] - out["F53"]
    out["G54"] = out["G46"] - out["G53"]
    out["F55"] = (b("H37") - b("M37")) / 1000
    out["G55"] = (b("I37") - b("N37")) / 1000

    out["F57"] = t("I19") / 1000
    out["G57"] = t("J19") / 1000
    out["F58"] = t("I26") / 1000
    out["G58"] = t("J26") / 1000
    out["F59"] = t("I38") / 1000
    out["G59"] = t("J38") / 1000
    out["F60"] = out["F57"] + out["F58"] + out["F59"]
    out["G60"] = out["G57"] + out["G58"] + out["G59"]

    out["F62"] = (b("M22") + b("M23") + b("M37")) / 1000
    out["G62"] = (b("N22") + b("N23") + b("N37")) / 1000
    out["F63"] = -b("H37") / 1000
    out["G63"] = -b("I37") / 1000
    out["F64"] = out["F62"] + out["F63"]
    out["G64"] = out["G62"] + out["G63"]

    for row, _label, _total, kind in NOTE34_LINES:
        f, g = out.get("F%d" % row), out.get("G%d" % row)
        if kind == "pct":
            out["H%d" % row] = _note34_pct(f, g)
        elif kind == "points":
            out["H%d" % row] = _note34_points(f, g)

    return build_note34_rows(out)


def build_note34_rows(out):
    rows = []
    for row, label, is_total, kind in NOTE34_LINES:
        rows.append({
            "row": row, "label": label, "total": is_total, "kind": kind,
            "F": out.get("F%d" % row), "G": out.get("G%d" % row), "H": out.get("H%d" % row),
        })
    return rows


def compute_note3(balN, manual):
    if not balN:
        return {}, {}, {}, {}, {}
    caches = ce.compute_workbook(
        ["NOTE 3A", "NOTE 3C", "NOTE 3C BIS", "NOTE 3D", "NOTE 3B"],
        balN, balN, manual=manual,
    )
    note3a = build_note3_table(caches.get("NOTE 3A", {}), NOTE3A_LINES, NOTE3A_COLS)
    note3c = build_note3_table(caches.get("NOTE 3C", {}), NOTE3C_LINES, NOTE3C_COLS)
    note3cbis = build_note3_table(caches.get("NOTE 3C BIS", {}), NOTE3CBIS_LINES, NOTE3CBIS_COLS)
    note3d = build_note3_table(caches.get("NOTE 3D", {}), NOTE3D_LINES, NOTE3D_COLS)
    note3b = build_note3_table(caches.get("NOTE 3B", {}), NOTE3B_LINES, NOTE3B_COLS)
    return note3a, note3c, note3cbis, note3d, note3b


NOTE3E_COLS = [
    ("F", "Montants en coûts historiques"),
    ("G", "Montant réévalués"),
    ("H", "Ecarts de réévaluation"),
    ("I", "Amortissements supplémentaires"),
]


def compute_note3e(manual, note_texte):
    """NOTE 3E — INFORMATIONS SUR LES REEVALUATIONS EFFECTUEES PAR L'ENTITE.

    Dans le classeur Excel : ligne 11 = UNE ligne de detail masquee
    ("Eléments réévalués par poste du bilan"), ligne 12 = TOTAL GENERAL,
    self-referentiel via INDIRECT/ADDRESS (meme principe que NOTE 21/30/32/33).
    Ici, transformee en bloc a lignes dynamiques ("+ Ajouter une ligne"), une
    ligne par poste du bilan reevalue. S'ajoutent les champs hors-tableau du
    classeur : 3 zones de texte libre (nature et date des reevaluations,
    methode de reevaluation utilisee, traitement fiscal de l'ecart) et un
    montant manuel (ecart de reevaluation incorpore au capital, A17/H17)."""
    raw = (manual or {}).get("NOTE 3E", {})
    texte = (note_texte or {}).get("NOTE 3E", {})
    n = int(ce._num(raw.get("_N_REEVAL", 1))) or 1
    n = max(n, 1)
    cols = NOTE3E_COLS
    rows = []
    totals = {col: 0.0 for col, _label in cols}
    for i in range(n):
        vals = {col: raw.get("REEVAL_%s_%d" % (col, i), "") for col, _label in cols}
        for col, _label in cols:
            totals[col] += ce._num(vals[col])
        rows.append({
            "idx": i,
            "designation": texte.get("reeval_poste_%d" % i, ""),
            "vals": vals,
        })
    return {
        "cols": cols, "rows": rows, "totals": totals, "n": n,
        "nature_date": texte.get("nature_date", ""),
        "methode": texte.get("methode", ""),
        "traitement_fiscal": texte.get("traitement_fiscal", ""),
        "montant_capital": raw.get("MONTANT_CAPITAL", ""),
    }


def compute_notes_lot_a(balN, balN1, manual):
    """NOTE 4 a 11 : utilisent BalanceN ET BalanceN1 (colonne Année N-1), a
    la difference de la famille NOTE 3 (mouvements N uniquement). NOTE 5
    comporte deux tableaux distincts dans le classeur source (ACTIF
    CIRCULANT HAO et DETTES CIRCULANTES HAO) : on les regroupe sous une
    seule carte par feuille, comme pour le Lot D (voir compute_notes_lot_d)."""
    sheets = list(dict.fromkeys(name for name, _, _, _ in NOTES_LOT_A))
    caches = ce.compute_workbook(sheets, balN, balN1, manual=manual, row_range=(1, 40)) if balN else {}
    groups = {}
    order = []
    for name, lines, cols, title in NOTES_LOT_A:
        if name not in groups:
            groups[name] = []
            order.append(name)
        groups[name].append({
            "title": title,
            "cols": cols,
            "rows": build_note3_table(caches.get(name, {}), lines, cols) if balN else [],
        })
    return [{"sheet": s, "tables": groups[s]} for s in order]


def _inject_pct_column(rows, n_col, n1_col, pct_col):
    """Ajoute/recalcule une colonne de variation en % a partir de deux
    colonnes deja presentes (memes formules IFERROR que le classeur :
    =(F-G)/G, ou +-1 si G=0 et F<>0). Utilise pour les feuilles ou cette
    colonne n'existe pas dans le classeur source (ex. NOTE 14)."""
    for row in rows:
        f, g = row["vals"].get(n_col), row["vals"].get(n1_col)
        try:
            f = float(f) if f not in (None, "") else 0.0
        except (TypeError, ValueError):
            f = 0.0
        try:
            g = float(g) if g not in (None, "") else 0.0
        except (TypeError, ValueError):
            g = 0.0
        if g:
            row["vals"][pct_col] = (f - g) / g
        elif f:
            row["vals"][pct_col] = 1.0 if f > 0 else -1.0
        else:
            row["vals"][pct_col] = ""
    return rows


def compute_notes_lot_b(balN, balN1, manual):
    """NOTE 14, 15A, 16A, 17-20 : capitaux propres / dettes financieres et
    circulantes. Comme NOTE 4-11, utilisent BalanceN ET BalanceN1."""
    if not balN:
        return {name: [] for name, _, _, _ in NOTES_LOT_B}
    sheets = [name for name, _, _, _ in NOTES_LOT_B]
    caches = ce.compute_workbook(sheets, balN, balN1, manual=manual, row_range=(1, 45))
    out = {}
    for name, lines, cols, _title in NOTES_LOT_B:
        out[name] = build_note3_table(caches.get(name, {}), lines, cols)
    _inject_pct_column(out["NOTE 14"], "F", "G", "I")
    return out


def compute_notes_lot_c(balN, balN1, manual):
    """NOTE 22-26, 27A, 28, 29 : achats, charges par nature, charges de
    personnel, provisions, charges et revenus financiers. Comme Lot A/B,
    utilisent BalanceN ET BalanceN1. (NOTE 21 a sa propre fonction, voir
    compute_note21, en raison de sa ligne 27 a detail dynamique.)"""
    if not balN:
        return {name: [] for name, _, _, _ in NOTES_LOT_C}
    sheets = [name for name, _, _, _ in NOTES_LOT_C]
    caches = ce.compute_workbook(sheets, balN, balN1, manual=manual, row_range=(1, 50))
    out = {}
    for name, lines, cols, _title in NOTES_LOT_C:
        out[name] = build_note3_table(caches.get(name, {}), lines, cols)
    return out


def compute_note21(balN, balN1, manual, note_texte):
    """NOTE 21 — CHIFFRE D'AFFAIRES ET AUTRES PRODUITS.

    Cellules en jaune dans le classeur Excel (saisie manuelle car non
    deductibles de la balance) : F10/G10, F16/G16, F22/G22 (ventes hors
    Etat partie/Region par categorie) et F30/G30, F31/G31, F32/G32
    (Production immobilisée, Subventions d'exploitation, Autres produits —
    aucune formule dans le classeur source).

    Ligne 27 (Produits accessoires à détailler par nature d'activité
    économique) : dans Excel, F27/G27 = SUM(...) sur UNE ligne de detail
    masquee (28) via INDIRECT/ADDRESS/SUBSTITUTE — meme principe self-
    referentiel que NOTE 3E/30/32/33. Ici, transformee en bloc a lignes
    dynamiques ("+ Ajouter une ligne") ; le total (F27/G27) est reinjecte
    comme saisie manuelle synthetique avant le calcul du reste du tableau
    (F29 = F14+F20+F26+F27 etc. suit alors la formule Excel normalement)."""
    raw = (manual or {}).get("NOTE 21", {}) if manual else {}
    texte = (note_texte or {}).get("NOTE 21", {}) if note_texte else {}

    n = int(ce._num(raw.get("_N_PA", 1))) or 1
    n = max(n, 1)
    pa_rows = []
    f_sum = 0.0
    g_sum = 0.0
    for i in range(n):
        f_val = raw.get("PA_F_%d" % i, "")
        g_val = raw.get("PA_G_%d" % i, "")
        f_sum += ce._num(f_val)
        g_sum += ce._num(g_val)
        pa_rows.append({
            "idx": i,
            "designation": texte.get("pa_designation_%d" % i, ""),
            "F": f_val, "G": g_val,
        })

    if not balN:
        return {
            "rows_a": [], "rows_b": [], "cols": NOTE21_COLS,
            "pa_rows": pa_rows, "pa_n": n, "pa_f": f_sum, "pa_g": g_sum,
            "pa_h": "",
        }

    manual_aug = dict(raw)
    manual_aug["F27"] = f_sum
    manual_aug["G27"] = g_sum
    # Les lignes 30 a 32 sont desormais calculees depuis la balance. Une
    # ancienne saisie manuelle resterait prioritaire sur la formule et
    # figerait un montant perime : on la neutralise.
    for _c in ("F30", "G30", "F31", "G31", "F32", "G32"):
        manual_aug.pop(_c, None)
    manual_full = dict(manual or {})
    manual_full["NOTE 21"] = manual_aug

    caches = ce.compute_workbook(["NOTE 21"], balN, balN1, manual=manual_full, row_range=(1, 40))
    c21 = caches.get("NOTE 21", {})
    rows_a = build_note3_table(c21, NOTE21_LINES_A, NOTE21_COLS)
    rows_b = build_note3_table(c21, NOTE21_LINES_B, NOTE21_COLS)
    pa_h = c21.get("H27", "")
    return {
        "rows_a": rows_a, "rows_b": rows_b, "cols": NOTE21_COLS,
        "pa_rows": pa_rows, "pa_n": n, "pa_f": f_sum, "pa_g": g_sum,
        "pa_h": pa_h,
    }


def extract_lines(cache, sheet, line_defs):
    """line_defs: list of (label, row, col_N, col_N1)"""
    out = []
    for label, row, col_n, col_n1 in line_defs:
        out.append({
            "label": label,
            "n": cache.get("%s%d" % (col_n, row)),
            "n1": cache.get("%s%d" % (col_n1, row)) if col_n1 else None,
        })
    return out


def _is_total_label(label):
    """Heuristique reprenant la mise en forme du classeur Excel : les
    libellés des lignes de sous-total/total (rubriques de regroupement et
    soldes intermédiaires de gestion XA..XI) sont intégralement en
    MAJUSCULES dans le classeur source ; les lignes de détail sont en
    casse normale. Permet de reproduire le style gras des totaux sans
    dupliquer une liste séparée."""
    return label.strip().isupper()


# BILAN — ACTIF : reproduit fidèlement la disposition de la feuille BILAN
# (colonnes REF=A, ACTIF=B, NOTE=E, BRUT=F, AMORT. ET DEPREC.=G, NET N=H,
# NET N-1=I), lignes 11 à 39, vérifiées cellule par cellule via openpyxl.
BILAN_ACTIF_LINES = [
    (11, "AD", "IMMOBILISATIONS INCORPORELLES", "3"),
    (12, "AE", "Frais de développement et de prospection", ""),
    (13, "AF", "Brevets, licences, logiciels et droits similaires", ""),
    (14, "AG", "Fonds commercial et droit au bail", ""),
    (15, "AH", "Autres immobilisations incorporelles", ""),
    (16, "AI", "IMMOBILISATIONS CORPORELLES", "3"),
    (17, "AJ", "Terrains", ""),
    (18, "AK", "Bâtiments", ""),
    (19, "AL", "Aménagements, agencements et installations", ""),
    (20, "AM", "Matériel, mobilier et actifs biologiques", ""),
    (21, "AN", "Matériel de transport", ""),
    (22, "AP", "AVANCES ET ACOMPTES VERSES SUR IMMOBILISATIONS", "3"),
    (23, "AQ", "IMMOBILISATIONS FINANCIERES", "4"),
    (24, "AR", "Titres de participation", ""),
    (25, "AS", "Autres immobilisations financières", ""),
    (26, "AZ", "TOTAL ACTIF IMMOBILISE", ""),
    (27, "BA", "ACTIF CIRCULANT HAO", "5"),
    (28, "BB", "STOCKS ET ENCOURS", "6"),
    (29, "BG", "CREANCES ET EMPLOIS ASSIMILES", ""),
    (30, "BH", "Fournisseurs avances versées", "17"),
    (31, "BI", "Clients", "7"),
    (32, "BJ", "Autres créances", "8"),
    (33, "BK", "TOTAL ACTIF CIRCULANT", ""),
    (34, "BQ", "Titres de placement", "9"),
    (35, "BR", "Valeurs à encaisser", "10"),
    (36, "BS", "Banques, chèques postaux, caisse et assimilés", "11"),
    (37, "BT", "TOTAL TRESORERIE-ACTIF", ""),
    (38, "BU", "Ecart de conversion-Actif", "12"),
    (39, "BZ", "TOTAL GENERAL", ""),
]

# BILAN — PASSIF : colonnes REF=J, PASSIF=K, NOTE=L, NET N=M, NET N-1=N.
BILAN_PASSIF_LINES = [
    (11, "CA", "Capital", "13"),
    (12, "CB", "Apporteurs capital non appelé (-)", "13"),
    (13, "CD", "Primes liées au capital social", "14"),
    (14, "CE", "Ecarts de réévaluation", "3e"),
    (15, "CF", "Réserves indisponibles", "14"),
    (16, "CG", "Réserves libres", "14"),
    (17, "CH", "Report à nouveau (+ ou -)", "14"),
    (18, "CJ", "Résultat net de l'exercice (bénéfice + ou perte -)", ""),
    (19, "CL", "Subventions d'investissement", "15"),
    (20, "CM", "Provisions réglementées", "15"),
    (21, "CP", "TOTAL CAPITAUX PROPRES ET RESSOURCES ASSIMILEES", ""),
    (22, "DA", "Emprunts et dettes financières diverses", "16"),
    (23, "DB", "Dettes de location-acquisition", "16"),
    (24, "DC", "Provisions pour risques et charges", "16"),
    (25, "DD", "TOTAL DETTES FINANCIERES ET RESSOURCES ASSIMILEES", ""),
    (26, "DF", "TOTAL RESSOURCES STABLES", ""),
    (27, "DH", "Dettes circulantes HAO", "5"),
    (28, "DI", "Clients, avances reçues", "7"),
    (29, "DJ", "Fournisseurs d'exploitation", "17"),
    (30, "DK", "Dettes fiscales et sociales", "18"),
    (31, "DM", "Autres dettes", "19"),
    (32, "DN", "Provisions pour risques et charges à court terme", "19"),
    (33, "DP", "TOTAL PASSIF CIRCULANT", ""),
    (35, "DQ", "Banques, crédits d'escompte", "20"),
    (36, "DR", "Banques, établissements financiers et crédits de trésorerie", "20"),
    (37, "DT", "TOTAL TRESORERIE-PASSIF", ""),
    (38, "DV", "Ecart de conversion-Passif", "12"),
    (39, "DZ", "TOTAL GENERAL", ""),
]

# COMPTE DE RESULTAT : colonnes REF=A, LIBELLES=B, NOTE=H, EXERCICE N=I,
# EXERCICE N-1=J, lignes 11 à 52 (soldes intermédiaires de gestion XA..XI
# inclus).
RESULTAT_LINES = [
    (11, "TA", "Ventes de marchandises", "21"),
    (12, "RA", "Achats de marchandises", "22"),
    (13, "RB", "Variation de stocks de marchandises", "6"),
    (14, "XA", "MARGE COMMERCIALE (Somme TA à RB)", ""),
    (15, "TB", "Ventes de produits fabriqués", "21"),
    (16, "TC", "Travaux, services vendus", "21"),
    (17, "TD", "Produits accessoires", "21"),
    (18, "XB", "CHIFFRE D'AFFAIRES (A + B + C + D)", ""),
    (19, "TE", "Production stockée (ou déstockage)", "6"),
    (20, "TF", "Production immobilisée", "21"),
    (21, "TG", "Subventions d'exploitation", "21"),
    (22, "TH", "Autres produits", "21"),
    (23, "TI", "Transferts de charges d'exploitation", "12"),
    (24, "RC", "Achats de matières premières et fournitures liées", "22"),
    (25, "RD", "Variation de stocks de matières premières et fournitures liées", "6"),
    (26, "RE", "Autres achats", "22"),
    (27, "RF", "Variation de stocks d'autres approvisionnements", "6"),
    (28, "RG", "Transports", "23"),
    (29, "RH", "Services extérieurs", "24"),
    (30, "RI", "Impôts et taxes", "25"),
    (31, "RJ", "Autres charges", "26"),
    (32, "XC", "VALEUR AJOUTEE (XB +RA+RB) + (somme TE à RJ)", ""),
    (33, "RK", "Charges de personnel", "27"),
    (34, "XD", "EXCEDENT BRUT D'EXPLOITATION (XC+RK)", ""),
    (35, "TJ", "Reprises d'amortissements, provisions et dépréciations", "28"),
    (36, "RL", "Dotations aux amortissements, aux provisions et dépréciations", "3C&28"),
    (37, "XE", "RESULTAT D'EXPLOITATION (XD+TJ+RL)", ""),
    (38, "TK", "Revenus financiers et assimilés", "29"),
    (39, "TL", "Reprises de provisions et dépréciations financières", "28"),
    (40, "TM", "Transferts de charges financières", "12"),
    (41, "RM", "Frais financiers et charges assimilées", "29"),
    (42, "RN", "Dotations aux provisions et aux dépréciations financières", "3C&28"),
    (43, "XF", "RESULTAT FINANCIER (somme TK à RN)", ""),
    (44, "XG", "RESULTAT DES ACTIVITES ORDINAIRES (XE+XF)", ""),
    (45, "TN", "Produits des cessions d'immobilisations", "3D"),
    (46, "TO", "Autres Produits HAO", "30"),
    (47, "RO", "Valeurs comptables des cessions d'immobilisations", "3D"),
    (48, "RP", "Autres Charges HAO", "30"),
    (49, "XH", "RESULTAT HORS ACTIVITES ORDINAIRES (somme TN à RP)", ""),
    (50, "RQ", "Participation des travailleurs", "30"),
    (51, "RS", "Impôts sur le résultat", "37"),
    (52, "XI", "RESULTAT NET (XG+XH+RQ+RS)", ""),
]


def extract_bilan_actif(cache):
    out = []
    for row, ref, label, note in BILAN_ACTIF_LINES:
        out.append({
            "ref": ref, "label": label, "note": note,
            "total": _is_total_label(label),
            "brut": cache.get("F%d" % row),
            "amort": cache.get("G%d" % row),
            "net": cache.get("H%d" % row),
            "net1": cache.get("I%d" % row),
        })
    return out


def extract_bilan_passif(cache):
    out = []
    for row, ref, label, note in BILAN_PASSIF_LINES:
        out.append({
            "ref": ref, "label": label, "note": note,
            "total": _is_total_label(label),
            "net": cache.get("M%d" % row),
            "net1": cache.get("N%d" % row),
        })
    return out


def extract_resultat_full(cache):
    out = []
    for row, ref, label, note in RESULTAT_LINES:
        out.append({
            "ref": ref, "label": label, "note": note,
            "total": _is_total_label(label),
            "n": cache.get("I%d" % row),
            "n1": cache.get("J%d" % row),
        })
    return out


# ----------------------------------------------------------------- views --

def view_login(req, conn):
    error = None
    if req.method == "POST":
        email = req.form.get("email", "").strip().lower()
        password = req.form.get("password", "")
        row = conn.execute("SELECT * FROM users WHERE lower(email)=?", (email,)).fetchone()
        if row and db.verify_password(password, row["password_hash"]):
            if dict(row).get("disabled"):
                error = "Compte désactivé. Contactez l'administrateur."
            else:
                token = db.create_session(conn, row["id"])
                if dict(row).get("is_default"):
                    dest = "/setup-account"
                elif row["role"] == "admin":
                    dest = "/admin"
                elif row["role"] == "gestionnaire":
                    dest = "/gestionnaire"
                else:
                    # Un utilisateur suivant plusieurs clients doit arriver sur
                    # la page de choix, pas sur l'un d'eux au hasard. La
                    # colonne client_id ne connait que le premier rattachement,
                    # et vaut NULL pour un compte cree en multi-dossiers.
                    dest = destination_client(conn, row)
                return redirect(dest, set_cookie=token)
        if not error:
            error = "Identifiants invalides."
    return Response(render("login.html", error=error))
def view_setup_account(req, conn, user):
    """Première connexion avec un compte par défaut : forcer le changement de credentials."""
    is_def = dict(user).get("is_default", 0)
    if not is_def:
        if user["role"] in ("admin", "gestionnaire"):
            return redirect("/admin")
        return redirect(destination_client(conn, user))
    error = None
    if req.method == "POST":
        new_email    = req.form.get("email", "").strip().lower()
        new_password = req.form.get("new_password", "")
        confirm      = req.form.get("confirm_password", "")
        if not new_email:
            error = "L'email ne peut pas être vide."
        elif not new_password:
            error = "Vous devez définir un mot de passe."
        elif len(new_password) < 6:
            error = "Le mot de passe doit contenir au moins 6 caractères."
        elif new_password != confirm:
            error = "La confirmation ne correspond pas."
        else:
            existing = conn.execute(
                "SELECT id FROM users WHERE lower(email)=? AND id<>?", (new_email, user["id"])
            ).fetchone()
            if existing:
                error = "Cet email est déjà utilisé par un autre compte."
            else:
                conn.execute(
                    "UPDATE users SET email=?, password_hash=?, is_default=0 WHERE id=?",
                    (new_email, db.hash_password(new_password), user["id"]),
                )
                conn.commit()
                if user["role"] in ("admin", "gestionnaire"):
                    return redirect("/admin")
                return redirect(destination_client(conn, user))
    return Response(render("setup_account.html", user=user, error=error))


def view_forgot_password(req, conn):
    reset_url = None
    info = None
    if req.method == "POST":
        email = req.form.get("email", "").strip().lower()
        row = conn.execute("SELECT * FROM users WHERE lower(email)=?", (email,)).fetchone()
        if row:
            token = db.create_reset_token(conn, row["id"])
            reset_url = "/reset-password/" + token
        info = "Lien généré." if row else "Si cet email existe, un lien a été généré."
    return Response(render("forgot_password.html", reset_url=reset_url, info=info))


def view_reset_password(req, conn, token):
    token_row = db.get_valid_reset_token(conn, token)
    error = None
    success = False
    if token_row and req.method == "POST":
        new_password = req.form.get("new_password", "")
        confirm      = req.form.get("confirm_password", "")
        if not new_password:
            error = "Le mot de passe ne peut pas être vide."
        elif len(new_password) < 6:
            error = "Le mot de passe doit contenir au moins 6 caractères."
        elif new_password != confirm:
            error = "La confirmation ne correspond pas."
        else:
            db.consume_reset_token(conn, token, new_password, token_row["user_id"])
            success = True
    return Response(render("reset_password.html",
                           invalid=(token_row is None), error=error, success=success, token=token))




def view_admin_reset_user_password(req, conn, user, target_id):
    """Réinitialisation du mot de passe d'un utilisateur par l'admin ou le gestionnaire."""
    if user["role"] not in ("admin", "gestionnaire"):
        return Response("Accès refusé", status="403 Forbidden")
    target = conn.execute("SELECT * FROM users WHERE id=?", (target_id,)).fetchone()
    if not target:
        return Response("Utilisateur introuvable", status="404 Not Found")
    if user["role"] == "gestionnaire" and target["role"] != "client":
        return Response("Accès refusé", status="403 Forbidden")
    if target["role"] == "gestionnaire":
        back_url = "/admin/gestionnaires"
    elif target["role"] == "client" and target["client_id"]:
        back_url = "/client/%d/users" % target["client_id"]
    else:
        back_url = "/admin"
    error = None
    success = False
    if req.method == "POST":
        new_password = req.form.get("new_password", "")
        confirm      = req.form.get("confirm_password", "")
        if not new_password:
            error = "Le mot de passe ne peut pas être vide."
        elif len(new_password) < 6:
            error = "Le mot de passe doit contenir au moins 6 caractères."
        elif new_password != confirm:
            error = "La confirmation ne correspond pas."
        else:
            conn.execute(
                "UPDATE users SET password_hash=?, is_default=0 WHERE id=?",
                (db.hash_password(new_password), target_id),
            )
            conn.commit()
            success = True
    return Response(render("reset_user_password.html",
                           user=user, target_user=target,
                           back_url=back_url, error=error, success=success))


def view_admin_toggle_user(req, conn, user, target_id):
    """Désactiver / réactiver un compte gestionnaire ou client (admin uniquement)."""
    if user["role"] != "admin":
        return Response("Accès refusé", status="403 Forbidden")
    if req.method != "POST":
        return Response("Méthode non autorisée", status="405 Method Not Allowed")
    target = conn.execute("SELECT * FROM users WHERE id=?", (target_id,)).fetchone()
    if not target:
        return Response("Utilisateur introuvable", status="404 Not Found")
    if target["role"] == "admin":
        return Response("Impossible de désactiver le compte administrateur.", status="403 Forbidden")
    new_disabled = 0 if dict(target).get("disabled") else 1
    conn.execute("UPDATE users SET disabled=? WHERE id=?", (new_disabled, target_id))
    conn.commit()
    if target["role"] == "gestionnaire":
        return redirect("/admin/gestionnaires")
    if target["role"] == "client" and target["client_id"]:
        return redirect("/client/%d/users" % target["client_id"])
    return redirect("/admin")


def _revision_params(conn, client_id, client=None):
    """Parametres de revision, par ordre de priorite croissante : defauts du
    module, parametres generaux du cabinet, profil de l'Etat du dossier,
    parametres propres au client.

    Le taux normal de TVA est national : le profil pays doit primer sur le
    parametre general du cabinet, calibre sur un seul pays, mais ceder devant
    une valeur saisie expressement pour ce dossier."""
    p = dict(revision.DEFAUTS)
    generaux, propres = [], []
    try:
        for r in conn.execute(
                "SELECT client_id, cle, valeur FROM revision_parametres "
                "WHERE client_id IS NULL OR client_id=?", (client_id,)).fetchall():
            (generaux if r["client_id"] is None else propres).append((r["cle"], r["valeur"]))
    except Exception:
        pass

    def appliquer(lot):
        for cle, valeur in lot:
            try:
                p[cle] = float(valeur)
            except (TypeError, ValueError):
                p[cle] = valeur

    appliquer(generaux)
    if client is not None:
        profil = profil_pays_complet(conn, client)
        p["pays"] = profil
        p["taux_tva"] = profil.get("taux_tva")
    appliquer(propres)
    # Les controles doivent pouvoir distinguer un taux herite du referentiel
    # d'un taux saisi expressement pour ce dossier : le second engage le
    # collaborateur, le premier non.
    p["_surcharges"] = sorted({cle for cle, _ in propres})
    return p


def _revision_overrides(conn, client_id):
    try:
        rows = conn.execute(
            "SELECT cle, sens FROM client_sens_override WHERE client_id=?", (client_id,)
        ).fetchall()
        return {int(r["cle"]): r["sens"] for r in rows}
    except Exception:
        return {}


def _revision_mappings(conn, client_id, exercice_id=None):
    """Codification vue par les controles et la page de revue.

    Meme resolution que mappings_exercice : regle du client, surchargee par
    l'exception propre a l'exercice quand on en vise un. Sans exercice_id on
    ne renvoie que la regle generale."""
    try:
        out = {int(r["cle_source"]): int(r["cle_cible"]) for r in conn.execute(
            "SELECT cle_source, cle_cible FROM client_compte_mapping WHERE client_id=?",
            (client_id,)).fetchall()}
        if exercice_id is not None:
            for r in conn.execute(
                    "SELECT cle_source, cle_cible FROM exercice_compte_mapping "
                    "WHERE exercice_id=?", (exercice_id,)).fetchall():
                out[int(r["cle_source"])] = int(r["cle_cible"])
        return out
    except Exception:
        return {}


MOTIF_GEL = "gel au dépôt"


def exercice_depose(conn, exercice_id):
    """Date de depot de l'exercice, ou None s'il est encore ouvert."""
    try:
        r = conn.execute("SELECT depose_le FROM exercices WHERE id=?",
                         (exercice_id,)).fetchone()
        return (r["depose_le"] or None) if r else None
    except Exception:
        return None


def deposer_exercice(conn, exercice_id, user_id):
    """Fige la codification de l'exercice et le marque depose.

    La codification resolue au moment du depot est materialisee en exceptions
    explicites. L'exercice devient ainsi insensible aux modifications
    ulterieures de la regle du client : une liasse transmise a la DGI ne doit
    plus changer. Le motif permet de distinguer ces exceptions techniques de
    celles que le collaborateur a saisies lui-meme, et donc de les retirer
    proprement a la reouverture."""
    if exercice_depose(conn, exercice_id):
        return "Cet exercice est déjà marqué comme déposé."
    fige = 0
    for cle, cible in mappings_exercice(conn, exercice_id).items():
        cur = conn.execute(
            "SELECT 1 FROM exercice_compte_mapping WHERE exercice_id=? AND cle_source=?",
            (exercice_id, cle)).fetchone()
        if cur:
            continue
        conn.execute(
            "INSERT INTO exercice_compte_mapping "
            "(exercice_id, cle_source, cle_cible, motif, cree_par) VALUES (?,?,?,?,?)",
            (exercice_id, cle, cible, MOTIF_GEL, user_id))
        fige += 1
    conn.execute("UPDATE exercices SET depose_le=datetime('now'), depose_par=? WHERE id=?",
                 (user_id, exercice_id))
    conn.commit()
    return ("Exercice marqué comme déposé. La codification est figée : %d rattachement%s "
            "recopié%s sur l'exercice, les modifications ultérieures de la règle du client "
            "ne l'atteindront plus." % (fige, "s" if fige > 1 else "", "s" if fige > 1 else ""))


def rouvrir_exercice(conn, exercice_id):
    """Leve le depot et retire les exceptions posees par le gel.

    Les exceptions saisies a la main par le collaborateur sont conservees :
    seules celles creees automatiquement au depot sont effacees, pour que
    l'exercice retrouve exactement la regle du client."""
    if not exercice_depose(conn, exercice_id):
        return "Cet exercice n'est pas marqué comme déposé."
    n = conn.execute(
        "SELECT COUNT(*) c FROM exercice_compte_mapping WHERE exercice_id=? AND motif=?",
        (exercice_id, MOTIF_GEL)).fetchone()["c"]
    conn.execute("DELETE FROM exercice_compte_mapping WHERE exercice_id=? AND motif=?",
                 (exercice_id, MOTIF_GEL))
    conn.execute("UPDATE exercices SET depose_le=NULL, depose_par=NULL WHERE id=?",
                 (exercice_id,))
    conn.commit()
    return ("Exercice rouvert. %d rattachement%s figé%s au dépôt %s été retiré%s ; "
            "la règle du client s'applique de nouveau."
            % (n, "s" if n > 1 else "", "s" if n > 1 else "",
               "ont" if n > 1 else "a", "s" if n > 1 else ""))


def _enregistrer_mapping(conn, client_id, compte_source, compte_cible, user_id,
                        exercice_id=None):
    """Rattache un compte non reconnu a un compte du plan. Retourne un message.

    exercice_id renseigne : le rattachement ne vaut que pour cet exercice, en
    exception a la regle du client. Sinon il devient la regle generale et
    s'applique a tous les exercices, y compris anterieurs."""
    src = "".join(ch for ch in str(compte_source or "") if ch.isdigit())
    cib = "".join(ch for ch in str(compte_cible or "") if ch.isdigit())
    if not src or not cib:
        return "Numéro de compte invalide."
    cle_src = revision._key4(int((src + "00000000")[:5]))
    cle_cib = revision._key4(int((cib + "00000000")[:5]))
    sens, niveau = revision.resolve_sens(int((cib + "00000000")[:5]))
    if niveau == 0:
        return ("Le compte de régularisation %s n'existe pas non plus au plan "
                "comptable : choisissez un compte reconnu." % compte_cible)
    if exercice_id is not None:
        conn.execute(
            "INSERT INTO exercice_compte_mapping "
            "(exercice_id, cle_source, cle_cible, compte_source, cree_par) VALUES (?,?,?,?,?) "
            "ON CONFLICT(exercice_id, cle_source) DO UPDATE SET "
            "cle_cible=excluded.cle_cible, cree_par=excluded.cree_par, cree_le=datetime('now')",
            (exercice_id, cle_src, cle_cib, str(compte_source), user_id),
        )
        conn.commit()
        msg = ("Compte %s rattaché à %s (sens %s) pour CET EXERCICE seulement. "
               "Les autres exercices conservent la règle générale."
               % (compte_source, compte_cible, sens))
    else:
        conn.execute(
            "INSERT INTO client_compte_mapping "
            "(client_id, cle_source, cle_cible, compte_source, cree_par) VALUES (?,?,?,?,?) "
            "ON CONFLICT(client_id, cle_source) DO UPDATE SET "
            "cle_cible=excluded.cle_cible, cree_par=excluded.cree_par, cree_le=datetime('now')",
            (client_id, cle_src, cle_cib, str(compte_source), user_id),
        )
        conn.commit()
        msg = ("Compte %s rattaché à %s (sens %s). Le rattachement vaut pour TOUS les "
               "exercices de ce client, y compris les précédents."
               % (compte_source, compte_cible, sens))
    if str(cle_src)[0] != str(cle_cib)[0]:
        msg += (" ATTENTION : ce rattachement fait passer le compte de la classe %s "
                "à la classe %s. Le montant bascule entre le bilan et le compte de "
                "résultat." % (str(cle_src)[0], str(cle_cib)[0]))
    return msg


def lancer_revision(conn, exercice_id, exo, client):
    """Execute les controles et synchronise la table des anomalies.

    Regle intangible : une anomalie deja justifiee qui reapparait a l'identique
    conserve son statut et son commentaire. Sans cela le collaborateur refait
    son travail a chaque reimport de balance, et abandonne le module."""
    balN = load_balance(conn, exercice_id, "N")
    balN1 = load_balance(conn, exercice_id, "N1")
    tftn = load_tft_detail(conn, exercice_id, "N")
    tftn1 = load_tft_detail(conn, exercice_id, "N1")
    bilan = ce.compute_sheet("BILAN", balN, balN1) if balN else {}
    resultat = ce.compute_sheet("RESULTAT", balN, balN1) if balN else {}
    tft = ce.compute_sheet("TFT", balN, balN1, tftn, tftn1) if balN else {}
    manual = load_note3_manual(conn, exercice_id) or {}

    anomalies = revision.run_controls(
        balN, balN1, bilan, resultat, tft,
        manual=manual, textes=load_note_texte(conn, exercice_id) or {},
        client=client, exo=exo,
        sheets_raw=ce.SHEETS_RAW,
        params=_revision_params(conn, client["id"] if client else None, client),
        pays=profil_pays(client),
        overrides=_revision_overrides(conn, client["id"] if client else None),
        mappings=_revision_mappings(conn, client["id"] if client else None, exercice_id),
        notes=_notes_pour_revision(balN, balN1),
        tftn=tftn,
    )

    vues = set()
    for a in anomalies:
        cle = (a["code"], a["compte"] or "")
        vues.add(cle)
        existe = conn.execute(
            "SELECT id FROM revision_anomalies "
            "WHERE exercice_id=? AND code=? AND IFNULL(compte,'')=?",
            (exercice_id, a["code"], a["compte"] or ""),
        ).fetchone()
        if existe:
            # on rafraichit le libelle et le montant, on preserve le traitement
            # resolue remise a 0 : le constat est de nouveau d'actualite.
            conn.execute(
                "UPDATE revision_anomalies SET libelle=?, montant=?, severite=?, "
                "vu_le=datetime('now'), resolue=0, resolue_le=NULL WHERE id=?",
                (a["libelle"], a["montant"], a["severite"], existe["id"]),
            )
        else:
            conn.execute(
                "INSERT INTO revision_anomalies "
                "(exercice_id, code, famille, libelle, compte, montant, severite) "
                "VALUES (?,?,?,?,?,?,?)",
                (exercice_id, a["code"], a["famille"], a["libelle"],
                 a["compte"], a["montant"], a["severite"]),
            )
    # anomalies disparues : supprimees seulement si non traitees, sinon on les
    # bascule en "corrige" pour garder la trace du travail effectue.
    for r in conn.execute(
        "SELECT id, code, compte, statut FROM revision_anomalies WHERE exercice_id=?",
        (exercice_id,),
    ).fetchall():
        if (r["code"], r["compte"] or "") in vues:
            continue
        if r["statut"] == "traiter":
            conn.execute("DELETE FROM revision_anomalies WHERE id=?", (r["id"],))
        else:
            # Le constat ne se reproduit plus : on garde la ligne comme trace
            # du travail fait, mais on la marque resolue. Sans ce marqueur elle
            # restait affichee avec son libelle et son montant d'origine, donc
            # des chiffres perimes en face d'etats deja corriges.
            conn.execute(
                "UPDATE revision_anomalies SET statut='corrige', resolue=1, "
                "resolue_le=COALESCE(resolue_le, datetime('now')) WHERE id=?",
                (r["id"],))

    # memoire des comptes du client
    if client:
        annee = exo["annee"] if exo else None
        for r in (balN or []):
            cle = revision._key4(r.get("table", 0))
            sens, niveau = revision.resolve_sens(r.get("table", 0))
            conn.execute(
                "INSERT INTO client_comptes "
                "(client_id, cle, compte_source, sens_resolu, niveau_resolution, "
                " premier_exercice, dernier_exercice) VALUES (?,?,?,?,?,?,?) "
                "ON CONFLICT(client_id, cle) DO UPDATE SET dernier_exercice=excluded.dernier_exercice",
                (client["id"], cle, str(r.get("compte")), sens, niveau, annee, annee),
            )
    conn.commit()


NOTES_RECOUPEES = ("NOTE 3A", "NOTE 3C", "NOTE 3C BIS", "NOTE 4", "NOTE 6",
                   "NOTE 7", "NOTE 16A", "NOTE 21", "NOTE 22",
                   "NOTE 23", "NOTE 24", "NOTE 25", "NOTE 26", "NOTE 27A",
                   "NOTE 29")


def _notes_pour_revision(balN, balN1):
    """Calcule les notes dont le total se recoupe avec la balance (famille ETA)."""
    out = {}
    for feuille in NOTES_RECOUPEES:
        try:
            out[feuille] = ce.compute_sheet(feuille, balN, balN1)
        except Exception:
            pass
    return out


def _revision_detail_complet(conn, exercice_id, exo, client):
    """Rejoue les controles sans condensation, pour l'export CSV."""
    balN = load_balance(conn, exercice_id, "N")
    balN1 = load_balance(conn, exercice_id, "N1")
    tftn = load_tft_detail(conn, exercice_id, "N")
    tftn1 = load_tft_detail(conn, exercice_id, "N1")
    bilan = ce.compute_sheet("BILAN", balN, balN1) if balN else {}
    resultat = ce.compute_sheet("RESULTAT", balN, balN1) if balN else {}
    tft = ce.compute_sheet("TFT", balN, balN1, tftn, tftn1) if balN else {}
    return revision.run_controls(
        balN, balN1, bilan, resultat, tft,
        manual=load_note3_manual(conn, exercice_id) or {},
        textes=load_note_texte(conn, exercice_id) or {},
        client=client, exo=exo, sheets_raw=ce.SHEETS_RAW,
        params=_revision_params(conn, client["id"] if client else None, client),
        pays=profil_pays(client),
        overrides=_revision_overrides(conn, client["id"] if client else None),
        mappings=_revision_mappings(conn, client["id"] if client else None, exercice_id),
        notes=_notes_pour_revision(balN, balN1),
        tftn=tftn,
        condenser=False,
    )


def _col(row, nom, defaut=0):
    """Lit une colonne qui peut ne pas exister sur une base ancienne."""
    try:
        return row[nom]
    except (IndexError, KeyError):
        return defaut


def charger_anomalies(conn, exercice_id):
    return conn.execute(
        "SELECT * FROM revision_anomalies WHERE exercice_id=? "
        "ORDER BY CASE severite WHEN 'bloquant' THEN 0 WHEN 'majeur' THEN 1 "
        "WHEN 'justifier' THEN 2 ELSE 3 END, famille, code, compte",
        (exercice_id,),
    ).fetchall()


def anomalies_bloquantes(conn, exercice_id):
    """Bloquants non resolus : sert a interdire l'export XML EDI."""
    return conn.execute(
        "SELECT COUNT(*) n FROM revision_anomalies WHERE exercice_id=? "
        "AND severite='bloquant' AND statut='traiter'", (exercice_id,),
    ).fetchone()["n"]


def view_revision(req, conn, user, exercice_id):
    exo = conn.execute("SELECT * FROM exercices WHERE id=?", (exercice_id,)).fetchone()
    if not exo:
        return Response("Exercice introuvable", status="404 Not Found")
    client = conn.execute("SELECT * FROM clients WHERE id=?", (exo["client_id"],)).fetchone()
    if not user_can_access_client(user, client, conn):
        return Response("Accès refusé", status="403 Forbidden")

    message = None
    if req.method == "POST":
        if req.form.get("relancer"):
            lancer_revision(conn, exercice_id, exo, client)
            message = "Contrôles relancés. Les justifications déjà saisies ont été conservées."
        elif req.form.get("mapping_source"):
            message = _enregistrer_mapping(
                conn, client["id"],
                req.form.get("mapping_source"),
                req.form.get("mapping_cible"),
                user["id"],
                exercice_id if req.form.get("mapping_exercice") else None,
            )
            lancer_revision(conn, exercice_id, exo, client)
        elif req.form.get("anomalie_id"):
            aid = int(req.form["anomalie_id"])
            statut = req.form.get("statut", "traiter")
            commentaire = (req.form.get("commentaire") or "").strip()
            if statut in ("justifie", "ignore") and not commentaire:
                message = "Un commentaire est obligatoire pour justifier ou ignorer une anomalie."
            else:
                conn.execute(
                    "UPDATE revision_anomalies SET statut=?, commentaire=?, "
                    "traite_par=?, traite_le=datetime('now') "
                    "WHERE id=? AND exercice_id=?",
                    (statut, commentaire or None, user["id"], aid, exercice_id),
                )
                conn.commit()
                message = "Anomalie mise à jour."

    rows = charger_anomalies(conn, exercice_id)
    if not rows and req.method == "GET":
        lancer_revision(conn, exercice_id, exo, client)
        rows = charger_anomalies(conn, exercice_id)

    if req.query.get("format", [""])[0] == "csv":
        # L'export recalcule les controles SANS condensation : la page resume
        # les codes trop volumineux, mais le fichier doit contenir la liste
        # complete compte par compte, seule exploitable pour la revision.
        detail = _revision_detail_complet(conn, exercice_id, exo, client)
        traitements = {(r["code"], r["compte"] or ""): r for r in rows}
        buf = io.StringIO()
        w = csv.writer(buf, delimiter=";")
        w.writerow(["Sévérité", "Famille", "Code", "Compte", "Libellé",
                    "Montant", "Statut", "Commentaire"])
        for a in detail:
            t = traitements.get((a["code"], a["compte"] or ""))
            w.writerow([
                revision.SEVERITE_LABEL.get(a["severite"], a["severite"]),
                revision.FAMILLE_LABEL.get(a["famille"], a["famille"]),
                a["code"], a["compte"] or "", a["libelle"],
                "%.2f" % a["montant"] if a["montant"] is not None else "",
                t["statut"] if t else "traiter",
                (t["commentaire"] if t else "") or "",
            ])
        return Response(
            buf.getvalue().encode("utf-8-sig"),
            content_type="text/csv; charset=utf-8",
            headers=[("Content-Disposition",
                      'attachment; filename="revision_%s_%s.csv"'
                      % ((client["raison_sociale"] or "client")[:20].replace(" ", "_"),
                         exo["annee"]))],
        )

    f_sev = req.query.get("severite", [""])[0]
    f_statut = req.query.get("statut", [""])[0]
    visibles = [r for r in rows
                if (not f_sev or r["severite"] == f_sev)
                and (not f_statut or r["statut"] == f_statut)]

    # Les constats qui ne se reproduisent plus restent affiches comme piste
    # d'audit, mais ne comptent pas dans les compteurs : ils fausseraient la
    # lecture de l'etat d'avancement du dossier.
    synth = {"bloquant": 0, "majeur": 0, "justifier": 0, "informatif": 0}
    traitees = 0
    actives = [r for r in rows if not _col(r, "resolue")]
    for r in actives:
        synth[r["severite"]] = synth.get(r["severite"], 0) + 1
        if r["statut"] != "traiter":
            traitees += 1
    avancement = int(100.0 * traitees / len(actives)) if actives else 100
    resolues = len(rows) - len(actives)

    familles = []
    for r in visibles:
        if not familles or familles[-1]["code"] != r["famille"]:
            familles.append({"code": r["famille"],
                             "label": revision.FAMILLE_LABEL.get(r["famille"], r["famille"]),
                             "lignes": []})
        familles[-1]["lignes"].append(r)

    apres_import = req.query.get("import", [""])[0] == "1"
    return Response(render(
        "revision.html", user=user, client=client, exo=exo,
        apres_import=apres_import,
        plan_comptable=plan_comptable_options(),
        familles=familles, synthese=synth, total=len(actives), resolues=resolues,
        traitees=traitees, avancement=avancement, message=message,
        bloquants_ouverts=anomalies_bloquantes(conn, exercice_id),
        f_sev=f_sev, f_statut=f_statut,
        sev_label=revision.SEVERITE_LABEL,
    ))


def view_mes_clients(req, conn, user):
    """Page de choix pour un utilisateur rattache a plusieurs dossiers."""
    if user["role"] != "client":
        return redirect("/admin")
    ids = user_client_ids(conn, user)
    if not ids:
        return Response(render("mes_clients.html", user=user, clients=[], counts={}))
    marques = ",".join("?" * len(ids))
    clients = conn.execute(
        "SELECT * FROM clients WHERE id IN (%s) ORDER BY raison_sociale" % marques,
        tuple(sorted(ids)),
    ).fetchall()
    counts = {}
    for c in clients:
        counts[c["id"]] = conn.execute(
            "SELECT COUNT(*) n FROM exercices WHERE client_id=?", (c["id"],)
        ).fetchone()["n"]
    return Response(render("mes_clients.html", user=user, clients=clients, counts=counts))


def view_user_clients(req, conn, user, target_id):
    """Modifier les dossiers accessibles a un compte client, apres creation."""
    if user["role"] not in ("admin", "gestionnaire"):
        return Response("Accès refusé", status="403 Forbidden")
    target = conn.execute(
        "SELECT * FROM users WHERE id=? AND role='client'", (target_id,)
    ).fetchone()
    if not target:
        return Response("Utilisateur introuvable", status="404 Not Found")

    clients = _clients_visibles(conn, user)
    autorises = {c["id"] for c in clients}
    # Un gestionnaire ne peut agir que sur un compte rattache a l'un de ses
    # dossiers : sans ce garde-fou, il pourrait modifier les acces d'un compte
    # appartenant a un autre cabinet en devinant son identifiant.
    if user["role"] != "admin":
        actuels = user_client_ids(conn, target)
        if not (actuels & autorises):
            return Response("Accès refusé", status="403 Forbidden")

    error = None
    success = None
    if req.method == "POST":
        coches = set()
        for k, v in req.form.items():
            if k.startswith("acces_") and v:
                try:
                    cid = int(k[len("acces_"):])
                except ValueError:
                    continue
                if cid in autorises:
                    coches.add(cid)
        if not coches:
            error = "Sélectionnez au moins un dossier, ou désactivez le compte."
        else:
            # On ne touche qu'aux dossiers visibles par l'utilisateur courant :
            # les rattachements a d'autres cabinets restent intacts.
            for cid in autorises:
                if cid in coches:
                    conn.execute(
                        "INSERT OR IGNORE INTO user_clients (user_id, client_id) VALUES (?,?)",
                        (target_id, cid))
                else:
                    conn.execute(
                        "DELETE FROM user_clients WHERE user_id=? AND client_id=?",
                        (target_id, cid))
            try:
                principal = int(req.form.get("principal", "") or 0)
            except ValueError:
                principal = 0
            if principal in coches:
                conn.execute("UPDATE users SET client_id=? WHERE id=?", (principal, target_id))
            elif target["client_id"] not in user_client_ids(conn, target):
                conn.execute("UPDATE users SET client_id=? WHERE id=?",
                             (sorted(coches)[0], target_id))
            conn.commit()
            target = conn.execute("SELECT * FROM users WHERE id=?", (target_id,)).fetchone()
            success = "Accès mis à jour : %d dossier%s." % (
                len(coches), "s" if len(coches) > 1 else "")

    rattaches = user_client_ids(conn, target)
    back_url = ("/client/%d/users" % target["client_id"]) if target["client_id"] else "/admin"
    return Response(render(
        "user_clients.html", user=user, target_user=target, clients=clients,
        rattaches=rattaches, back_url=back_url, error=error, success=success,
    ))


def view_rapport_revision(req, conn, user, exercice_id):
    """Rapport Word destine au client : points appelant une action de sa part."""
    exo = conn.execute("SELECT * FROM exercices WHERE id=?", (exercice_id,)).fetchone()
    if not exo:
        return Response("Exercice introuvable", status="404 Not Found")
    client = conn.execute("SELECT * FROM clients WHERE id=?", (exo["client_id"],)).fetchone()
    if not user_can_access_client(user, client, conn):
        return Response("Accès refusé", status="403 Forbidden")

    rows = charger_anomalies(conn, exercice_id)
    if not rows:
        lancer_revision(conn, exercice_id, exo, client)
        rows = charger_anomalies(conn, exercice_id)
    anomalies = [dict(r) for r in rows]
    try:
        import rapport_revision
        contenu = rapport_revision.generer(anomalies, client, exo)
        nom = rapport_revision.nom_fichier(client, exo)
    except ImportError:
        return Response(
            "La génération du rapport Word nécessite la bibliothèque python-docx. "
            "Ajoutez-la aux dépendances de l'application.",
            status="500 Internal Server Error")
    return Response(
        contenu,
        content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers=[("Content-Disposition", 'attachment; filename="%s"' % nom)],
    )


def _plan_libelles():
    """Libelles du plan comptable, pour l'affichage et la liste deroulante."""
    global _PLAN_LIBELLES
    try:
        return _PLAN_LIBELLES
    except NameError:
        pass
    chemin = os.path.join(ce.BASE_DIR, "plan_comptable.json")
    try:
        with open(chemin, encoding="utf-8") as fh:
            _PLAN_LIBELLES = json.load(fh)
    except Exception:
        _PLAN_LIBELLES = {}
    return _PLAN_LIBELLES


def plan_comptable_options():
    """Liste (code, libelle) triee, pour les listes deroulantes."""
    plan = _plan_libelles()
    return [{"code": k, "libelle": v} for k, v in sorted(plan.items())]


def libelle_compte(compte):
    """Libelle du plan pour un numero de compte, par prefixe decroissant."""
    plan = _plan_libelles()
    s = "".join(ch for ch in str(compte or "") if ch.isdigit())
    if not s:
        return ""
    cle = str(revision._key4(int((s + "00000000")[:5])))
    for n in (4, 3, 2):
        for k in plan:
            if k[:n] == cle[:n]:
                return plan[k]
    return ""


def _codifier_en_lot(conn, client_id, form, user_id, exercice_id=None):
    """Enregistre en une passe tous les rattachements saisis dans le tableau.

    Un seul enregistrement pour toute la page : sans cela, codifier 80 comptes
    demande 80 allers-retours. La case "cet exercice seulement" range les
    rattachements en exception plutot que dans la regle du client."""
    exception = bool(form.get("codif_exercice")) and exercice_id is not None
    faits, ignores, refuses, classes, retires = 0, 0, [], [], 0
    for k, v in form.items():
        if not k.startswith("cible_"):
            continue
        source = k[len("cible_"):]
        cible = (v or "").strip()
        if not cible:
            # champ vide : l'utilisateur retire le rattachement
            s4 = _cle4(source)
            if s4 is not None:
                cur = conn.execute(
                    "DELETE FROM client_compte_mapping WHERE client_id=? AND cle_source=?",
                    (client_id, s4))
                if cur.rowcount:
                    retires += 1
            continue
        # on n'ecrit que si le rattachement change reellement
        src_cle = _cle4(source)
        cib_cle = _cle4(cible)
        if src_cle is None or cib_cle is None:
            refuses.append(source)
            continue
        if src_cle == cib_cle:
            ignores += 1
            continue
        sens, niveau = revision.resolve_sens(int((("".join(
            c for c in cible if c.isdigit()) + "00000000")[:5])))
        if niveau == 0:
            refuses.append("%s→%s" % (source, cible))
            continue
        if exception:
            conn.execute(
                "INSERT INTO exercice_compte_mapping "
                "(exercice_id, cle_source, cle_cible, compte_source, cree_par) VALUES (?,?,?,?,?) "
                "ON CONFLICT(exercice_id, cle_source) DO UPDATE SET "
                "cle_cible=excluded.cle_cible, cree_par=excluded.cree_par, cree_le=datetime('now')",
                (exercice_id, src_cle, cib_cle, source, user_id))
        else:
            conn.execute(
                "INSERT INTO client_compte_mapping "
                "(client_id, cle_source, cle_cible, compte_source, cree_par) VALUES (?,?,?,?,?) "
                "ON CONFLICT(client_id, cle_source) DO UPDATE SET "
                "cle_cible=excluded.cle_cible, cree_par=excluded.cree_par, cree_le=datetime('now')",
                (client_id, src_cle, cib_cle, source, user_id))
        if str(src_cle)[0] != str(cib_cle)[0]:
            classes.append("%s→%s" % (source, cible))
        faits += 1
    conn.commit()

    # Revue : le meme enregistrement enregistre aussi les statuts de la page.
    revus = 0
    if exercice_id:
        for k, v in form.items():
            if not k.startswith("statut_"):
                continue
            compte = k[len("statut_"):]
            obs = (form.get("obs_" + compte, "") or "").strip()
            if v == "a_revoir":
                conn.execute("DELETE FROM revision_pointage WHERE exercice_id=? AND compte=?",
                             (exercice_id, compte))
                continue
            conn.execute(
                "INSERT INTO revision_pointage "
                "(exercice_id, compte, statut, commentaire, pointe_par, pointe_le) "
                "VALUES (?,?,?,?,?,datetime('now')) "
                "ON CONFLICT(exercice_id, compte) DO UPDATE SET "
                "statut=excluded.statut, commentaire=excluded.commentaire, "
                "pointe_par=excluded.pointe_par, pointe_le=excluded.pointe_le",
                (exercice_id, compte, v, obs or None, user_id))
            revus += 1
        conn.commit()
    msg = "%d rattachement%s enregistré%s." % (faits, "s" if faits > 1 else "",
                                               "s" if faits > 1 else "")
    if ignores:
        msg += " %d compte%s déjà correctement codifié%s." % (
            ignores, "s" if ignores > 1 else "", "s" if ignores > 1 else "")
    if revus:
        msg += " %d compte%s pointé%s." % (revus, "s" if revus > 1 else "",
                                           "s" if revus > 1 else "")
    if refuses:
        msg += " Refusés (compte cible inconnu au plan) : %s." % ", ".join(refuses[:8])
    if retires:
        msg += " %d rattachement%s retiré%s." % (retires, "s" if retires > 1 else "",
                                                 "s" if retires > 1 else "")
    if classes:
        msg += (" ATTENTION, changement de classe sur %s : le montant bascule entre "
                "le bilan et le compte de résultat." % ", ".join(classes[:6]))
    return msg


def _purger_rattachements_inutilises(conn, exercice_id, client_id):
    """Supprime les rattachements portant sur des comptes absents de la balance.

    Ces rattachements proviennent d'un autre exercice ou d'un essai : ils ne
    servent plus, mais reapparaitront des qu'un compte de meme racine sera
    importe. Les retirer evite une codification fantome."""
    presents = {revision._key4(r.get("table_origine", r.get("table", 0)))
                for r in load_balance(conn, exercice_id, "N")}
    presents |= {revision._key4(r.get("table_origine", r.get("table", 0)))
                 for r in load_balance(conn, exercice_id, "N1")}
    cles = [int(r["cle_source"]) for r in conn.execute(
        "SELECT cle_source FROM client_compte_mapping WHERE client_id=?",
        (client_id,)).fetchall()]
    morts = [c for c in cles if c not in presents]
    for c in morts:
        conn.execute("DELETE FROM client_compte_mapping WHERE client_id=? AND cle_source=?",
                     (client_id, c))
    conn.commit()
    if not morts:
        return "Tous les rattachements portent sur des comptes présents dans la balance."
    return ("%d rattachement%s inutilisé%s supprimé%s." % (
        len(morts), *(("s",) * 3 if len(morts) > 1 else ("",) * 3)))


def _reinitialiser_codification(conn, client_id):
    """Supprime toute la codification du client : les etats reviennent au
    calcul d'origine, sans redeploiement ni intervention en base."""
    cur = conn.execute("DELETE FROM client_compte_mapping WHERE client_id=?", (client_id,))
    conn.commit()
    n = cur.rowcount or 0
    if not n:
        return "Aucun rattachement à supprimer."
    return ("%d rattachement%s supprimé%s. Les états financiers reviennent au calcul "
            "d'origine." % (n, "s" if n > 1 else "", "s" if n > 1 else ""))


def _purger_lignes_sans_compte(conn, exercice_id):
    """Retire les lignes de balance sans numero de compte exploitable :
    en-tetes restees dans le fichier importe, sous-totaux, libelles de rupture."""
    lignes = conn.execute(
        "SELECT id, compte FROM balance_lignes WHERE exercice_id=?", (exercice_id,)
    ).fetchall()
    ids = [r["id"] for r in lignes if not compte_exploitable(r["compte"])]
    for i in ids:
        conn.execute("DELETE FROM balance_lignes WHERE id=?", (i,))
    conn.commit()
    if not ids:
        return "Aucune ligne sans numéro de compte dans cette balance."
    return ("%d ligne%s sans numéro de compte supprimée%s de la balance."
            % (len(ids), "s" if len(ids) > 1 else "", "s" if len(ids) > 1 else ""))


def _valider_propositions(conn, exercice_id, client_id, user_id):
    """Fige en rattachements explicites toutes les propositions par racine.

    Les comptes rattachés par simple voisinage de racine restent des
    approximations tant qu'elles ne sont pas validées : ce bouton les acte en
    bloc pour le cas, frequent, ou elles sont toutes correctes."""
    mappings = _revision_mappings(conn, client_id)
    faits = 0
    for r in load_balance(conn, exercice_id, "N"):
        cle, niveau, origine = revision.resoudre_compte(r.get("table_origine", 0), mappings)
        if origine != "racine" or not cle:
            continue
        src = revision._key4(r.get("table_origine", 0))
        conn.execute(
            "INSERT OR IGNORE INTO client_compte_mapping "
            "(client_id, cle_source, cle_cible, compte_source, motif, cree_par) "
            "VALUES (?,?,?,?,?,?)",
            (client_id, src, int(cle), str(r.get("compte")),
             "Proposition automatique validée en lot", user_id))
        faits += 1
    conn.commit()
    if not faits:
        return "Aucune proposition à valider : tous les comptes sont déjà codifiés."
    return ("%d proposition%s validée%s. Vérifiez les comptes dont le rattachement "
            "vous semble inexact." % (faits, "s" if faits > 1 else "",
                                      "s" if faits > 1 else ""))


def _cle4(compte):
    """Clef a 4 chiffres d'un numero de compte, ou None s'il est illisible."""
    s = "".join(c for c in str(compte or "") if c.isdigit())
    if not s:
        return None
    return revision._key4(int((s + "00000000")[:5]))


def _importer_codification(conn, client_id, contenu, user_id):
    """Import d'un fichier de codification : compte source ; compte OHADA.

    Accepte le CSV exporte depuis cette meme page, dont on ne lit que les
    colonnes "Compte" et "Compte OHADA" : le cabinet peut donc exporter,
    travailler sous Excel sur tout son portefeuille, et reimporter."""
    try:
        texte = contenu.decode("utf-8-sig")
    except UnicodeDecodeError:
        try:
            texte = contenu.decode("latin-1")
        except Exception:
            return "Fichier illisible : encodage non reconnu."
    lignes = [l for l in texte.splitlines() if l.strip()]
    if not lignes:
        return "Fichier vide."
    delim = ";" if lignes[0].count(";") >= lignes[0].count(",") else ","
    lecteur = csv.reader(io.StringIO(texte), delimiter=delim)
    rows = list(lecteur)
    entete = [c.strip().lower() for c in rows[0]]
    i_src = i_cib = None
    for i, c in enumerate(entete):
        if i_src is None and c.startswith("compte") and "ohada" not in c:
            i_src = i
        if i_cib is None and "ohada" in c:
            i_cib = i
    if i_src is None or i_cib is None:
        return ("Colonnes introuvables : le fichier doit comporter une colonne "
                "\"Compte\" et une colonne \"Compte OHADA\".")
    faits, ignores, refuses, classes = 0, 0, [], []
    for r in rows[1:]:
        if len(r) <= max(i_src, i_cib):
            continue
        src, cib = r[i_src].strip(), r[i_cib].strip()
        if not src or not cib:
            continue
        s4, c4 = _cle4(src), _cle4(cib)
        if s4 is None or c4 is None:
            continue
        if s4 == c4:
            ignores += 1
            continue
        sens, niveau = revision.resolve_sens(c4 * 10)
        if niveau == 0:
            refuses.append("%s→%s" % (src, cib))
            continue
        conn.execute(
            "INSERT INTO client_compte_mapping "
            "(client_id, cle_source, cle_cible, compte_source, motif, cree_par) "
            "VALUES (?,?,?,?,?,?) "
            "ON CONFLICT(client_id, cle_source) DO UPDATE SET "
            "cle_cible=excluded.cle_cible, cree_par=excluded.cree_par, cree_le=datetime('now')",
            (client_id, s4, c4, src, "Import de codification", user_id))
        if str(s4)[0] != str(c4)[0]:
            classes.append("%s→%s" % (src, cib))
        faits += 1
    conn.commit()
    msg = "%d rattachement%s importé%s." % (faits, "s" if faits > 1 else "",
                                            "s" if faits > 1 else "")
    if ignores:
        msg += " %d ligne%s sans changement." % (ignores, "s" if ignores > 1 else "")
    if refuses:
        msg += " Refusés (compte cible inconnu) : %s." % ", ".join(refuses[:8])
    if classes:
        msg += (" ATTENTION, changement de classe sur %s : le montant bascule entre "
                "le bilan et le compte de résultat." % ", ".join(classes[:6]))
    return msg


def _export_balance_codifiee(conn, exercice_id, exo, client):
    """Balance d'origine augmentee de sa codification, au format Excel.

    Quatre niveaux de lecture, du plus synthetique au plus detaille :

      - "Tous les comptes" : l'integralite des numeros rencontres, N et N-1
        confondus, y compris ceux qui n'existent que dans l'un des deux
        exercices et ceux du detail TFT. C'est la feuille de comprehension :
        aucun compte du dossier n'en est absent.
      - "Balance N" / "Balance N-1" : les lignes telles qu'importees, sans
        regroupement, de sorte qu'un numero porte par plusieurs comptes
        auxiliaires apparaisse autant de fois qu'en balance.
      - "Detail TFT N" / "Detail TFT N-1" : l'eclatement des comptes 106, 154,
        1984, 478x, 481x quand il a ete importe.
      - "Controle" : le decompte des lignes, a rapprocher du fichier source.

    Chaque ligne porte le compte tel que saisi et le compte OHADA auquel il est
    effectivement rattache : la piece justificative permet de rejouer le
    raisonnement sans ouvrir l'application."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    plan = _plan_libelles()
    mappings = _revision_mappings(conn, client["id"], exercice_id) if client else {}
    pointages = {str(r["compte"]): r for r in conn.execute(
        "SELECT compte, statut, commentaire FROM revision_pointage WHERE exercice_id=?",
        (exercice_id,)).fetchall()}
    # build_balance_rows ne conserve pas le libelle saisi : on le relit en base
    # plutot que de retomber sur le plan, dont le libelle ne correspondrait pas
    # au compte reellement utilise par le client.
    libelles = {}
    libelle_tout = {}
    for table in ("balance_lignes", "tft_detail_lignes"):
        for r in conn.execute(
                "SELECT compte, designation, periode FROM %s WHERE exercice_id=?" % table,
                (exercice_id,)).fetchall():
            if r["designation"]:
                libelles.setdefault((r["periode"], str(r["compte"])), r["designation"])
                libelle_tout.setdefault(str(r["compte"]), r["designation"])

    ETATS = {"exact": "Reconnu", "manuel": "Rattache", "racine": "Par racine",
             "inconnu": "NON CODIFIE"}
    TEINTES = {"manuel": "EAF2F8", "racine": "FEF5E7", "inconnu": "FDECEA"}

    def _entete(ws, entetes, largeurs):
        ws.append(entetes)
        for c in range(1, len(entetes) + 1):
            cel = ws.cell(1, c)
            cel.font = Font(bold=True, color="FFFFFF", size=9)
            cel.fill = PatternFill("solid", fgColor="1A5276")
            cel.alignment = Alignment(wrap_text=True, vertical="center")
        for c, larg in enumerate(largeurs, 1):
            ws.column_dimensions[get_column_letter(c)].width = larg

    def _finir(ws, col_min, col_max):
        for row in ws.iter_rows(min_row=2, min_col=col_min, max_col=col_max):
            for cel in row:
                cel.number_format = "# ##0"
        ws.freeze_panes = "A2"
        if ws.max_row > 1:
            ws.auto_filter.ref = ws.dimensions

    def _codif(r):
        return revision.resoudre_compte(
            r.get("table_origine", r.get("table", 0)), mappings)

    # Les six jeux de lignes du dossier, charges une seule fois.
    jeux = {
        ("balance", "N"): load_balance(conn, exercice_id, "N"),
        ("balance", "N1"): load_balance(conn, exercice_id, "N1"),
        ("tft", "N"): load_tft_detail(conn, exercice_id, "N"),
        ("tft", "N1"): load_tft_detail(conn, exercice_id, "N1"),
    }

    wb = Workbook()

    # ----------------------------------------------------- tous les comptes
    # Un compte n'apparait qu'une fois, avec ses soldes des deux exercices et
    # l'origine ou il a ete rencontre. C'est la feuille a lire pour verifier
    # qu'aucun compte du fichier source n'a ete perdu en route.
    agrege = {}
    for (source, periode), rows in jeux.items():
        for r in rows:
            cpt = str(r["compte"])
            a = agrege.setdefault(cpt, {
                "compte": cpt, "table_origine": r.get("table_origine", r.get("table", 0)),
                "table": r.get("table", 0),
                "solde_n": 0.0, "solde_n1": 0.0, "lignes": 0, "origines": set(),
            })
            solde = r["bs_debit"] - r["bs_credit"]
            if source == "balance":
                a["solde_n" if periode == "N" else "solde_n1"] += solde
                a["lignes"] += 1
                a["origines"].add("Balance N" if periode == "N" else "Balance N-1")
            else:
                a["origines"].add("Detail TFT N" if periode == "N" else "Detail TFT N-1")

    ws = wb.active
    ws.title = "Tous les comptes"
    _entete(ws, ["Compte", "Designation", "Present dans", "Nb lignes",
                 "Solde N", "Solde N-1", "Variation", "Compte OHADA",
                 "Libelle OHADA", "Codification", "Cle d'agregation",
                 "Change de classe", "Revue", "Observation"],
            (14, 42, 30, 10, 16, 16, 16, 13, 38, 14, 14, 15, 11, 30))
    for cpt in sorted(agrege):
        a = agrege[cpt]
        cle, niveau, origine = revision.resoudre_compte(a["table_origine"], mappings)
        p = pointages.get(cpt)
        change = bool(cle and str(revision._key4(a["table_origine"]))[0] != str(cle)[0])
        ws.append([
            cpt, libelle_tout.get(cpt) or libelle_compte(cpt),
            " + ".join(sorted(a["origines"])), a["lignes"],
            a["solde_n"], a["solde_n1"], a["solde_n"] - a["solde_n1"],
            str(cle) if cle else "", plan.get(str(cle), "") if cle else "",
            ETATS.get(origine, origine), a["table"],
            "OUI" if change else "",
            (p["statut"] if p else "a_revoir"),
            (p["commentaire"] if p else "") or "",
        ])
        teinte = TEINTES.get(origine)
        if teinte:
            for c in range(1, 15):
                ws.cell(ws.max_row, c).fill = PatternFill("solid", fgColor=teinte)
    _finir(ws, 4, 7)

    # ------------------------------------------- balances et details, bruts
    FEUILLES = [("balance", "N", "Balance N"), ("balance", "N1", "Balance N-1"),
                ("tft", "N", "Detail TFT N"), ("tft", "N1", "Detail TFT N-1")]
    for source, periode, titre in FEUILLES:
        rows = jeux[(source, periode)]
        if source == "tft" and not rows:
            continue
        ws = wb.create_sheet(titre)
        _entete(ws, ["Compte", "Designation", "BE Debit", "BE Credit",
                     "Mvt Debit", "Mvt Credit", "BS Debit", "BS Credit", "Solde",
                     "Compte OHADA", "Libelle OHADA", "Codification",
                     "Cle d'agregation", "Revue", "Observation"],
                (14, 42, 14, 14, 14, 14, 14, 14, 16, 13, 38, 14, 14, 11, 30))
        for r in rows:
            cpt = str(r["compte"])
            cle, niveau, origine = _codif(r)
            p = pointages.get(cpt)
            ws.append([
                cpt, libelles.get((periode, cpt)) or libelle_tout.get(cpt) or libelle_compte(cpt),
                r["be_debit"], r["be_credit"], r["mvt_debit"], r["mvt_credit"],
                r["bs_debit"], r["bs_credit"], r["bs_debit"] - r["bs_credit"],
                str(cle) if cle else "", plan.get(str(cle), "") if cle else "",
                ETATS.get(origine, origine), r.get("table", 0),
                (p["statut"] if p else "a_revoir"),
                (p["commentaire"] if p else "") or "",
            ])
            teinte = TEINTES.get(origine)
            if teinte:
                for c in range(1, 16):
                    ws.cell(ws.max_row, c).fill = PatternFill("solid", fgColor=teinte)
        _finir(ws, 3, 9)

    # ------------------------------------------------------------ controle
    # Decompte a rapprocher du fichier d'import : si un total differe, la
    # perte s'est produite avant l'application (ligne hors du tableau Excel
    # BalanceN/BalanceN1, ou numero de compte vide).
    ws = wb.create_sheet("Controle")
    _entete(ws, ["Jeu de donnees", "Lignes importees", "Numeros distincts"],
            (26, 18, 20))
    for source, periode, titre in FEUILLES:
        rows = jeux[(source, periode)]
        ws.append([titre, len(rows), len({str(r["compte"]) for r in rows})])
    ws.append(["Total comptes distincts", "", len(agrege)])
    ws.cell(ws.max_row, 1).font = Font(bold=True)
    ws.cell(ws.max_row, 3).font = Font(bold=True)
    ws.append([])
    ws.append(["Rapprochez ces totaux du fichier d'import : un ecart signifie "
               "que des lignes sont hors du tableau Excel BalanceN / BalanceN1, "
               "ou que leur numero de compte est vide."])
    ws.cell(ws.max_row, 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=ws.max_row, start_column=1, end_row=ws.max_row, end_column=3)
    ws.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def view_pointage(req, conn, user, exercice_id):
    """Revue des comptes : pointage compte par compte de la balance."""
    exo = conn.execute("SELECT * FROM exercices WHERE id=?", (exercice_id,)).fetchone()
    if not exo:
        return Response("Exercice introuvable", status="404 Not Found")
    client = conn.execute("SELECT * FROM clients WHERE id=?", (exo["client_id"],)).fetchone()
    if not user_can_access_client(user, client, conn):
        return Response("Accès refusé", status="403 Forbidden")

    message = None
    depose = exercice_depose(conn, exercice_id)
    # Un exercice depose est en lecture seule sur tout ce qui modifie les
    # montants. La revue (pointage, commentaires) reste ouverte : elle ne
    # change aucun etat, elle documente le travail.
    FIGEES = ("fichier_codif", "codif_lot", "codifier", "valider_propositions",
              "retirer_rattachement", "purger_inutilises", "reinitialiser_codif",
              "purger_lignes")
    if req.method == "POST" and depose and any(req.form.get(k) for k in FIGEES):
        message = ("Exercice déposé le %s : la codification est figée. Rouvrez "
                   "l'exercice pour la modifier." % str(depose)[:10])
    elif req.method == "POST" and req.form.get("deposer"):
        message = deposer_exercice(conn, exercice_id, user["id"])
        depose = exercice_depose(conn, exercice_id)
    elif req.method == "POST" and req.form.get("rouvrir"):
        message = rouvrir_exercice(conn, exercice_id)
        depose = exercice_depose(conn, exercice_id)
    elif req.method == "POST" and req.environ.get("CONTENT_TYPE", "").startswith("multipart/form-data"):
        contenu = _extract_multipart_file(req, "fichier_codif")
        message = (_importer_codification(conn, client["id"], contenu, user["id"])
                   if contenu else "Aucun fichier reçu.")
    elif req.method == "POST":
        if req.form.get("reprendre_n1"):
            message = _reprendre_pointage_n1(conn, exercice_id, exo, user)
        elif req.form.get("retirer_rattachement"):
            try:
                cle = int(req.form.get("retirer_rattachement"))
                # On retire d'abord l'exception : si elle existe, c'est elle
                # que l'utilisateur voit et veut annuler ; la regle generale
                # reprend alors ses droits.
                exc = conn.execute(
                    "SELECT 1 FROM exercice_compte_mapping WHERE exercice_id=? AND cle_source=?",
                    (exercice_id, cle)).fetchone()
                if exc:
                    conn.execute(
                        "DELETE FROM exercice_compte_mapping WHERE exercice_id=? AND cle_source=?",
                        (exercice_id, cle))
                    conn.commit()
                    message = ("Exception du compte %d retirée pour cet exercice. "
                               "La règle générale du client s'applique de nouveau." % cle)
                else:
                    conn.execute(
                        "DELETE FROM client_compte_mapping WHERE client_id=? AND cle_source=?",
                        (client["id"], cle))
                    conn.commit()
                    message = "Rattachement du compte %d supprimé." % cle
            except (TypeError, ValueError):
                message = "Rattachement introuvable."
        elif req.form.get("purger_inutilises"):
            message = _purger_rattachements_inutilises(conn, exercice_id, client["id"])
        elif req.form.get("reinitialiser_codif"):
            message = _reinitialiser_codification(conn, client["id"])
        elif req.form.get("purger_lignes"):
            message = _purger_lignes_sans_compte(conn, exercice_id)
        elif req.form.get("codif_lot"):
            message = _codifier_en_lot(conn, client["id"], req.form, user["id"], exercice_id)
        elif req.form.get("valider_propositions"):
            message = _valider_propositions(conn, exercice_id, client["id"], user["id"])
        elif req.form.get("codifier"):
            message = _enregistrer_mapping(
                conn, client["id"], req.form.get("codifier"),
                req.form.get("cible"), user["id"],
                exercice_id if req.form.get("codif_exercice") else None)
        elif req.form.get("compte"):
            compte = req.form.get("compte")
            statut = req.form.get("statut", "revu")
            commentaire = (req.form.get("commentaire") or "").strip()
            if statut == "a_revoir":
                conn.execute(
                    "DELETE FROM revision_pointage WHERE exercice_id=? AND compte=?",
                    (exercice_id, compte))
            else:
                conn.execute(
                    "INSERT INTO revision_pointage "
                    "(exercice_id, compte, statut, commentaire, pointe_par, pointe_le) "
                    "VALUES (?,?,?,?,?,datetime('now')) "
                    "ON CONFLICT(exercice_id, compte) DO UPDATE SET "
                    "statut=excluded.statut, commentaire=excluded.commentaire, "
                    "pointe_par=excluded.pointe_par, pointe_le=excluded.pointe_le",
                    (exercice_id, compte, statut, commentaire or None, user["id"]))
            conn.commit()
            message = "Compte %s mis à jour." % compte

    balN = load_balance(conn, exercice_id, "N")
    balN1 = load_balance(conn, exercice_id, "N1")
    soldes_n1 = {}
    for r in balN1:
        cpt = str(r["compte"])
        soldes_n1[cpt] = soldes_n1.get(cpt, 0.0) + (r["bs_debit"] - r["bs_credit"])
    # build_balance_rows ne conserve pas le libelle saisi dans la balance :
    # on le relit en base, et on retombe sur le plan comptable s'il est vide.
    designations = {}
    for r in conn.execute(
            "SELECT compte, designation, periode FROM balance_lignes "
            "WHERE exercice_id=? ORDER BY periode DESC", (exercice_id,)).fetchall():
        cpt = str(r["compte"])
        if r["designation"] and not designations.get(cpt):
            designations[cpt] = r["designation"]

    pointages = {}
    for r in conn.execute(
        "SELECT p.*, u.email FROM revision_pointage p "
        "LEFT JOIN users u ON u.id = p.pointe_par WHERE p.exercice_id=?",
        (exercice_id,),
    ).fetchall():
        pointages[str(r["compte"])] = r

    # anomalies de revision rattachees a chaque compte
    anomalies = {}
    for r in conn.execute(
        "SELECT compte, severite FROM revision_anomalies "
        "WHERE exercice_id=? AND compte IS NOT NULL AND statut='traiter'",
        (exercice_id,),
    ).fetchall():
        cle = str(r["compte"])
        cur = anomalies.get(cle)
        ordre = {"bloquant": 0, "majeur": 1, "justifier": 2, "informatif": 3}
        if cur is None or ordre.get(r["severite"], 9) < ordre.get(cur, 9):
            anomalies[cle] = r["severite"]

    plan = _plan_libelles()
    mappings = _revision_mappings(conn, client["id"], exercice_id) if client else {}

    # Les comptes presents uniquement en N-1 doivent aussi pouvoir etre
    # codifies : ils alimentent la colonne comparative des etats, et un compte
    # hors plan y perd son montant exactement comme en N.
    comptes_n = {str(r["compte"]) for r in balN}
    lignes_n1_seules = []
    deja = set()
    for r in balN1:
        cpt = str(r["compte"])
        if cpt in comptes_n or cpt in deja:
            continue
        deja.add(cpt)
        lignes_n1_seules.append(r)

    # Une ligne sans aucun chiffre dans le numero de compte n'est pas un
    # compte : en-tete restee dans le fichier, sous-total, libelle de rupture.
    # La proposer a la codification n'a pas de sens — elle est sortie de la
    # liste et signalee a part, avec le bouton de suppression (INT-14).
    lignes_sans_compte = [
        str(r["compte"]) for r in list(balN) + lignes_n1_seules
        if not compte_exploitable(r["compte"])
    ]

    lignes = []
    for r in list(balN) + lignes_n1_seules:
        cpt = str(r["compte"])
        if not compte_exploitable(cpt):
            continue
        seulement_n1 = cpt not in comptes_n
        sn = 0.0 if seulement_n1 else (r["bs_debit"] - r["bs_credit"])
        s1 = soldes_n1.get(cpt, 0.0)
        p = pointages.get(cpt)
        # resolution depuis la clef D'ORIGINE : "table" porte deja le
        # rattachement applique, s'en servir afficherait tout comme reconnu
        cle, niveau, origine = revision.resoudre_compte(
            r.get("table_origine", r.get("table", 0)), mappings)
        lignes.append({
            "compte": cpt,
            "designation": designations.get(cpt) or "",
            "solde_n": sn,
            "solde_n1": s1,
            "variation": sn - s1,
            "statut": p["statut"] if p else "a_revoir",
            "commentaire": (p["commentaire"] if p else "") or "",
            "par": (p["email"] if p else "") or "",
            "le": (str(p["pointe_le"])[:10] if p and p["pointe_le"] else ""),
            "anomalie": anomalies.get(cpt),
            "ohada": str(cle) if cle else "",
            "ohada_libelle": plan.get(str(cle), "") if cle else "",
            "codification": origine,
            "change_classe": bool(
                cle and str(revision._key4(r.get("table_origine", 0)))[0] != str(cle)[0]),
            "periode": "N-1 seulement" if seulement_n1 else "",
        })

    f_statut = req.query.get("statut", [""])[0]
    f_anomalie = req.query.get("anomalie", [""])[0] == "1"
    f_codif = req.query.get("codification", [""])[0]
    f_periode = req.query.get("periode", [""])[0]
    def _match_codif(l):
        if not f_codif:
            return True
        # "a_codifier" regroupe les deux etats qui demandent une action :
        # rattachement approximatif par racine, et absence de correspondance
        if f_codif == "a_codifier":
            return l["codification"] in ("racine", "inconnu")
        return l["codification"] == f_codif
    visibles = [l for l in lignes
                if (not f_statut or l["statut"] == f_statut)
                and (not f_anomalie or l["anomalie"])
                and (not f_periode
                     or (f_periode == "n1" and l["periode"])
                     or (f_periode == "n" and not l["periode"]))
                and _match_codif(l)]
    # Rattachements enregistres pour ce client : ils valent pour TOUS ses
    # exercices. Un rattachement cree sur une autre balance s'applique donc
    # ici, parfois a tort — on les affiche pour qu'ils soient verifiables.
    comptes_balance = {revision._key4(r.get("table_origine", r.get("table", 0)))
                       for r in balN}
    # Deux origines : la regle generale du client, et l'exception propre a cet
    # exercice qui la surcharge. On affiche les deux, en marquant l'exception
    # et en signalant la regle qu'elle remplace.
    rattachements = []
    exceptions = {int(r["cle_source"]): r for r in conn.execute(
        "SELECT cle_source, cle_cible, compte_source, motif, cree_le "
        "FROM exercice_compte_mapping WHERE exercice_id=?", (exercice_id,)).fetchall()}
    regles = {int(r["cle_source"]): r for r in conn.execute(
        "SELECT cle_source, cle_cible, compte_source, motif, cree_le "
        "FROM client_compte_mapping WHERE client_id=?",
        (client["id"],) if client else (0,)).fetchall()}
    for src in sorted(set(regles) | set(exceptions)):
        exc = exceptions.get(src)
        r = exc or regles[src]
        cible = int(r["cle_cible"])
        rattachements.append({
            "source": src,
            "cible": cible,
            "compte_source": r["compte_source"] or "",
            "libelle": plan.get(str(cible), ""),
            "motif": r["motif"] or "",
            "le": str(r["cree_le"] or "")[:10],
            "utilise": src in comptes_balance,
            "change_classe": str(src)[0] != str(cible)[0],
            "exception": exc is not None,
            "regle_remplacee": (int(regles[src]["cle_cible"])
                                if exc is not None and src in regles else None),
        })
    inutilises = sum(1 for x in rattachements if not x["utilise"])
    # Une balance peut porter plusieurs lignes sous le meme numero de compte
    # (comptes auxiliaires). Un rattachement vise un NUMERO : il s'applique
    # donc a toutes ses lignes. Les deux compteurs different legitimement.
    # Les lignes affichees couvrent N et les comptes propres a N-1 : le
    # decompte des numeros distincts doit porter sur le meme perimetre.
    comptes_uniques = len({l["compte"] for l in lignes})
    nb_n1_seules = sum(1 for l in lignes if l["periode"])

    codif = {"exact": 0, "racine": 0, "manuel": 0, "inconnu": 0}
    for l in lignes:
        codif[l["codification"]] = codif.get(l["codification"], 0) + 1
    a_codifier = codif["racine"] + codif["inconnu"]

    revus = sum(1 for l in lignes if l["statut"] == "revu")
    reserves = sum(1 for l in lignes if l["statut"] == "reserve")
    total = len(lignes)
    avancement = int(100.0 * (revus + reserves) / total) if total else 0

    if req.query.get("format", [""])[0] == "xlsx":
        nom = "Balance_codifiee_%s_%s.xlsx" % (
            "".join(ch if ch.isalnum() else "_"
                    for ch in ((client["raison_sociale"] if client else "") or "client")
                    )[:28].strip("_"), exo["annee"])
        return Response(
            _export_balance_codifiee(conn, exercice_id, exo, client),
            content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers=[("Content-Disposition", 'attachment; filename="%s"' % nom)])

    if req.query.get("format", [""])[0] == "csv":
        buf = io.StringIO()
        w = csv.writer(buf, delimiter=";")
        w.writerow(["Compte", "Désignation", "Compte OHADA", "Libellé OHADA",
                    "Codification", "Solde N", "Solde N-1", "Variation",
                    "Statut revue", "Commentaire", "Revu par", "Le", "Anomalie"])
        for l in lignes:
            w.writerow([l["compte"], l["designation"], l["ohada"], l["ohada_libelle"],
                        l["codification"], "%.2f" % l["solde_n"],
                        "%.2f" % l["solde_n1"], "%.2f" % l["variation"],
                        l["statut"], l["commentaire"], l["par"], l["le"],
                        l["anomalie"] or ""])
        return Response(
            buf.getvalue().encode("utf-8-sig"),
            content_type="text/csv; charset=utf-8",
            headers=[("Content-Disposition",
                      'attachment; filename="pointage_%s.csv"' % exo["annee"])])

    return Response(render(
        "pointage.html", user=user, client=client, exo=exo, lignes=visibles,
        total=total, revus=revus, reserves=reserves, avancement=avancement,
        message=message, f_statut=f_statut, f_anomalie=f_anomalie,
        f_codif=f_codif, f_periode=f_periode, codif=codif, a_codifier=a_codifier,
        rattachements=rattachements, inutilises=inutilises,
        comptes_uniques=comptes_uniques, nb_n1_seules=nb_n1_seules,
        plan_comptable=plan_comptable_options(),
        nb_anomalies=sum(1 for l in lignes if l["anomalie"]),
        lignes_sans_compte=lignes_sans_compte, depose=depose,
    ))


def _reprendre_pointage_n1(conn, exercice_id, exo, user):
    """Reprend le pointage de l'exercice precedent pour les comptes dont le
    solde n'a pas bouge. Action explicite : un solde qui a varie doit etre
    revu a nouveau, la reprise automatique serait un contresens."""
    prec = conn.execute(
        "SELECT id FROM exercices WHERE client_id=? AND annee=? ",
        (exo["client_id"], (exo["annee"] or 0) - 1)).fetchone()
    if not prec:
        return "Aucun exercice précédent trouvé pour ce client."
    balN = {str(r["compte"]): r["bs_debit"] - r["bs_credit"]
            for r in load_balance(conn, exercice_id, "N")}
    balN1 = {str(r["compte"]): r["bs_debit"] - r["bs_credit"]
             for r in load_balance(conn, exercice_id, "N1")}
    repris = 0
    for r in conn.execute(
        "SELECT compte, statut, commentaire FROM revision_pointage WHERE exercice_id=?",
        (prec["id"],)).fetchall():
        cpt = str(r["compte"])
        if cpt not in balN:
            continue
        if abs(balN.get(cpt, 0.0) - balN1.get(cpt, 0.0)) > 0.5:
            continue
        conn.execute(
            "INSERT OR IGNORE INTO revision_pointage "
            "(exercice_id, compte, statut, commentaire, pointe_par, pointe_le) "
            "VALUES (?,?,?,?,?,datetime('now'))",
            (exercice_id, cpt, r["statut"],
             "Repris de l'exercice %d (solde inchangé)" % (exo["annee"] - 1),
             user["id"]))
        repris += 1
    conn.commit()
    return ("%d compte%s repris de l'exercice précédent (solde inchangé)."
            % (repris, "s" if repris > 1 else "")) if repris else \
           "Aucun compte à reprendre : tous les soldes ont varié."


def view_logout(req, conn):
    token = req.cookies.get("session")
    db.delete_session(conn, token)
    return redirect("/login", delete_cookie=True)


def view_admin_dashboard(req, conn, user):
    if user["role"] != "admin":
        return Response("Accès refusé", status="403 Forbidden")
    message = None
    # Reglages de pays depuis la liste : changer l'Etat d'un dossier ou le
    # defaut du cabinet sans ouvrir chaque fiche. Au-dela de quelques
    # dossiers, la saisie unitaire ne se fait plus.
    if req.method == "POST" and user["role"] == "admin":
        if req.form.get("pays_defaut") is not None:
            choix = (req.form.get("pays_defaut") or "").strip().upper()
            if choix in PAYS_OHADA:
                db.set_param(conn, "pays_defaut", choix)
                db.journaliser(conn, user, "pays_defaut_cabinet", None, choix)
                message = ("Nouveaux dossiers rattachés par défaut à %s."
                           % PAYS_OHADA[choix].get("nom", choix))
            else:
                message = "Etat inconnu : aucune modification."
        elif req.form.get("client_pays_id"):
            try:
                cible = int(req.form.get("client_pays_id"))
            except ValueError:
                cible = None
            choix = (req.form.get("pays") or "").strip().upper()
            verrou = dossier_verrouille(conn, cible) if cible else None
            ligne = conn.execute("SELECT raison_sociale, pays FROM clients WHERE id=?",
                                 (cible,)).fetchone() if cible else None
            if not (cible and choix in PAYS_OHADA):
                message = "Etat inconnu : aucune modification."
            elif verrou:
                message = ("%s : l'exercice %s a été déposé, l'Etat du dossier est figé. "
                           "Le modifier changerait rétroactivement le référentiel d'une "
                           "déclaration déjà partie à l'administration."
                           % (ligne["raison_sociale"] if ligne else "Dossier", verrou))
            else:
                avant = ligne["pays"] if ligne else None
                conn.execute("UPDATE clients SET pays=? WHERE id=?", (choix, cible))
                conn.commit()
                db.journaliser(conn, user, "pays_dossier",
                               ligne["raison_sociale"] if ligne else ("client #%d" % cible),
                               "%s -> %s" % (avant or "?", choix))
                message = ("%s rattaché à %s."
                           % (ligne["raison_sociale"] if ligne else "Dossier",
                              PAYS_OHADA[choix].get("nom", choix)))
        elif req.form.get("appliquer_a_tous"):
            choix = (req.form.get("pays") or "").strip().upper()
            if choix in PAYS_OHADA:
                # Les dossiers dont une liasse est deposee sont epargnes : une
                # operation de masse ne doit pas defaire ce qu'un verrou protege.
                figes, changes = [], 0
                for r in conn.execute("SELECT id, raison_sociale FROM clients").fetchall():
                    if dossier_verrouille(conn, r["id"]):
                        figes.append(r["raison_sociale"])
                        continue
                    conn.execute("UPDATE clients SET pays=? WHERE id=?", (choix, r["id"]))
                    changes += 1
                conn.commit()
                db.journaliser(conn, user, "pays_portefeuille", "tous les dossiers",
                               "%d -> %s, %d figés" % (changes, choix, len(figes)))
                message = ("%d dossier%s rattaché%s à %s."
                           % (changes, "s" if changes > 1 else "", "s" if changes > 1 else "",
                              PAYS_OHADA[choix].get("nom", choix)))
                if figes:
                    message += (" %d dossier%s épargné%s car une liasse y a été déposée : %s."
                                % (len(figes), "s" if len(figes) > 1 else "",
                                   "s" if len(figes) > 1 else "", ", ".join(figes[:5])))
            else:
                message = "Etat inconnu : aucune modification."

    clients = conn.execute(
        "SELECT c.*, u.email as gestionnaire_email "
        "FROM clients c "
        "LEFT JOIN users u ON u.id = c.created_by "
        "ORDER BY c.raison_sociale"
    ).fetchall()
    counts = {}
    for c in clients:
        n = conn.execute("SELECT COUNT(*) c FROM exercices WHERE client_id=?", (c["id"],)).fetchone()["c"]
        counts[c["id"]] = n
    return Response(render("admin_dashboard.html", user=user, clients=clients,
                           counts=counts, pays_choix=PAYS_CHOIX,
                           pays_defaut=pays_defaut_cabinet(conn),
                           verrous={c["id"]: dossier_verrouille(conn, c["id"])
                                    for c in clients},
                           pays_noms={c: (PAYS_OHADA.get(c) or {}).get("nom", c)
                                      for c in PAYS_OHADA},
                           message=message))


def view_client_new(req, conn, user):
    if user["role"] not in ("admin", "gestionnaire"):
        return Response("Accès refusé", status="403 Forbidden")
    error = None
    if req.method == "POST":
        raison = req.form.get("raison_sociale", "").strip()
        ncc = req.form.get("ncc", "").strip()
        ntd = req.form.get("ntd", "").strip()
        adresse = req.form.get("adresse", "").strip()
        defaut = pays_defaut_cabinet(conn)
        pays = (req.form.get("pays", "") or defaut).strip().upper()
        if pays not in PAYS_OHADA:
            pays = defaut
        email = req.form.get("email", "").strip().lower()
        password = req.form.get("password", "").strip()
        if not raison or not email or not password:
            error = "Raison sociale, email et mot de passe sont obligatoires."
        else:
            existing = conn.execute("SELECT id FROM users WHERE lower(email)=?", (email,)).fetchone()
            if existing:
                error = "Cet email est déjà utilisé."
            else:
                # created_by = id du gestionnaire, ou NULL si admin
                created_by = user["id"] if user["role"] == "gestionnaire" else None
                cur = conn.execute(
                    "INSERT INTO clients (raison_sociale, ncc, ntd, adresse, pays, created_by) "
                    "VALUES (?,?,?,?,?,?)",
                    (raison, ncc, ntd, adresse, pays, created_by),
                )
                client_id = cur.lastrowid
                db.create_user(conn, email, password, "client", client_id)
                conn.commit()
                if user["role"] == "gestionnaire":
                    return redirect("/gestionnaire")
                return redirect("/client/%d" % client_id)
    return Response(render("client_new.html", user=user, error=error,
                           pays_choix=PAYS_CHOIX,
                           pays_defaut=pays_defaut_cabinet(conn)))


# ─── Suppression d'un dossier client ────────────────────────────────────────

def supprimer_dossier(conn, client_id):
    """Efface un dossier et tout ce qui s'y rattache. Irreversible.

    La liste des tables vient de dossier.py, qui sert deja a exporter un
    dossier complet : une seule liste a tenir a jour, et rien ne peut etre
    oublie d'un cote sans l'etre de l'autre."""
    resume = {}

    def compter(sql, params):
        cur = conn.execute(sql, params)
        return cur.rowcount if cur.rowcount and cur.rowcount > 0 else 0

    exercices = [r["id"] for r in conn.execute(
        "SELECT id FROM exercices WHERE client_id=?", (client_id,)).fetchall()]

    for table, _cols in dossier.TABLES_EXERCICE:
        if not _table_existe(conn, table) or not exercices:
            continue
        n = 0
        for eid in exercices:
            n += compter("DELETE FROM %s WHERE exercice_id=?" % table, (eid,))
        if n:
            resume[table] = n
    for table, _cols in dossier.TABLES_CLIENT:
        if not _table_existe(conn, table):
            continue
        n = compter("DELETE FROM %s WHERE client_id=?" % table, (client_id,))
        if n:
            resume[table] = n
    if exercices:
        resume["exercices"] = compter("DELETE FROM exercices WHERE client_id=?", (client_id,))

    # Comptes d'acces : on detache, et on supprime ceux qui n'avaient que ce
    # dossier. Laisser un compte client sans dossier, c'est laisser quelqu'un
    # se connecter sur du vide.
    orphelins = []
    if _table_existe(conn, "user_clients"):
        rattaches = [r["user_id"] for r in conn.execute(
            "SELECT user_id FROM user_clients WHERE client_id=?", (client_id,)).fetchall()]
        conn.execute("DELETE FROM user_clients WHERE client_id=?", (client_id,))
        for uid in rattaches:
            reste = conn.execute(
                "SELECT COUNT(*) n FROM user_clients WHERE user_id=?", (uid,)).fetchone()["n"]
            r = conn.execute("SELECT email, role FROM users WHERE id=?", (uid,)).fetchone()
            if not reste and r and r["role"] == "client":
                orphelins.append(r["email"])
                conn.execute("DELETE FROM users WHERE id=?", (uid,))
    try:
        for r in conn.execute("SELECT id, email, role FROM users WHERE client_id=?",
                              (client_id,)).fetchall():
            if r["role"] == "client" and r["email"] not in orphelins:
                orphelins.append(r["email"])
                conn.execute("DELETE FROM users WHERE id=?", (r["id"],))
            else:
                conn.execute("UPDATE users SET client_id=NULL WHERE id=?", (r["id"],))
    except Exception:
        pass

    conn.execute("DELETE FROM clients WHERE id=?", (client_id,))
    conn.commit()
    return resume, orphelins


def _table_existe(conn, table):
    try:
        return bool(conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (table,)).fetchone())
    except Exception:
        return False


def view_client_delete(req, conn, user, client_id):
    """Page de suppression d'un dossier, reservee a l'administrateur.

    On exige la saisie de la raison sociale : une boite de dialogue se clique
    sans lire, un nom se tape en connaissance de cause. Et on propose l'export
    du dossier juste avant, parce qu'une suppression regrettee n'a pas de
    retour en arriere."""
    client = conn.execute("SELECT * FROM clients WHERE id=?", (client_id,)).fetchone()
    if not client:
        return Response("Client introuvable", status="404 Not Found")
    if user["role"] != "admin":
        return Response("Accès refusé", status="403 Forbidden")

    exercices = conn.execute(
        "SELECT annee, depose_le FROM exercices WHERE client_id=? ORDER BY annee",
        (client_id,)).fetchall()
    deposes = [e["annee"] for e in exercices if e["depose_le"]]
    lignes = conn.execute(
        "SELECT COUNT(*) n FROM balance_lignes WHERE exercice_id IN "
        "(SELECT id FROM exercices WHERE client_id=?)", (client_id,)).fetchone()["n"]
    error = None

    if req.method == "POST":
        saisi = (req.form.get("confirmation") or "").strip()
        atteste = req.form.get("atteste_depot") == "1"
        if saisi.casefold() != (client["raison_sociale"] or "").strip().casefold():
            error = ("La raison sociale saisie ne correspond pas. Recopiez-la "
                     "exactement pour confirmer.")
        elif deposes and not atteste:
            error = ("Une liasse a été déposée sur cet exercice : cochez la case "
                     "pour attester que vous le supprimez en connaissance de cause.")
        else:
            resume, orphelins = supprimer_dossier(conn, client_id)
            db.journaliser(
                conn, user, "suppression_dossier", client["raison_sociale"],
                "%d exercice(s), %d ligne(s) de balance%s"
                % (len(exercices), lignes,
                   ", comptes supprimés : " + ", ".join(orphelins) if orphelins else ""))
            return redirect("/admin")

    return Response(render("client_delete.html", user=user, client=client,
                           exercices=exercices, deposes=deposes, lignes=lignes,
                           pays=profil_pays_complet(conn, client), error=error))



def view_client_dashboard(req, conn, user, client_id):
    client = conn.execute("SELECT * FROM clients WHERE id=?", (client_id,)).fetchone()
    if not client:
        return Response("Client introuvable", status="404 Not Found")
    message = None
    # Accès : admin, gestionnaire créateur du client, ou client lui-même
    if not user_can_access_client(user, client, conn):
        return Response("Accès refusé", status="403 Forbidden")
    # Taux fiscaux et sociaux saisis par le cabinet pour l'Etat du dossier.
    # Ils valent pour tous les dossiers de cet Etat : un taux de TVA est un
    # fait national. Un champ laisse vide efface la saisie et rend la main au
    # referentiel livre.
    if req.method == "POST" and req.form.get("enregistrer_taux") is not None \
            and user["role"] in ("admin", "gestionnaire"):
        code = (req.form.get("code_pays") or "").strip().upper()
        if code not in PAYS_OHADA:
            message = "Etat inconnu : aucune modification."
        else:
            source = (req.form.get("source_taux") or "").strip()[:300]
            enregistres, effaces, refuses = 0, 0, []
            for cle, libelle, nature, _aide in CHAMPS_PAYS:
                brut = (req.form.get(cle) or "").strip().replace(" ", "").replace(",", ".")
                if brut == "":
                    cur = conn.execute(
                        "DELETE FROM pays_parametres WHERE pays=? AND cle=?", (code, cle))
                    effaces += cur.rowcount if cur.rowcount and cur.rowcount > 0 else 0
                    continue
                try:
                    valeur = float(brut)
                except ValueError:
                    refuses.append(libelle)
                    continue
                if valeur < 0 or (nature == "%" and valeur > 100):
                    refuses.append(libelle)
                    continue
                conn.execute(
                    "INSERT INTO pays_parametres (pays, cle, valeur, source, maj_le, maj_par) "
                    "VALUES (?,?,?,?,datetime('now'),?) "
                    "ON CONFLICT(pays, cle) DO UPDATE SET valeur=excluded.valeur, "
                    "source=excluded.source, maj_le=excluded.maj_le, maj_par=excluded.maj_par",
                    (code, cle, "%g" % valeur, source, user["id"]))
                enregistres += 1
            conn.commit()
            bouts = []
            if enregistres:
                bouts.append("%d valeur%s enregistree%s"
                             % (enregistres, "s" if enregistres > 1 else "",
                                "s" if enregistres > 1 else ""))
            if effaces:
                bouts.append("%d effacee%s (retour au referentiel)"
                             % (effaces, "s" if effaces > 1 else ""))
            if refuses:
                bouts.append("ignoree%s car illisible%s : %s"
                             % ("s" if len(refuses) > 1 else "",
                                "s" if len(refuses) > 1 else "", ", ".join(refuses)))
            if bouts:
                phrase = " ; ".join(bouts)
                message = "%s%s pour %s." % (phrase[:1].upper(), phrase[1:],
                                             PAYS_OHADA[code].get("nom", code))
            else:
                message = "Aucune modification."

    # L'Etat du dossier ne se change plus ici : c'est une decision de cabinet,
    # qui se prend depuis le tableau de bord. Multiplier les portes d'entree
    # sur un reglage qui deplace le taux de TVA de reference et conditionne la
    # teledeclaration, c'est inviter la fausse manoeuvre.
    exercices = conn.execute(
        "SELECT * FROM exercices WHERE client_id=? ORDER BY annee DESC", (client_id,)
    ).fetchall()
    # Un utilisateur rattache a plusieurs dossiers doit pouvoir passer de
    # l'un a l'autre : sans ce lien, il restait prisonnier du premier ouvert.
    plusieurs = user["role"] == "client" and len(user_client_ids(conn, user)) > 1
    profil = profil_pays_complet(conn, client)
    # Taux effectivement retenu par les controles : il peut venir du referentiel
    # pays ou d'une surcharge saisie pour ce dossier. Afficher les deux evite de
    # chercher pourquoi un controle compare a un taux inattendu.
    taux_retenu = _revision_params(conn, client_id, client).get("taux_tva")
    return Response(render("client_dashboard.html", user=user, client=client,
                           exercices=exercices, plusieurs_clients=plusieurs,
                           pays=profil, pays_choix=PAYS_CHOIX,
                           fiabilite=fiabilite_profil(profil),
                           champs_pays=CHAMPS_PAYS,
                           saisis=profil.get("saisis") or {},
                           source_saisie=_source_saisie(profil),
                           taux_retenu=taux_retenu,
                           taux_surcharge=(taux_retenu is not None
                                           and taux_retenu != profil.get("taux_tva")),
                           verrou_annee=dossier_verrouille(conn, client_id),
                           message=message))


def _clients_visibles(conn, user, exclure=None):
    """Clients que l'utilisateur courant a le droit de rattacher."""
    if user["role"] == "admin":
        rows = conn.execute("SELECT id, raison_sociale FROM clients ORDER BY raison_sociale").fetchall()
    else:
        rows = conn.execute(
            "SELECT id, raison_sociale FROM clients WHERE created_by=? ORDER BY raison_sociale",
            (user["id"],)).fetchall()
    return [r for r in rows if r["id"] != exclure]


def _client_visible(conn, user, client_id):
    if user["role"] == "admin":
        return True
    r = conn.execute("SELECT created_by FROM clients WHERE id=?", (client_id,)).fetchone()
    return r is not None and r["created_by"] == user["id"]


def _compte_rattachable(conn, user, cible, client_id):
    """Un gestionnaire ne rattache que des comptes de son propre portefeuille.

    L'admin n'a pas de restriction. Sans ce garde-fou, un gestionnaire
    pourrait s'octroyer le compte d'un confrere en devinant son identifiant."""
    if user["role"] == "admin":
        return True
    siens = {c["id"] for c in _clients_visibles(conn, user)}
    return bool(siens & user_client_ids(conn, cible))


def _comptes_a_rattacher(conn, user, client_id):
    """Comptes clients que l'on peut rattacher a ce dossier : ceux du
    portefeuille de l'utilisateur courant qui n'y ont pas deja acces."""
    deja = {r["user_id"] for r in conn.execute(
        "SELECT user_id FROM user_clients WHERE client_id=?", (client_id,))}
    deja |= {r["id"] for r in conn.execute(
        "SELECT id FROM users WHERE role='client' AND client_id=?", (client_id,))}
    out = []
    # client_id est indispensable : user_client_ids le consulte en secours
    # quand la table user_clients ne porte encore aucun rattachement.
    for u in conn.execute(
            "SELECT id, email, client_id FROM users WHERE role='client' ORDER BY email"):
        if u["id"] in deja:
            continue
        if _compte_rattachable(conn, user, u, client_id):
            out.append(u)
    return out


def view_client_users(req, conn, user, client_id):
    """Gestion des comptes utilisateurs rattachés à un client.
    Réservée aux rôles admin et gestionnaire (créateur du client)."""
    client = conn.execute("SELECT * FROM clients WHERE id=?", (client_id,)).fetchone()
    if not client:
        return Response("Client introuvable", status="404 Not Found")
    is_admin = user["role"] == "admin"
    is_owner_gestionnaire = user["role"] == "gestionnaire" and client["created_by"] == user["id"]
    if not (is_admin or is_owner_gestionnaire):
        return Response("Accès refusé", status="403 Forbidden")

    error = None
    success = None

    # Suppression d'un utilisateur client
    if req.method == "POST" and req.form.get("action") == "delete":
        uid = req.form.get("user_id", "")
        try:
            uid = int(uid)
        except ValueError:
            uid = None
        if uid:
            target = conn.execute(
                "SELECT * FROM users WHERE id=? AND client_id=? AND role='client'",
                (uid, client_id),
            ).fetchone()
            if target:
                conn.execute("DELETE FROM sessions WHERE user_id=?", (uid,))
                conn.execute("DELETE FROM users WHERE id=?", (uid,))
                conn.commit()
                success = "Utilisateur supprimé."

    # Rattachement d'un compte existant a ce dossier. Sans cela, il fallait
    # partir du dossier ou le compte figure deja pour lui ajouter un acces :
    # depuis le dossier concerne, le geste etait impossible.
    elif req.method == "POST" and req.form.get("action") == "attacher":
        try:
            uid = int(req.form.get("user_id", ""))
        except (TypeError, ValueError):
            uid = None
        cible = conn.execute(
            "SELECT * FROM users WHERE id=? AND role='client'", (uid,)
        ).fetchone() if uid else None
        if not cible:
            error = "Choisissez un compte a rattacher."
        elif not _compte_rattachable(conn, user, cible, client_id):
            error = "Ce compte ne fait pas partie des dossiers que vous gerez."
        else:
            conn.execute(
                "INSERT OR REPLACE INTO user_clients (user_id, client_id) VALUES (?,?)",
                (cible["id"], client_id),
            )
            if not cible["client_id"]:
                conn.execute("UPDATE users SET client_id=? WHERE id=?", (client_id, cible["id"]))
            conn.commit()
            success = "%s a desormais acces a ce dossier." % cible["email"]

    # Ajout d'un nouvel utilisateur pour ce client
    elif req.method == "POST" and req.form.get("action") == "add":
        email = req.form.get("email", "").strip().lower()
        password = req.form.get("password", "").strip()
        if not email or not password:
            error = "Email et mot de passe requis."
        else:
            existing = conn.execute(
                "SELECT id FROM users WHERE lower(email)=?", (email,)
            ).fetchone()
            if existing:
                error = "Un compte avec cet email existe déjà."
            else:
                # Clients supplementaires coches dans le formulaire. Le client
                # courant reste le client principal (users.client_id), celui
                # vers lequel l'utilisateur est redirige apres connexion.
                autres = []
                for v in req.form.get_all("clients_sup") if hasattr(req.form, "get_all") else []:
                    try:
                        autres.append(int(v))
                    except (TypeError, ValueError):
                        pass
                if not autres:
                    for k, v in req.form.items():
                        if k.startswith("client_sup_") and v:
                            try:
                                autres.append(int(k[len("client_sup_"):]))
                            except ValueError:
                                pass
                db.create_user(conn, email, password, "client", client_id)
                new_id = conn.execute(
                    "SELECT id FROM users WHERE lower(email)=?", (email,)
                ).fetchone()["id"]
                cibles = set(autres) | {client_id}
                cibles = {c for c in cibles if _client_visible(conn, user, c)}
                for cid in cibles:
                    conn.execute(
                        "INSERT OR IGNORE INTO user_clients (user_id, client_id) VALUES (?,?)",
                        (new_id, cid),
                    )
                conn.commit()
                if len(cibles) > 1:
                    success = "Utilisateur créé, rattaché à %d clients." % len(cibles)
                else:
                    success = "Utilisateur créé avec succès."

    # Tous les comptes ayant acces a ce client, y compris ceux dont il n'est
    # pas le client principal.
    users_list = conn.execute(
        "SELECT DISTINCT u.id, u.email, u.created_at, u.disabled, u.client_id "
        "FROM users u LEFT JOIN user_clients uc ON uc.user_id = u.id "
        "WHERE u.role='client' AND (u.client_id=? OR uc.client_id=?) "
        "ORDER BY u.created_at", (client_id, client_id),
    ).fetchall()
    # Rattachements de chaque compte, pour affichage
    rattachements = {}
    for u in users_list:
        rows = conn.execute(
            "SELECT c.id, c.raison_sociale FROM user_clients uc "
            "JOIN clients c ON c.id = uc.client_id WHERE uc.user_id=? "
            "ORDER BY c.raison_sociale", (u["id"],),
        ).fetchall()
        rattachements[u["id"]] = rows
    autres_clients = _clients_visibles(conn, user, exclure=client_id)
    return Response(render(
        "client_users.html",
        user=user, client=client, users_list=users_list, error=error, success=success,
        rattachements=rattachements, autres_clients=autres_clients,
        comptes_a_rattacher=_comptes_a_rattacher(conn, user, client_id),
    ))


_COPY_TEXTE_SHEETS  = ("SOMMAIRE", "FICHE R1", "FICHE R2", "FICHE R3")
_COPY_MANUAL_SHEETS = ("FICHE R1", "FICHE R2", "FICHE R3")


def _copy_previous_exercice(conn, new_id: int, client_id: int) -> None:
    """Copie le sommaire et les fiches R1/R2/R3 du dernier exercice du même client
    vers le nouvel exercice pour pré-remplir les informations constantes."""
    prev = conn.execute(
        "SELECT id FROM exercices WHERE client_id=? AND id != ? ORDER BY annee DESC LIMIT 1",
        (client_id, new_id),
    ).fetchone()
    if not prev:
        return
    prev_id = prev["id"]

    # --- note_texte : SOMMAIRE + FICHE R1/R2/R3 ---
    ph = ",".join("?" * len(_COPY_TEXTE_SHEETS))
    rows = conn.execute(
        "SELECT sheet, champ, texte FROM note_texte WHERE exercice_id=? AND sheet IN (%s)" % ph,
        (prev_id, *_COPY_TEXTE_SHEETS),
    ).fetchall()
    for r in rows:
        conn.execute(
            "INSERT OR IGNORE INTO note_texte (exercice_id, sheet, champ, texte) VALUES (?,?,?,?)",
            (new_id, r["sheet"], r["champ"], r["texte"]),
        )

    # --- note3_manuel : FICHE R1/R2/R3 ---
    ph2 = ",".join("?" * len(_COPY_MANUAL_SHEETS))
    rows2 = conn.execute(
        "SELECT sheet, coord, valeur FROM note3_manuel WHERE exercice_id=? AND sheet IN (%s)" % ph2,
        (prev_id, *_COPY_MANUAL_SHEETS),
    ).fetchall()
    for r in rows2:
        conn.execute(
            "INSERT OR IGNORE INTO note3_manuel (exercice_id, sheet, coord, valeur) VALUES (?,?,?,?)",
            (new_id, r["sheet"], r["coord"], r["valeur"]),
        )

    # --- sommaire_selection (notes applicables) ---
    rows3 = conn.execute(
        "SELECT sheet, applicable FROM sommaire_selection WHERE exercice_id=?",
        (prev_id,),
    ).fetchall()
    for r in rows3:
        conn.execute(
            "INSERT OR IGNORE INTO sommaire_selection (exercice_id, sheet, applicable) VALUES (?,?,?)",
            (new_id, r["sheet"], r["applicable"]),
        )

    conn.commit()


def view_exercice_new(req, conn, user, client_id):
    client = conn.execute("SELECT * FROM clients WHERE id=?", (client_id,)).fetchone()
    if not client:
        return Response("Client introuvable", status="404 Not Found")
    if not user_can_access_client(user, client, conn):
        return Response("Accès refusé", status="403 Forbidden")
    error = None
    if req.method == "POST":
        try:
            annee = int(req.form.get("annee", "").strip())
        except ValueError:
            annee = None
        libelle = req.form.get("libelle", "").strip()
        date_debut = req.form.get("date_debut", "").strip() or None
        date_fin = req.form.get("date_fin", "").strip() or None
        f = quota_utilisateur(user)
        # Le plafond se verifie a l'ouverture d'un exercice : un dossier vide
        # ne consomme rien.
        autorise, utilises, plafond = quotas.place_disponible(
            conn, client_id, f["plafond"], f["periodicite"], annee,
            gestionnaire_id=user["id"], colonne_proprietaire="created_by")
        if not annee:
            error = "Année invalide."
        elif not autorise:
            error = quotas.message_plafond(
                f["nom"], plafond, f["periodicite"], annee, f["suivante_nom"],
                f["suivante_prix"], f["suivante_argument"],
                "Demandez à l'administrateur du cabinet de relever votre plafond "
                "depuis la page Gestionnaires.",
                avec_formule=bool(f["code"]))
        else:
            try:
                cur = conn.execute(
                    "INSERT INTO exercices (client_id, annee, libelle, date_debut, date_fin) VALUES (?,?,?,?,?)",
                    (client_id, annee, libelle or ("Exercice %d" % annee), date_debut, date_fin),
                )
                new_id = cur.lastrowid
                _copy_previous_exercice(conn, new_id, client_id)
                conn.commit()
                return redirect("/exercice/%d" % new_id)
            except Exception:
                error = "Un exercice pour cette année existe déjà."
    return Response(render("exercice_new.html", user=user, client_id=client_id, error=error))


def view_exercice(req, conn, user, exercice_id):
    exo = conn.execute("SELECT * FROM exercices WHERE id=?", (exercice_id,)).fetchone()
    if not exo:
        return Response("Exercice introuvable", status="404 Not Found")
    client = conn.execute("SELECT * FROM clients WHERE id=?", (exo["client_id"],)).fetchone()
    if not user_can_access_client(user, client, conn):
        return Response("Accès refusé", status="403 Forbidden")

    upload_msg = None
    if req.method == "POST" and req.environ.get("CONTENT_TYPE", "").startswith("multipart/form-data"):
        if b'name="fichier_xlsx_csv"' in req._raw_body:
            zip_resp = handle_xlsx_to_csv(req)
            if zip_resp is not None:
                return zip_resp
            upload_msg = "Fichier xlsx illisible : impossible de générer les CSV."
        else:
            upload_msg = handle_upload(req, conn, exercice_id)
            # Import abouti : on lance les controles et on bascule sur la page
            # de revision. C'est le moment ou les anomalies sont les plus utiles,
            # avant toute saisie manuelle. La page de revision garde un lien de
            # retour vers les etats financiers.
            if import_reussi(upload_msg):
                try:
                    lancer_revision(conn, exercice_id, exo, client)
                    return redirect("/exercice/%d/revision?import=1" % exercice_id)
                except Exception:
                    pass
    elif req.method == "POST" and req.form.get("exercice_dates_save"):
        # Dates de debut/fin d'exercice : ne sont pas saisies a la creation de
        # l'exercice (cf. exercice_new.html, qui ne demande que l'annee) -> on
        # permet de les renseigner/corriger ici. Elles alimentent le champ
        # d'entete "Exercice clos le :" / "Durée (en mois) :" sur chaque
        # feuille (cf. classeur Excel, Sommaire!M35/Q35).
        date_debut_in = req.form.get("exercice_date_debut", "").strip()
        date_fin_in = req.form.get("exercice_date_fin", "").strip()
        conn.execute(
            "UPDATE exercices SET date_debut=?, date_fin=? WHERE id=?",
            (date_debut_in or None, date_fin_in or None, exercice_id),
        )
        conn.commit()
        exo = conn.execute("SELECT * FROM exercices WHERE id=?", (exercice_id,)).fetchone()
        upload_msg = "Dates de l'exercice enregistrées."
    elif req.method == "POST" and req.form.get("sommaire_save"):
        checked_keys = [
            key for i, (key, _label, _cid) in enumerate(SOMMAIRE_SHEETS)
            if req.form.get("appl_%d" % i)
        ]
        save_sommaire_selection(conn, exercice_id, checked_keys)
        upload_msg = "Sélection des notes à imprimer (Sommaire) enregistrée."
    elif req.method == "POST" and (req.form.get("note3_sheet") or req.form.get("note_texte_sheet")):
        sheet = req.form.get("note3_sheet") or req.form.get("note_texte_sheet")
        cell_values = {k[5:]: v for k, v in req.form.items() if k.startswith("cell_")}
        champ_values = {k[6:]: v for k, v in req.form.items() if k.startswith("texte_")}
        # Boutons "+ Ajouter une ligne" : name="ajouter_<CLE_COMPTEUR>", incremente
        # le compteur de lignes dynamiques correspondant (voir NOTE 32/33/16C).
        for k, v in req.form.items():
            if k.startswith("ajouter_") and v:
                compteur = k[len("ajouter_"):]
                cell_values[compteur] = ce._num(cell_values.get(compteur, 0)) + 1
        if cell_values:
            save_note3_manual(conn, exercice_id, sheet, cell_values)
        if champ_values:
            save_note_texte(conn, exercice_id, sheet, champ_values)
        upload_msg = "Saisie enregistrée (%s)." % sheet

    # Duree de l'exercice en mois (champ d'entete "Durée (en mois) :" présent
    # sur chaque feuille du classeur Excel, lignes 1-6) : calculee a partir de
    # date_debut/date_fin de l'exercice quand elles sont renseignees.
    exo_duree_mois = ""
    try:
        if exo["date_debut"] and exo["date_fin"]:
            d1 = datetime.strptime(str(exo["date_debut"])[:10], "%Y-%m-%d")
            d2 = datetime.strptime(str(exo["date_fin"])[:10], "%Y-%m-%d")
            mois = (d2.year - d1.year) * 12 + (d2.month - d1.month) + 1
            exo_duree_mois = mois
    except Exception:
        exo_duree_mois = ""

    balN = load_balance(conn, exercice_id, "N")
    balN1 = load_balance(conn, exercice_id, "N1")
    tftn = load_tft_detail(conn, exercice_id, "N")
    tftn1 = load_tft_detail(conn, exercice_id, "N1")

    bilan = ce.compute_sheet("BILAN", balN, balN1) if balN else {}
    resultat = ce.compute_sheet("RESULTAT", balN, balN1) if balN else {}
    tft = ce.compute_sheet("TFT", balN, balN1, tftn, tftn1) if balN else {}

    note3_manual = load_note3_manual(conn, exercice_id)
    note_texte = load_note_texte(conn, exercice_id)
    note3a, note3c, note3cbis, note3d, note3b = compute_note3(balN, note3_manual)
    for r in note3b:
        r["nature_contrat"] = note_texte.get("NOTE 3B", {}).get("nature_contrat_%d" % r["row"], "")
    note3e = compute_note3e(note3_manual, note_texte)
    notes_lot_a = compute_notes_lot_a(balN, balN1, note3_manual)
    notes_lot_b = compute_notes_lot_b(balN, balN1, note3_manual)
    notes_lot_c = compute_notes_lot_c(balN, balN1, note3_manual)
    tables_lot_d = compute_notes_lot_d(balN, balN1, note3_manual, note_texte)
    note31 = compute_note31(balN, balN1, note3_manual, resultat)
    note34 = compute_note34(bilan, resultat, tft, balN, balN1, tftn, tftn1)
    note1 = compute_note1(note3_manual)
    note32 = compute_note32(note3_manual, note_texte)
    note33 = compute_note33(note3_manual, note_texte)
    note16c = compute_note16c(note3_manual, note_texte)
    note30 = compute_note30(note3_manual, note_texte)
    note27b_rows, note27b_side = compute_note27b(note3_manual)
    note13 = compute_note13(note3_manual, note_texte)
    note21 = compute_note21(balN, balN1, note3_manual, note_texte)

    bilan_actif = extract_bilan_actif(bilan)
    bilan_passif = extract_bilan_passif(bilan)
    resultat_lines = extract_resultat_full(resultat)
    tft_lines = extract_lines(tft, "TFT", [
        ("Trésorerie nette au 1er janvier (A)", 10, "I", "J"),
        ("Capacité d'Autofinancement Globale (CAFG)", 12, "I", "J"),
        ("Variation Actif circulant HAO", 13, "I", "J"),
        ("Variation des stocks", 14, "I", "J"),
        ("Variation des créances", 15, "I", "J"),
        ("Variation du passif circulant", 16, "I", "J"),
        ("Flux de trésorerie des activités opérationnelles (B)", 19, "I", "J"),
        ("Décaissements liés aux immobilisations", 21, "I", "J"),
        ("Encaissements liés aux cessions d'immobilisations", 22, "I", "J"),
        ("Décaissements liés aux acquisitions financières", 23, "I", "J"),
        ("Encaissements liés aux cessions financières", 24, "I", "J"),
        ("Variation des autres actifs immobilisés", 25, "I", "J"),
        ("Flux de trésorerie des activités d'investissement (C)", 26, "I", "J"),
        ("Augmentations de capital par apports nouveaux", 28, "I", "J"),
        ("Subventions d'investissement reçues", 29, "I", "J"),
        ("Prélèvements sur le capital", 30, "I", "J"),
        ("Distributions de dividendes versées", 31, "I", "J"),
        ("Flux activités de financement par capitaux propres (D)", 32, "I", "J"),
        ("Emprunts et autres dettes financières", 34, "I", "J"),
        ("Remboursements des emprunts et autres dettes financières", 35, "I", "J"),
        ("Variation des autres dettes financières", 36, "I", "J"),
        ("Flux activités de financement par capitaux étrangers (E)", 37, "I", "J"),
        ("Flux de trésorerie provenant des activités de financement (D+E=F)", 38, "I", "J"),
        ("Variation de la trésorerie nette de la période (B+C+F)", 39, "I", "J"),
        ("Trésorerie nette au 31 décembre", 40, "I", "J"),
    ])

    comp_tva = compute_comp_tva(note3_manual)
    comp_tva2 = compute_comp_tva2(note3_manual)
    suppl1 = compute_suppl1(note3_manual, note_texte)
    suppl2 = compute_suppl2(note3_manual, note_texte)
    suppl3 = compute_suppl3(note3_manual)
    suppl4 = compute_suppl4(note3_manual, note_texte)
    suppl5 = compute_suppl5(note3_manual)
    suppl6 = compute_suppl6(note3_manual)
    suppl7 = compute_suppl7(note3_manual)
    comp_charges = compute_comp_charges(balN, balN1)
    notes_dgi_ins_recap = compute_notes_dgi_ins_recap(
        comp_charges, comp_tva, comp_tva2, suppl1, suppl2, suppl3, suppl4,
        suppl5, suppl6, suppl7, note3_manual, note_texte,
    )

    # SOMMAIRE — selection manuelle des feuilles a imprimer (cf. classeur
    # Excel, feuille Sommaire, cellule O17 : "seules les feuilles cochees ici
    # seront imprimees"). FICHE R4 reprend exactement ces memes cases sous
    # forme de colonnes A / N-A (cf. formules =IF(Sommaire!xx=TRUE,"x","")).
    sommaire_sel = load_sommaire_selection(conn, exercice_id)
    hidden_card_ids = [cid for key, _label, cid in SOMMAIRE_SHEETS if not sommaire_sel.get(key, True)]
    fiche_r4_rows = [
        {"key": key, "label": label, "applicable": sommaire_sel.get(key, True)}
        for key, label, _cid in SOMMAIRE_SHEETS
    ]
    garde = note_texte.get("GARDE", {})
    sommaire_info = note_texte.get("SOMMAIRE", {})
    fiche_r1 = note_texte.get("FICHE R1", {})
    fiche_r2 = note_texte.get("FICHE R2", {})
    fiche_r3 = note_texte.get("FICHE R3", {})

    # FICHE R2 — codes statistiques ZX/ZY/ZZ1 (Forme juridique, Régime
    # fiscal, Pays du siège social) recalculés à partir des choix faits sur
    # SOMMAIRE, comme dans le classeur d'origine (Q9/Q11/Q13 = INDEX/MATCH
    # sur les tables Code!FormeJuridique/RegimeFiscal/PaysSiege). Le champ
    # "Contrôle de l'Entité" (ZX dans le libellé mais une saisie indépendante
    # côté FICHE R2!W11) est lui une saisie manuelle classique (texte_*).
    fiche_r2_zx = ""
    forme_label = sommaire_info.get("forme_juridique", "")
    if forme_label in FORME_JURIDIQUE_CHOICES:
        agrement_flag = "1" if sommaire_info.get("agrement_prioritaire") == "Oui" else "0"
        forme_code = str(FORME_JURIDIQUE_CHOICES.index(forme_label))
        fiche_r2_zx = agrement_flag + forme_code

    fiche_r2_zy = ""
    regime_label = sommaire_info.get("regime_fiscal", "")
    if regime_label in REGIME_FISCAL_CHOICES:
        fiche_r2_zy = str(REGIME_FISCAL_CHOICES.index(regime_label) + 1)

    fiche_r2_zz1 = PAYS_SIEGE_CODES.get(sommaire_info.get("pays_siege", ""), "")

    fiche_r2_premiere_annee = sommaire_info.get("annee_premier_exercice", "")

    # Nombre de lignes d'un tableau dynamique : le compteur enregistre, mais
    # jamais moins que le rang de la derniere ligne effectivement saisie. Sans
    # ce garde-fou, abaisser une valeur par defaut masquerait des lignes deja
    # renseignees — elles resteraient en base, invisibles et non exportees.
    def _n_lignes(feuille, compteur, donnees, prefixe, champs, defaut=1):
        try:
            n = int(ce._num(note3_manual.get(feuille, {}).get(compteur, 0)))
        except (TypeError, ValueError):
            n = 0
        rempli = 0
        for i in range(1, 101):
            if any(str(donnees.get("%s_%d_%s" % (prefixe, i, c), "") or "").strip()
                   for c in champs):
                rempli = i
        return max(n, rempli, defaut)

    # Tableau "Activité de l'entité" : % de chaque activité = montant/total
    # (Excel AH28=IFERROR(Y28/$Y$30,"")), + ligne TOTAL (Y30/AH30). La ligne
    # "Divers" est stockee hors numerotation pour rester en dernier.
    n_activites = _n_lignes("FICHE R2", "_N_ACTIVITE", fiche_r2, "activite",
                            ("designation", "montant", "code"),
                            FICHE_R2_ACTIVITES_ROWS)
    fiche_r2_activites_rows = list(range(1, n_activites + 1))
    fiche_r2_activite_montants = {
        i: ce._num(fiche_r2.get("activite_%d_montant" % i, ""))
        for i in fiche_r2_activites_rows
    }
    divers_montant = ce._num(fiche_r2.get("activite_divers_montant", ""))
    fiche_r2_activite_total = sum(fiche_r2_activite_montants.values()) + divers_montant
    fiche_r2_activite_pct = {}
    for i, montant in fiche_r2_activite_montants.items():
        if fiche_r2_activite_total:
            fiche_r2_activite_pct[i] = round(montant / fiche_r2_activite_total * 100, 2)
        else:
            fiche_r2_activite_pct[i] = None
    fiche_r2_divers_pct = (round(divers_montant / fiche_r2_activite_total * 100, 2)
                           if fiche_r2_activite_total else None)

    # FICHE R1 — "Domiciliations bancaires" : tableau a lignes dynamiques
    # (Banque / N° de compte), meme mecanisme "+ Ajouter une ligne" que les
    # autres notes (compteur "_N_BANQUE" stocke en note3_manual, valeurs en
    # texte libre stockees en note_texte).
    n_banques = int(ce._num(note3_manual.get("FICHE R1", {}).get("_N_BANQUE", 1))) or 1
    fiche_r1_banques = [
        {
            "idx": i,
            "banque": fiche_r1.get("banque_nom_%d" % i, ""),
            "compte": fiche_r1.get("banque_compte_%d" % i, ""),
        }
        for i in range(n_banques)
    ]

    # FICHE R3 — "Dirigeants" et "Membres du Conseil d'Administration" :
    # mêmes tableaux à lignes dynamiques que la Fiche R1 (Banque/N° compte),
    # un compteur "+ Ajouter une ligne" indépendant par sous-groupe.
    n_dirigeants = _n_lignes("FICHE R3", "_N_DIRIGEANT", fiche_r3, "dirigeant",
                             ("nom", "nationalite", "qualite", "nif", "adresse"),
                             FICHE_R3_DIRIGEANTS_ROWS)
    n_admin = _n_lignes("FICHE R3", "_N_ADMIN", fiche_r3, "admin",
                        ("nom", "structure", "qualite", "adresse"),
                        FICHE_R3_ADMIN_ROWS)
    fiche_r3_dirigeants_rows = range(1, n_dirigeants + 1)
    fiche_r3_admin_rows = range(1, n_admin + 1)

    return Response(render(
        "exercice_view.html", user=user, client=client, exo=exo, exo_duree_mois=exo_duree_mois,
        pays=profil_pays_complet(conn, client), edi_dispo=teledeclaration_disponible(client),
        balN=balN, balN1=balN1, tftn=tftn, tftn1=tftn1, upload_msg=upload_msg,
        bilan_actif=bilan_actif, bilan_passif=bilan_passif, resultat_lines=resultat_lines,
        tft_lines=tft_lines,
        note3a=note3a, note3a_cols=NOTE3A_COLS,
        note3c=note3c, note3c_cols=NOTE3C_COLS,
        note3cbis=note3cbis, note3cbis_cols=NOTE3CBIS_COLS,
        note3d=note3d, note3d_cols=NOTE3D_COLS,
        note3b=note3b, note3b_cols=NOTE3B_COLS,
        note3e=note3e,
        notes_lot_a=notes_lot_a, notes_lot_a_defs=NOTES_LOT_A,
        notes_lot_b=notes_lot_b, notes_lot_b_defs=NOTES_LOT_B,
        notes_lot_c=notes_lot_c, notes_lot_c_defs=NOTES_LOT_C,
        tables_lot_d=tables_lot_d,
        note31=note31, note31_cols=NOTE31_COLS, note31_col_labels=NOTE31_COL_LABELS,
        note34=note34,
        note1=note1,
        note32=note32, note33=note33, note16c=note16c, note30=note30,
        note27b_rows=note27b_rows, note27b_cols=NOTE27B_COLS, note27b_side=note27b_side,
        note13=note13, listes_note13=LISTES_NOTE13,
        note21=note21,
        note_texte=note_texte, notes_texte_defs=NOTES_TEXTE_DEFS,
        commentaire_defs=COMMENTAIRE_DEFS,
        commentaire_map={k: fields for k, _label, fields in COMMENTAIRE_DEFS},
        comp_tva=comp_tva,
        comp_tva2=comp_tva2,
        suppl1=suppl1,
        suppl2=suppl2,
        suppl3=suppl3,
        suppl4=suppl4,
        suppl5=suppl5,
        suppl6=suppl6,
        suppl7=suppl7,
        comp_charges=comp_charges,
        notes_dgi_ins_recap=notes_dgi_ins_recap,
        sommaire_sel=sommaire_sel, sommaire_sheets=SOMMAIRE_SHEETS,
        xml_exclus=feuilles_hors_xml(conn, exercice_id)[1],
        hidden_card_ids=hidden_card_ids, fiche_r4_rows=fiche_r4_rows,
        garde=garde, garde_documents=GARDE_DOCUMENTS,
        sommaire_info=sommaire_info, sommaire_champs=SOMMAIRE_CHAMPS,
        sommaire_select_champs={
            "agrement_prioritaire": OUI_NON_CHOICES,
            "forme_juridique": FORME_JURIDIQUE_CHOICES,
            "regime_fiscal": REGIME_FISCAL_CHOICES,
            "pays_siege": PAYS_SIEGE_CHOICES,
        },
        fiche_r1=fiche_r1, fiche_r1_champs=FICHE_R1_CHAMPS, fiche_r1_banques=fiche_r1_banques,
        fiche_r2=fiche_r2, fiche_r3=fiche_r3,
        fiche_r2_activites_rows=fiche_r2_activites_rows,
        fiche_r2_divers_pct=fiche_r2_divers_pct,
        n_activites=n_activites, n_dirigeants=n_dirigeants, n_admin=n_admin,
        type_controle_choices=TYPE_CONTROLE_CHOICES,
        fiche_r2_zx=fiche_r2_zx, fiche_r2_zy=fiche_r2_zy, fiche_r2_zz1=fiche_r2_zz1,
        fiche_r2_premiere_annee=fiche_r2_premiere_annee,
        fiche_r2_activite_pct=fiche_r2_activite_pct,
        fiche_r2_activite_total=fiche_r2_activite_total,
        fiche_r3_dirigeants_rows=fiche_r3_dirigeants_rows,
        fiche_r3_admin_rows=fiche_r3_admin_rows,
        ciap_choices=CIAP_CHOICES,
    ))


# Messages retournes par handle_upload en cas d'echec : ils ne doivent pas
# declencher la bascule vers la revision.
_IMPORT_ECHECS = (
    "Aucun fichier reçu.",
    "Fichier CSV vide ou illisible.",
)


def import_reussi(msg):
    """Vrai si le message de handle_upload correspond a un import abouti."""
    if not msg:
        return False
    if msg in _IMPORT_ECHECS:
        return False
    return not msg.startswith("Fichier xlsx illisible")


def handle_upload(req, conn, exercice_id):
    body = req._raw_body
    ctype = req.environ.get("CONTENT_TYPE", "")
    boundary = ctype.split("boundary=")[-1].encode()
    parts = body.split(b"--" + boundary)
    periode = "N"
    upload_type = "balance"
    file_bytes = None
    for part in parts:
        if b'name="periode"' in part:
            periode = part.split(b"\r\n\r\n", 1)[-1].strip(b"\r\n -").decode("utf-8", "replace") or "N"
        if b'name="type"' in part:
            upload_type = part.split(b"\r\n\r\n", 1)[-1].strip(b"\r\n -").decode("utf-8", "replace") or "balance"
        if b"filename=" in part and (
            b'name="fichier"' in part or b'name="fichier_tft"' in part or b'name="fichier_xlsx"' in part
        ):
            header, _, content = part.partition(b"\r\n\r\n")
            file_bytes = content.rstrip(b"\r\n--")
            if b'name="fichier_tft"' in part:
                upload_type = "tft_detail"
            elif b'name="fichier_xlsx"' in part:
                upload_type = "xlsx_import"
    if not file_bytes:
        return "Aucun fichier reçu."

    if upload_type == "xlsx_import":
        try:
            parsed = parse_xlsx_import(file_bytes)
        except Exception as exc:
            return "Fichier xlsx illisible : %s" % exc
        nb_bal, nb_tft = 0, 0
        for p, rows in parsed["balance"].items():
            conn.execute("DELETE FROM balance_lignes WHERE exercice_id=? AND periode=?", (exercice_id, p))
            for r in rows:
                conn.execute(
                    "INSERT INTO balance_lignes (exercice_id, periode, compte, designation, be_debit, be_credit, "
                    "mvt_debit, mvt_credit, bs_debit, bs_credit) VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (exercice_id, p, r["compte"], r["designation"],
                     ce._num(r["be_debit"]), ce._num(r["be_credit"]),
                     ce._num(r["mvt_debit"]), ce._num(r["mvt_credit"]),
                     ce._num(r["bs_debit"]), ce._num(r["bs_credit"])),
                )
            nb_bal += len(rows)
        for p, rows in parsed["tft"].items():
            conn.execute("DELETE FROM tft_detail_lignes WHERE exercice_id=? AND periode=?", (exercice_id, p))
            for r in rows:
                conn.execute(
                    "INSERT INTO tft_detail_lignes (exercice_id, periode, compte, designation, be_debit, be_credit, "
                    "mvt_debit, mvt_credit, bs_debit, bs_credit) VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (exercice_id, p, r["compte"], r["designation"],
                     ce._num(r["be_debit"]), ce._num(r["be_credit"]),
                     ce._num(r["mvt_debit"]), ce._num(r["mvt_credit"]),
                     ce._num(r["bs_debit"]), ce._num(r["bs_credit"])),
                )
            nb_tft += len(rows)
        conn.commit()
        alerts = compute_controles_xlsx(parsed)
        msg = ("Fichier xlsx importé : %d ligne(s) de balance (N+N-1), %d ligne(s) de détail TFT (N+N-1)."
               % (nb_bal, nb_tft))
        if alerts:
            msg += " ⚠️ Anomalies détectées — " + " | ".join(alerts)
        else:
            msg += " Aucune anomalie détectée par les contrôles intégrés (équilibre, comptes à éclater)."
        return msg

    periode = "N1" if "N1" in periode else "N"
    rows = parse_csv_balance(file_bytes)
    if not rows:
        return "Fichier CSV vide ou illisible."

    table = "tft_detail_lignes" if upload_type == "tft_detail" else "balance_lignes"
    conn.execute("DELETE FROM %s WHERE exercice_id=? AND periode=?" % table, (exercice_id, periode))
    for r in rows:
        conn.execute(
            "INSERT INTO %s (exercice_id, periode, compte, designation, be_debit, be_credit, "
            "mvt_debit, mvt_credit, bs_debit, bs_credit) VALUES (?,?,?,?,?,?,?,?,?,?)" % table,
            (
                exercice_id, periode, r["compte"], r["designation"],
                ce._num(r["be_debit"]), ce._num(r["be_credit"]),
                ce._num(r["mvt_debit"]), ce._num(r["mvt_credit"]),
                ce._num(r["bs_debit"]), ce._num(r["bs_credit"]),
            ),
        )
    conn.commit()
    label = "détail TFT" if upload_type == "tft_detail" else "balance"
    return "%d lignes (%s) importées pour la période %s." % (len(rows), label, periode)


# Feuilles que l'application calcule directement en Python, parce que leurs
# formules n'ont pas pu etre extraites du classeur (references croisees,
# formules matricielles, plages nommees) : COMP-CHARGES, NOTE 31 et NOTE 34.
# Leurs valeurs n'etaient connues que de l'ecran et du classeur recalcule ;
# le fichier XML, lui, partait vide sur ces trois etats. La passerelle
# ci-dessous les transforme en caches de cellules, comme les feuilles du
# moteur, pour que l'export EDI porte exactement ce qui est affiche.
FEUILLES_PYTHON = ("COMP-CHARGES", "NOTE 31", "NOTE 34", "NOTE 27B")


def caches_feuilles_python(balN, balN1, tftn, tftn1, manual, bilan, resultat, tft):
    """Caches {feuille: {coordonnee: valeur}} des feuilles calculees en Python."""
    caches = {}
    if not balN:
        return caches

    # COMP-CHARGES : G = exercice N, H = N-1, I = variation en valeur, J = %
    try:
        for r in (compute_comp_charges(balN, balN1) or {}).get("rows", []):
            cible = caches.setdefault("COMP-CHARGES", {})
            cible["G%d" % r["row"]] = r.get("g")
            cible["H%d" % r["row"]] = r.get("h")
            cible["I%d" % r["row"]] = r.get("var_valeur")
            if r.get("var_pct") not in (None, ""):
                cible["J%d" % r["row"]] = r["var_pct"]
    except Exception:
        pass

    # NOTE 31 : colonnes G a K = exercices N a N-4
    try:
        for r in compute_note31(balN, balN1, manual, resultat) or []:
            cible = caches.setdefault("NOTE 31", {})
            for col, val in (r.get("vals") or {}).items():
                if val not in (None, ""):
                    cible["%s%d" % (col, r["row"])] = val
    except Exception:
        pass

    # NOTE 27B : feuille de saisie dont tous les agregats (totaux par
    # categorie, masse salariale, "Total frais de personnel ligne RK") sont
    # calcules en Python. Sans cette reprise, le total RK partait vide.
    try:
        lignes, bloc = compute_note27b(manual)
        cible = caches.setdefault("NOTE 27B", {})
        for r in lignes or ():
            for col, val in (r.get("vals") or {}).items():
                if val not in (None, ""):
                    cible["%s%d" % (col, r["row"])] = val
        if bloc:
            if bloc.get("total") not in (None, ""):
                cible["R25"] = bloc["total"]
            if bloc.get("b") not in (None, ""):
                cible["R22"] = bloc["b"]
            if bloc.get("c") not in (None, ""):
                cible["R24"] = bloc["c"]
    except Exception:
        pass

    # NOTE 34 : F = annee N, G = annee N-1, H = variation
    try:
        for r in compute_note34(bilan, resultat, tft, balN, balN1, tftn, tftn1) or []:
            cible = caches.setdefault("NOTE 34", {})
            for col in ("F", "G", "H"):
                if r.get(col) not in (None, ""):
                    cible["%s%d" % (col, r["row"])] = r[col]
    except Exception:
        pass

    return caches


EXPORT_TEMPLATE_PATH = os.path.join(STATIC_DIR, "export_template.xlsx")

# Feuilles du classeur modele qui ne font pas partie de la liasse : feuilles
# de parametrage, referentiels et feuilles de travail de la macro officielle.
# Elles sont les seules a etre retirees du fichier exporte ; toutes les
# autres, calculees ou saisies, sont conservees.
EXPORT_FEUILLES_TECHNIQUES = (
    "Export XML", "tableaux", "champs fixes", "champs variables", "export",
)

# Feuilles sources du classeur : elles portent les tableaux Excel BalanceN,
# BalanceN1, TFTN et TFTN1 sur lesquels s'appuient pres de 16 000 formules du
# modele (COMP-CHARGES, Contrôle Mouvement, TBFT, FICHE R4...). Elles sont
# remplies avec la balance du client, apres effacement des donnees de
# demonstration livrees avec le modele.
#   (feuille, tableau, ligne d'en-tete, 1re colonne de donnees,
#    nombre de colonnes de donnees, colonne "Table" codifiee, colonnes a formule)
EXPORT_TABLES_SOURCE = (
    ("TABLE DE CONVERSION", "BalanceN",   8,  1, 8, 9,    (10, 11, 12)),
    ("TABLE DE CONVERSION", "BalanceN1",  8, 14, 8, 22,   (23, 24, 25)),
    ("Table TFT",           "TFTN",      13,  1, 6, None, (7, 8)),
    ("Table TFT",           "TFTN1",     13, 10, 6, None, (16, 17)),
)


# Fonctions definies par la macro du classeur d'origine (.xlsm). Un fichier
# .xlsx ne les connait pas : la formule afficherait #NOM?. Elles ne servent
# qu'au controle de licence du modele, sans objet dans un export.
_MACROS_CLASSEUR = re.compile(r"\b(creerLicence|GetValeur|SaveAsXMLData)\s*\(", re.I)


def _neutraliser_macros(wb):
    """Vide les formules qui appellent une macro du classeur d'origine."""
    n = 0
    for nom in wb.sheetnames:
        for ligne in wb[nom].iter_rows():
            for cel in ligne:
                texte = getattr(cel.value, "text", cel.value)
                if isinstance(texte, str) and _MACROS_CLASSEUR.search(texte):
                    cel.value = None
                    n += 1
    return n


def _lignes_source(conn, exercice_id, table, periode):
    """Lignes brutes d'une balance, dans l'ordre des colonnes du classeur."""
    rows = conn.execute(
        "SELECT * FROM %s WHERE exercice_id=? AND periode=? ORDER BY compte" % table,
        (exercice_id, periode),
    ).fetchall()
    mappings = mappings_exercice(conn, exercice_id)
    out = []
    for r in rows:
        out.append((
            [r["compte"], r["designation"],
             ce._num(r["be_debit"]) or None, ce._num(r["be_credit"]) or None,
             ce._num(r["mvt_debit"]) or None, ce._num(r["mvt_credit"]) or None,
             ce._num(r["bs_debit"]) or None, ce._num(r["bs_credit"]) or None],
            ce._table_codifiee(r["compte"], mappings),
        ))
    return out


def _remplir_tables_source(wb, conn, exercice_id):
    """Recopie la balance du client dans les tableaux sources du classeur.

    Sans cela, les formules du modele travaillent sur la balance de
    demonstration livree avec le fichier, ou ne trouvent plus leur tableau du
    tout si la feuille a ete supprimee."""
    from openpyxl.utils import get_column_letter

    donnees = {
        "BalanceN":  _lignes_source(conn, exercice_id, "balance_lignes", "N"),
        "BalanceN1": _lignes_source(conn, exercice_id, "balance_lignes", "N1"),
        "TFTN":      _lignes_source(conn, exercice_id, "tft_detail_lignes", "N"),
        "TFTN1":     _lignes_source(conn, exercice_id, "tft_detail_lignes", "N1"),
    }

    for feuille, nom, entete, col0, nb_data, col_table, cols_f in EXPORT_TABLES_SOURCE:
        if feuille not in wb.sheetnames:
            continue
        ws = wb[feuille]
        tbl = ws.tables.get(nom) if hasattr(ws.tables, "get") else None
        lignes = donnees.get(nom) or []

        # Modeles de formules, pris sur la premiere ligne de donnees du modele.
        modeles = {}
        for c in cols_f:
            v = ws.cell(row=entete + 1, column=c).value
            modeles[c] = getattr(v, "text", v)

        derniere = entete + 1
        if tbl is not None and ":" in str(tbl.ref):
            try:
                derniere = int("".join(ch for ch in tbl.ref.split(":")[1] if ch.isdigit()))
            except ValueError:
                pass
        derniere = max(derniere, entete + len(lignes))

        colonnes = list(range(col0, col0 + nb_data)) + list(cols_f)
        if col_table:
            colonnes.append(col_table)
        for r in range(entete + 1, derniere + 1):
            for c in colonnes:
                ws.cell(row=r, column=c).value = None

        for i, (valeurs, code_table) in enumerate(lignes):
            r = entete + 1 + i
            for j, v in enumerate(valeurs):
                ws.cell(row=r, column=col0 + j).value = v
            if col_table:
                ws.cell(row=r, column=col_table).value = code_table
            for c in cols_f:
                if modeles.get(c):
                    ws.cell(row=r, column=c).value = modeles[c]

        if tbl is not None:
            fin = entete + max(len(lignes), 1)
            derniere_col = max(colonnes)
            tbl.ref = "%s%d:%s%d" % (get_column_letter(col0), entete,
                                     get_column_letter(derniere_col), fin)

# Correspondance entre les codes de champ de la DGI et les cellules du
# classeur, extraite des feuilles "tableaux", "champs fixes" et "champs
# variables" du modele officiel. Elle permet d'ecrire dans le fichier exporte
# les zones de texte des notes litteraires et des fiches d'identification, qui
# sont stockees par nom de champ et non par coordonnee.
_CELLULES_LIASSE = None


def cellules_liasse():
    global _CELLULES_LIASSE
    if _CELLULES_LIASSE is None:
        try:
            with open(os.path.join(BASE_DIR, "cellules_liasse.json"), encoding="utf-8") as fh:
                _CELLULES_LIASSE = json.load(fh)
        except Exception:
            _CELLULES_LIASSE = {"champs": {}, "colonnes": {}}
    return _CELLULES_LIASSE


_COORD_CELLULE = re.compile(r"^[A-Z]{1,3}[0-9]{1,5}$")
_COORD_PARTS = re.compile(r"^([A-Z]{1,3})([0-9]{1,5})$")


def _coord_decalee(coord, insertions):
    """Coordonnee d'une cellule apres insertion de lignes dans la feuille."""
    if not insertions:
        return coord
    m = _COORD_PARTS.match(str(coord))
    if not m:
        return coord
    colonne, ligne = m.group(1), int(m.group(2))
    decalage = sum(n for depart, n in insertions if ligne >= depart)
    return "%s%d" % (colonne, ligne + decalage) if decalage else coord


def _coord_origine(coord, insertions):
    """Coordonnee correspondante dans le modele, avant insertion de lignes.

    Retourne None si la cellule appartient a une ligne ajoutee : elle n'a pas
    d'equivalent dans le modele, donc aucune formule a preserver."""
    if not insertions:
        return coord
    m = _COORD_PARTS.match(str(coord))
    if not m:
        return coord
    colonne, ligne = m.group(1), int(m.group(2))
    decalage = 0
    for depart, n in sorted(insertions):
        if ligne >= depart + n:
            decalage += n
        elif ligne >= depart:
            return None
    return "%s%d" % (colonne, ligne - decalage) if decalage else coord


# Reference de cellule dans une formule : colonne (eventuellement figee par
# un $), puis ligne. On ecarte ce qui suit un "!" (reference a une autre
# feuille, qui ne bouge pas) et ce qui est suivi d'une parenthese (nom de
# fonction comme LOG10(...)).
_REF_FORMULE = re.compile(r"(?<![A-Za-z0-9_$!])(\$?)([A-Z]{1,3})(\$?)([0-9]{1,5})(?![0-9(])")


def _decaler_formules(ws, depart, n):
    """Decale de n lignes les references des formules situees a partir de
    depart, comme le fait Excel lors d'une insertion de lignes.

    openpyxl insere les lignes sans toucher aux formules : le sous-total
    d'une note continuerait de sommer les anciennes lignes et la colonne de
    variation renverrait a la ligne precedente."""
    def _reecrire(formule):
        morceaux = formule.split('"')
        for i in range(0, len(morceaux), 2):      # hors chaines de caracteres
            def _sub(m):
                ligne = int(m.group(4))
                if ligne < depart:
                    return m.group(0)
                return "%s%s%s%d" % (m.group(1), m.group(2), m.group(3), ligne + n)
            morceaux[i] = _REF_FORMULE.sub(_sub, morceaux[i])
        return '"'.join(morceaux)

    for ligne in ws.iter_rows():
        for cel in ligne:
            v = cel.value
            texte = getattr(v, "text", v)
            if not (isinstance(texte, str) and texte.startswith("=")):
                continue
            nouveau = _reecrire(texte)
            if nouveau == texte:
                continue
            if hasattr(v, "text"):
                v.text = nouveau
            else:
                cel.value = nouveau


def _formule_decalee(formule, ligne_source, ligne_cible, colonne):
    """Recopie une formule d'une ligne a une autre, references ajustees."""
    if ligne_cible == ligne_source:
        return formule
    try:
        from openpyxl.formula.translate import Translator
        return Translator(formule, origin="%s%d" % (colonne, ligne_source)) \
            .translate_formula("%s%d" % (colonne, ligne_cible))
    except Exception:
        return formule


def _etendre_tableaux(wb, plan):
    """Insere dans le classeur les lignes de detail supplementaires.

    Le modele ne reserve qu'une ou deux lignes par tableau ajoutable, le total
    venant juste en dessous. Un inventaire d'immobilisations en compte souvent
    plusieurs dizaines : sans insertion, les lignes ecraseraient le total et
    la suite de la feuille. Les totaux du classeur sont des sommes dynamiques
    (INDIRECT/ADDRESS) justement prevues pour suivre l'insertion.

    Les entrees du plan sont traitees dans l'ordre, leurs lignes de depart
    tenant deja compte des insertions faites au-dessus sur la meme feuille."""
    insertions = {}
    for entree in plan:
        n = entree.get("a_inserer") or 0
        feuille = entree["feuille"]
        if n <= 0 or feuille not in wb.sheetnames or not entree.get("base"):
            continue
        ws = wb[feuille]
        base = entree["base"]
        depart = base + (entree["lignes"] - n)
        nb_col = ws.max_column
        fusions_modele = [(r.min_col, r.max_col) for r in ws.merged_cells.ranges
                          if r.min_row == base and r.max_row == base and r.max_col > r.min_col]
        anciennes = [str(r) for r in ws.merged_cells.ranges]
        styles = [copy.copy(ws.cell(row=base, column=c)._style)
                  for c in range(1, nb_col + 1)]
        # Formules propres a une ligne de detail (total de la ligne, valeur
        # residuelle, plus ou moins-value) : elles doivent suivre chaque ligne
        # ajoutee, sinon le total de la colonne ne somme qu'une seule ligne.
        formules = {}
        for c in range(1, nb_col + 1):
            v = ws.cell(row=base, column=c).value
            v = getattr(v, "text", v)
            if isinstance(v, str) and v.startswith("="):
                formules[c] = v
        hauteur = ws.row_dimensions[base].height

        ws.insert_rows(depart, n)
        _decaler_formules(ws, depart, n)

        # openpyxl ne deplace pas les cellules fusionnees lors d'une
        # insertion : sans cette reprise, la fusion du total resterait sur la
        # premiere ligne inseree et en bloquerait l'ecriture.
        from openpyxl.utils import get_column_letter
        from openpyxl.worksheet.cell_range import CellRange
        avant = {}
        for ligne in ws.iter_rows():
            for cel in ligne:
                if cel.value is not None and cel.__class__.__name__ != "MergedCell":
                    avant[(cel.row, cel.column)] = cel.value
        for ref in anciennes:
            try:
                ws.unmerge_cells(ref)
            except Exception:
                pass
        nouvelles = []
        for ref in anciennes:
            rng = CellRange(ref)
            if rng.min_row >= depart:
                rng.shift(row_shift=n)
            elif rng.max_row >= depart:
                rng.expand(down=n)
            nouvelles.append(str(rng))
        for r in range(depart, depart + n):
            for c1, c2 in fusions_modele:
                nouvelles.append("%s%d:%s%d" % (get_column_letter(c1), r,
                                                get_column_letter(c2), r))
        # openpyxl vide certaines cellules en defaisant une fusion devenue
        # obsolete apres l'insertion : on remet ce qui a ete perdu.
        for (lg, cl), valeur in avant.items():
            cel = ws.cell(row=lg, column=cl)
            if cel.value is None and cel.__class__.__name__ != "MergedCell":
                cel.value = valeur
        for ref in nouvelles:
            try:
                ws.merge_cells(ref)
            except Exception:
                pass
        for (lg, cl), valeur in avant.items():
            cel = ws.cell(row=lg, column=cl)
            if cel.value is None and cel.__class__.__name__ != "MergedCell":
                cel.value = valeur

        # Les lignes inserees sont nues : on leur rend le format de la
        # premiere ligne de detail (bordures, alignements, formats de nombre).
        for r in range(depart, depart + n):
            if hauteur:
                ws.row_dimensions[r].height = hauteur
            for c in range(1, nb_col + 1):
                cible = ws.cell(row=r, column=c)
                if cible.__class__.__name__ == "MergedCell":
                    continue
                cible._style = copy.copy(styles[c - 1])
                if c in formules:
                    cible.value = _formule_decalee(
                        formules[c], base, r, get_column_letter(c))
        insertions.setdefault(feuille, []).append((depart, n))
    return insertions


def _ecrire_cellule(ws, coord, valeur):
    """Comme _set_cell_safe, mais indique si l'ecriture a eu lieu."""
    try:
        cell = ws[coord]
        if cell.__class__.__name__ == "MergedCell":
            return False
        cell.value = valeur
        return True
    except Exception:
        return False


def _remplir_feuilles_saisies(wb, client, exo, note3_manual, note_texte, calculees,
                              plan=None, insertions=None):
    """Ecrit dans le classeur les donnees saisies a la main.

    Les feuilles calculees sont deja remplies par le moteur de calcul et ne
    sont pas touchees ici : on ne s'occupe que des notes et des fiches dont
    l'application est la seule source (NOTE 1, 12, 13, 15B, 16B, 16C, 27B,
    30 a 33, SUPPL1 a SUPPL7, COMP-TVA, les fiches R1 a R3, la page de garde
    et les notes litteraires 2, 35, 38 et 39).

    Retourne le nombre de cellules ecrites."""
    carte = cellules_liasse()
    n = 0

    # Les lignes de detail ajoutables recoivent leur coordonnee de cellule et
    # les taux saisis passent en fraction : meme preparation que pour l'export
    # XML, pour que les deux fichiers portent exactement les memes valeurs.
    if plan is None:
        plan = xe.plan_tableaux(note3_manual, note_texte)
    insertions = insertions or {}
    note3_origine = note3_manual
    # derives=False : SUPPL4 garde les formules du modele dans le classeur
    # exporte ; seul le XML recoit les valeurs calculees.
    note3_manual, note_texte = xe.preparer_saisies(note3_manual, note_texte, plan,
                                                   derives=False)

    def _ecrivable(feuille, coord):
        """Sur une feuille calculee, on n'ecrit que les cases de saisie : une
        cellule porteuse d'une formule garde la valeur du moteur. La formule
        se cherche a la coordonnee du modele, avant insertion de lignes."""
        if feuille not in wb.sheetnames or not _COORD_CELLULE.match(str(coord)):
            return False
        if feuille not in calculees:
            return True
        origine = _coord_origine(coord, insertions.get(feuille))
        if origine is None:
            return True
        brut = ce.SHEETS_RAW.get(feuille, {}).get(origine)
        return not (isinstance(brut, str) and brut.startswith("="))

    # 1. Valeurs numeriques : la coordonnee est deja celle du classeur.
    # 2. Textes deja rattaches a une cellule (libelles des lignes de detail
    #    ajoutables, colonnes texte de la NOTE 13...).
    for source in ((note3_manual or {}), (note_texte or {})):
        for feuille, cellules in source.items():
            for coord, valeur in cellules.items():
                if valeur in (None, "") or not _ecrivable(feuille, coord):
                    continue
                if _ecrire_cellule(wb[feuille], coord, valeur):
                    n += 1

    # 2bis. Totaux que le modele calcule par une formule auto-ajustable : la
    #       formule du classeur reference la ligne qui suivait le tableau
    #       avant insertion, elle ne sommerait plus que la premiere ligne. On
    #       ecrit la valeur, identique a celle du moteur et du fichier XML.
    for feuille, cellules in xe.totaux_dynamiques(note3_origine).items():
        if feuille not in wb.sheetnames:
            continue
        for coord, valeur in cellules.items():
            if _ecrire_cellule(wb[feuille],
                               _coord_decalee(coord, insertions.get(feuille)), valeur):
                n += 1

    # 3. Autres zones de texte : passage par les codes de champ de la DGI.
    try:
        fixes, variables = xe._fiches_identification(
            dict(client) if client else {}, dict(exo) if exo else {},
            note_texte or {}, note3_manual or {},
        )
    except Exception:
        fixes, variables = {}, {}

    for code, (valeur, _texte) in (fixes or {}).items():
        cible = (carte.get("champs") or {}).get(code)
        if not cible:
            continue
        feuille, coord = cible
        if feuille in calculees or feuille not in wb.sheetnames:
            continue
        if _ecrire_cellule(wb[feuille], _coord_decalee(coord, insertions.get(feuille)), valeur):
            n += 1

    # Codes statistiques de la FICHE R2 : le classeur va les chercher dans ses
    # propres listes a partir de la feuille Sommaire, que l'application ne
    # remplit pas (elle tient ces choix dans sa propre page Sommaire). Tant
    # qu'ils ne sont pas renseignes, la formule du modele afficherait #N/A :
    # on vide la case, l'application etant seule source de ces codes.
    for code in ("NO_FR2A_ZX_1", "NO_FR2A_ZY_1", "NO_FR2A_ZZ1_1"):
        if code in (fixes or {}):
            continue
        cible = (carte.get("champs") or {}).get(code)
        if cible and cible[0] not in calculees and cible[0] in wb.sheetnames:
            _ecrire_cellule(wb[cible[0]],
                            _coord_decalee(cible[1], insertions.get(cible[0])), None)

    for (code, ligne), (valeur, _texte) in (variables or {}).items():
        cible = (carte.get("colonnes") or {}).get(code)
        if not cible:
            continue
        feuille, colonne, premiere = cible
        if feuille in calculees or feuille not in wb.sheetnames:
            continue
        coord = "%s%d" % (colonne, premiere + max(0, int(ligne) - 1))
        coord = _coord_decalee(coord, insertions.get(feuille))
        if _ecrire_cellule(wb[feuille], coord, valeur):
            n += 1

    return n


def _fill_sheet_header(ws, client, exo):
    """Remplace les formules inter-feuilles des lignes d'en-tête (1-7) par les
    valeurs statiques du client et de l'exercice."""
    import datetime as _dt

    raison  = (client["raison_sociale"] or "") if client else ""
    adresse = (client["adresse"] or "") if client else ""
    ncc     = (client["ncc"] or "") if client else ""
    ntd     = (client["ntd"] or "") if client else ""
    sigle   = ""
    date_fin_str = exo["date_fin"] or "" if exo else ""
    date_debut_str = exo["date_debut"] or "" if exo else ""

    date_fin_display = date_fin_str
    try:
        date_fin_display = _dt.datetime.strptime(date_fin_str[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
    except Exception:
        pass

    duree = ""
    try:
        d1 = _dt.datetime.strptime(date_debut_str[:10], "%Y-%m-%d")
        d2 = _dt.datetime.strptime(date_fin_str[:10], "%Y-%m-%d")
        duree = str((d2.year - d1.year) * 12 + (d2.month - d1.month) + 1)
    except Exception:
        pass

    for row in ws.iter_rows(min_row=1, max_row=7):
        labels = {}
        formulas = {}
        for cell in row:
            if cell.__class__.__name__ == "MergedCell":
                continue
            v = cell.value
            if v is None:
                continue
            if isinstance(v, str) and v.startswith("="):
                formulas[cell.column] = cell
            elif isinstance(v, str):
                labels[cell.column] = v.lower()

        for col, cell in formulas.items():
            lbl = ""
            for lc in sorted(labels.keys(), reverse=True):
                if lc < col:
                    lbl = labels[lc]
                    break
            value = None
            if "dénomination" in lbl or "raison" in lbl or "entité" in lbl:
                value = raison
            elif "adresse" in lbl:
                value = adresse
            elif "ncc" in lbl or "compte contribuable" in lbl or "identification fiscale" in lbl:
                value = ncc
            elif "ntd" in lbl or "télédéclarant" in lbl:
                value = ntd
            elif "exercice clos" in lbl:
                value = date_fin_display
            elif "durée" in lbl or "duree" in lbl:
                value = duree
            elif "sigle" in lbl:
                value = sigle
            if value is not None:
                try:
                    cell.value = value
                except Exception:
                    pass


def _set_cell_safe(ws, coord, value):
    """Écrit une valeur dans une cellule du modèle Excel, en ignorant les cellules fusionnées."""
    try:
        cell = ws[coord]
        if cell.__class__.__name__ == "MergedCell":
            return
        cell.value = value
    except Exception:
        pass


def _exportable_cells(sheet, cache, manual_sheet=None):
    """Ne conserve que les cellules calculées (formules) ou saisies manuellement."""
    raw_cells = ce.SHEETS_RAW.get(sheet, {})
    manual_sheet = manual_sheet or {}
    out = {}
    for coord, value in cache.items():
        raw = raw_cells.get(coord)
        is_formula = isinstance(raw, str) and raw.startswith("=")
        is_manual = coord in manual_sheet and manual_sheet[coord] not in (None, "")
        if is_formula or is_manual:
            out[coord] = value
    return out


def view_export_xlsx(req, conn, user, exercice_id):
    """Exporte la liasse complète d'un exercice vers un fichier .xlsx.

    Le classeur Excel original (export_template.xlsx) sert de modèle, ce qui
    conserve exactement sa mise en forme (styles, fusions, largeurs). Y sont
    écrites les feuilles calculées à partir de sheets_raw.json (BILAN,
    RESULTAT, TFT et les 31 notes à formules) puis, depuis la saisie, toutes
    les feuilles sans formule : notes 1, 12, 13, 15B, 16B, 16B BIS, 16C, 27B,
    30 à 33, états supplémentaires SUPPL1 à SUPPL7, COMP-TVA, fiches R1 à R3,
    page de garde et notes littéraires 2, 35, 38 et 39. Seules les feuilles
    techniques du modèle (référentiels et feuilles de paramétrage de la macro
    officielle) sont retirées."""
    exo = conn.execute("SELECT * FROM exercices WHERE id=?", (exercice_id,)).fetchone()
    if not exo:
        return Response("Exercice introuvable", status="404 Not Found")
    client = conn.execute("SELECT * FROM clients WHERE id=?", (exo["client_id"],)).fetchone()
    if not user_can_access_client(user, client, conn):
        return Response("Accès refusé", status="403 Forbidden")

    balN = load_balance(conn, exercice_id, "N")
    balN1 = load_balance(conn, exercice_id, "N1")
    tftn = load_tft_detail(conn, exercice_id, "N")
    tftn1 = load_tft_detail(conn, exercice_id, "N1")
    note3_manual = load_note3_manual(conn, exercice_id)

    all_sheets = {}
    if balN:
        all_sheets["BILAN"] = _exportable_cells("BILAN", ce.compute_sheet("BILAN", balN, balN1))
        all_sheets["RESULTAT"] = _exportable_cells("RESULTAT", ce.compute_sheet("RESULTAT", balN, balN1))
        all_sheets["TFT"] = _exportable_cells("TFT", ce.compute_sheet("TFT", balN, balN1, tftn, tftn1))

    note_sheets = [k for k in ce.SHEETS_RAW.keys() if k not in ("BILAN", "RESULTAT", "TFT")]
    notes_computed = ce.compute_workbook(
        note_sheets, balN, balN1, manual=xe.saisies_pour_moteur(note3_manual))
    for sh, cache in notes_computed.items():
        all_sheets[sh] = _exportable_cells(sh, cache, note3_manual.get(sh, {}))

    if not os.path.isfile(EXPORT_TEMPLATE_PATH):
        return Response("Modèle d'export introuvable sur le serveur.", status="500 Internal Server Error")

    wb = openpyxl.load_workbook(EXPORT_TEMPLATE_PATH)
    note_texte = load_note_texte(conn, exercice_id)

    # ── 0. Agrandir les tableaux à lignes ajoutables ────────────────────────
    # Le modèle ne réserve qu'une ou deux lignes de détail par tableau. Les
    # lignes manquantes sont insérées AVANT toute écriture, et les
    # coordonnées des cellules situées plus bas sont décalées d'autant.
    plan = xe.plan_tableaux(note3_manual, note_texte)
    insertions = _etendre_tableaux(wb, plan)

    # ── 1. Écrire les valeurs calculées ─────────────────────────────────────
    for sheet_name, cells in all_sheets.items():
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        decal = insertions.get(sheet_name)
        for coord, value in cells.items():
            # Une cellule que le moteur ne sait pas evaluer (formule
            # INDIRECT/ADDRESS auto-ajustable, non extraite du classeur)
            # renvoie une valeur vide : on laisse alors la formule du modele
            # en place plutot que de l'effacer. C'est le cas du total general
            # de la NOTE 3E.
            if value is None or value == "":
                continue
            _set_cell_safe(ws, _coord_decalee(coord, decal), value)

    # ── 2. Écrire les notes et fiches qui ne sont pas calculées ─────────────
    # NOTE 1, 12, 13, 15B, 16B, 16B BIS, 16C, 27B, 30 à 33, SUPPL1 à SUPPL7,
    # COMP-TVA, les fiches R1 à R3, la page de garde et les notes littéraires
    # 2, 35, 38 et 39 n'ont pas de formule : leur contenu vient entièrement de
    # la saisie. Elles étaient supprimées du fichier exporté ; elles sont
    # désormais remplies à partir des saisies de l'exercice.
    _remplir_feuilles_saisies(
        wb, client, exo, note3_manual, note_texte, set(all_sheets.keys()),
        plan, insertions,
    )

    # ── 2bis. Alimenter les tableaux sources (BalanceN, BalanceN1, TFT) ─────
    # Près de 16 000 formules du modèle s'appuient dessus : COMP-CHARGES,
    # Contrôle Mouvement, TBFT, FICHE R4, NOTES DGI-INS. Sans cette recopie,
    # elles travailleraient sur la balance de démonstration du modèle.
    try:
        _remplir_tables_source(wb, conn, exercice_id)
    except Exception:
        pass

    # ── 3. Ne retirer que les feuilles techniques du modèle ─────────────────
    for sheet_name in list(wb.sheetnames):
        if sheet_name in EXPORT_FEUILLES_TECHNIQUES:
            del wb[sheet_name]

    # ── 4. Remplir les en-têtes avec les informations du client ─────────────
    for sheet_name in list(wb.sheetnames):
        _fill_sheet_header(wb[sheet_name], client, exo)

    # ── 5. Retirer les formules qui appellent une macro du modèle ───────────
    _neutraliser_macros(wb)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    raison = (client["raison_sociale"] if client else "client") or "client"
    client_label = re.sub(r"[^A-Za-z0-9_-]+", "_", raison).strip("_") or "client"
    filename = "TAFIROHA_%s_%s.xlsx" % (client_label, exo["annee"])

    return Response(
        buf.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers=[("Content-Disposition", 'attachment; filename="%s"' % filename)],
    )


NOT_FOUND = Response("Page introuvable", status="404 Not Found")

# Fichiers statiques téléchargeables depuis l'application (liste blanche par
# sécurité : on ne sert que ces fichiers connus, jamais un chemin arbitraire).
STATIC_FILES = {
    "TAFIROHA-DGI_Import.xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "Inventaire_immobilisation_Import.xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
}


def view_static(req, conn, filename):
    ctype = STATIC_FILES.get(filename)
    if not ctype:
        return NOT_FOUND
    path = os.path.join(STATIC_DIR, filename)
    if not os.path.isfile(path):
        return NOT_FOUND
    with open(path, "rb") as f:
        data = f.read()
    return Response(
        data, content_type=ctype,
        headers=[("Content-Disposition", 'attachment; filename="%s"' % filename)],
    )


def view_gestionnaire_dashboard(req, conn, user):
    """Tableau de bord du gestionnaire : ne voit que ses propres clients."""
    if user["role"] != "gestionnaire":
        return Response("Accès refusé", status="403 Forbidden")
    clients = conn.execute(
        "SELECT * FROM clients WHERE created_by=? ORDER BY raison_sociale",
        (user["id"],)
    ).fetchall()
    counts = {}
    for c in clients:
        n = conn.execute("SELECT COUNT(*) c FROM exercices WHERE client_id=?", (c["id"],)).fetchone()["c"]
        counts[c["id"]] = n
    return Response(render("gestionnaire_dashboard.html", user=user, clients=clients, counts=counts))


def view_gestionnaire_new(req, conn, user):
    """Créer un compte gestionnaire (réservé à l'admin)."""
    if user["role"] != "admin":
        return Response("Accès refusé", status="403 Forbidden")
    error = None
    if req.method == "POST":
        email = req.form.get("email", "").strip().lower()
        password = req.form.get("password", "").strip()
        if not email or not password:
            error = "Email et mot de passe sont obligatoires."
        else:
            existing = conn.execute("SELECT id FROM users WHERE lower(email)=?", (email,)).fetchone()
            if existing:
                error = "Cet email est déjà utilisé."
            else:
                db.create_user(conn, email, password, "gestionnaire", None)
                conn.commit()
                return redirect("/admin")
    return Response(render("gestionnaire_new.html", user=user, error=error))


def view_admin_audit(req, conn, user):
    """Audit du portefeuille : nombre de clients actifs par gestionnaire (admin uniquement)."""
    if user["role"] != "admin":
        return Response("Accès refusé", status="403 Forbidden")

    rows = conn.execute("""
        SELECT
            u.id,
            u.email,
            u.created_at                           AS compte_cree,
            COUNT(DISTINCT c.id)                   AS clients_total,
            COUNT(DISTINCT e.client_id)            AS clients_actifs,
            COUNT(e.id)                            AS exercices_total,
            MAX(e.created_at)                      AS derniere_activite
        FROM users u
        LEFT JOIN clients c ON c.created_by = u.id
        LEFT JOIN exercices e ON e.client_id = c.id
        WHERE u.role = 'gestionnaire'
        GROUP BY u.id, u.email
        ORDER BY clients_actifs DESC, u.email
    """).fetchall()

    admin_direct = conn.execute("""
        SELECT
            COUNT(DISTINCT c.id)        AS clients_total,
            COUNT(DISTINCT e.client_id) AS clients_actifs,
            COUNT(e.id)                 AS exercices_total,
            MAX(e.created_at)           AS derniere_activite
        FROM clients c
        LEFT JOIN exercices e ON e.client_id = c.id
        WHERE c.created_by IS NULL
    """).fetchone()

    totaux = conn.execute("""
        SELECT
            COUNT(DISTINCT c.id)        AS clients_total,
            COUNT(DISTINCT e.client_id) AS clients_actifs,
            COUNT(e.id)                 AS exercices_total
        FROM clients c
        LEFT JOIN exercices e ON e.client_id = c.id
    """).fetchone()

    if req.method == "GET" and req.query.get("format") == "csv":
        import csv, io as _io
        buf = _io.StringIO()
        w = csv.writer(buf, delimiter=";")
        w.writerow(["Gestionnaire", "Compte créé", "Clients créés", "Clients actifs", "Exercices", "Dernière activité"])
        for r in rows:
            w.writerow([r["email"], (r["compte_cree"] or "")[:10],
                        r["clients_total"], r["clients_actifs"],
                        r["exercices_total"], (r["derniere_activite"] or "")[:10]])
        w.writerow(["Admin (direct)", "", admin_direct["clients_total"],
                    admin_direct["clients_actifs"], admin_direct["exercices_total"],
                    (admin_direct["derniere_activite"] or "")[:10]])
        w.writerow(["TOTAL", "", totaux["clients_total"], totaux["clients_actifs"], totaux["exercices_total"], ""])
        return Response(
            buf.getvalue().encode("utf-8-sig"),
            content_type="text/csv; charset=utf-8",
            headers=[("Content-Disposition", 'attachment; filename="audit_gestionnaires.csv"')],
        )

    return Response(render("admin_audit.html",
                           user=user, rows=rows,
                           admin_direct=admin_direct, totaux=totaux))


def view_gestionnaires(req, conn, user):
    """Liste des gestionnaires et du nombre de clients créés par chacun (admin uniquement)."""
    if user["role"] != "admin":
        return Response("Accès refusé", status="403 Forbidden")
    gestionnaires = conn.execute(
        "SELECT * FROM users WHERE role='gestionnaire' ORDER BY email"
    ).fetchall()
    message = None
    if req.method == "POST" and req.form.get("quota_user_id"):
        try:
            cible = int(req.form.get("quota_user_id"))
        except ValueError:
            cible = None
        brut = (req.form.get("max_dossiers") or "").strip()
        if cible:
            if brut == "":
                conn.execute("UPDATE users SET max_dossiers=NULL WHERE id=? AND role='gestionnaire'",
                             (cible,))
                message = "Plafond retiré : dossiers illimités pour ce gestionnaire."
            else:
                try:
                    valeur = max(0, int(brut))
                except ValueError:
                    valeur = None
                if valeur is None:
                    message = "Plafond illisible : aucune modification."
                else:
                    conn.execute("UPDATE users SET max_dossiers=? WHERE id=? AND role='gestionnaire'",
                                 (valeur, cible))
                    message = "Plafond porté à %d dossier%s." % (valeur, "s" if valeur > 1 else "")
            conn.commit()
            gestionnaires = conn.execute(
                "SELECT * FROM users WHERE role='gestionnaire' ORDER BY email").fetchall()

    import datetime as _dt
    annee_ref = _dt.date.today().year
    counts, consommes = {}, {}
    for g in gestionnaires:
        n = conn.execute(
            "SELECT COUNT(*) c FROM clients WHERE created_by=?", (g["id"],)
        ).fetchone()["c"]
        counts[g["id"]] = n
        utilises, _ids = quotas.dossiers_consommes(
            conn, annee_ref, gestionnaire_id=g["id"], colonne_proprietaire="created_by")
        consommes[g["id"]] = utilises
    return Response(render("gestionnaires.html", user=user, gestionnaires=gestionnaires,
                           counts=counts, consommes=consommes, quota_annee=annee_ref,
                           message=message))


def view_export_xml(req, conn, user, exercice_id):
    """Génère et renvoie le fichier XML EDI (e-impôts DGI) pour l'exercice."""
    exo = conn.execute("SELECT * FROM exercices WHERE id=?", (exercice_id,)).fetchone()
    if not exo:
        return Response("Exercice introuvable", status="404 Not Found")
    client = conn.execute("SELECT * FROM clients WHERE id=?", (exo["client_id"],)).fetchone()
    if not user_can_access_client(user, client, conn):
        return Response("Accès refusé", status="403 Forbidden")

    # Le format XML EDI est celui du portail e-impôts de la DGI de Côte
    # d'Ivoire. Le produire pour un dossier relevant d'un autre Etat OHADA
    # n'aurait aucun destinataire : le référentiel comptable est commun, la
    # télédéclaration ne l'est pas.
    if not teledeclaration_disponible(client):
        profil = profil_pays_complet(conn, client)
        return Response(render(
            "export_indisponible.html", user=user, client=client, exo=exo,
            pays=profil), status="409 Conflict")

    # Garde-fou : un fichier XML produit sur une balance comportant une anomalie
    # bloquante sera rejeté par le portail DGI, ou pire, accepté avec des états
    # faux. On exige que chaque bloquant ait été corrigé ou justifié.
    if req.query.get("force", [""])[0] != "1":
        try:
            n = anomalies_bloquantes(conn, exercice_id)
        except Exception:
            n = 0
        if n:
            return Response(render(
                "revision_blocage.html", user=user, client=client, exo=exo, nb=n))

    # Les trois feuilles calculees en Python (COMP-CHARGES, NOTE 31, NOTE 34)
    # sont fournies au generateur : elles ne sont pas dans le moteur de
    # formules et partaient vides sur e-impots.
    balN = load_balance(conn, exercice_id, "N")
    balN1 = load_balance(conn, exercice_id, "N1")
    tftn = load_tft_detail(conn, exercice_id, "N")
    tftn1 = load_tft_detail(conn, exercice_id, "N1")
    manual = load_note3_manual(conn, exercice_id)
    bilan = ce.compute_sheet("BILAN", balN, balN1) if balN else {}
    resultat = ce.compute_sheet("RESULTAT", balN, balN1) if balN else {}
    tft = ce.compute_sheet("TFT", balN, balN1, tftn, tftn1) if balN else {}
    caches = caches_feuilles_python(balN, balN1, tftn, tftn1, manual, bilan, resultat, tft)

    # Les notes et fiches decochees dans le SOMMAIRE ne partent pas : elles
    # ont ete declarees non applicables.
    exclues, _libelles = feuilles_hors_xml(conn, exercice_id)
    xml_bytes = xe.generate_xml(conn, exercice_id, dict(client), dict(exo),
                                caches_python=caches, feuilles_exclues=exclues)
    filename  = xe.xml_filename(dict(client), dict(exo))
    return Response(
        xml_bytes,
        content_type="application/xml",
        headers=[("Content-Disposition", 'attachment; filename="%s"' % filename)],
    )


# ─── Import xlsx → SUPPL4 ────────────────────────────────────────────────────

def _parse_suppl4_xlsx(file_bytes: bytes):
    """Parse le fichier xlsx d'inventaire des immobilisations."""
    import io, datetime
    try:
        import openpyxl
    except ImportError:
        raise RuntimeError("openpyxl non disponible")

    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active

    def _num(v):
        if v is None: return ""
        try:
            f = float(v)
            return int(f) if f == int(f) else f
        except (TypeError, ValueError): return ""

    def _txt(v):
        return "" if v is None else str(v).strip()

    def _date(v):
        if v is None: return ""
        if isinstance(v, (datetime.datetime, datetime.date)):
            return v.strftime("%d/%m/%Y")
        return str(v).strip()

    def _taux(cell):
        """Taux d'amortissement, ramene en pourcentage (20 et non 0,2).

        La colonne E du modele d'import comme celle du classeur officiel sont
        au format "0%" : Excel y enregistre 0,2 pour une saisie de 20. Lue
        telle quelle, la valeur etait affichee "0" par l'application, qui
        arrondit a l'entier — le taux etait purement et simplement perdu. On
        detecte le format pourcentage, et a defaut toute valeur strictement
        inferieure a 1, qui ne peut pas etre un taux d'amortissement reel."""
        v = _num(cell.value)
        if v == "" or v == 0:
            return v
        if "%" in (cell.number_format or "") or 0 < v < 1:
            v = v * 100
        return int(v) if float(v) == int(v) else round(v, 4)

    rows = []
    for cells in ws.iter_rows(min_row=4):
        row = [c.value for c in cells]
        compte    = _txt(row[0])
        desig     = _txt(row[1])
        taux      = _taux(cells[4])
        date_svc  = _date(row[5])
        valeur    = _num(row[6])
        amort_ant = _num(row[7])
        amort_exo = _num(row[8])
        prix_ces  = _num(row[11])
        if compte.upper() == "TOTAL":
            continue
        if not any([compte, desig, taux != "", valeur != "", amort_ant != "", amort_exo != ""]):
            continue
        rows.append({
            "compte": compte, "desig": desig,
            "taux": taux, "date": date_svc,
            "valeur": valeur, "amort_ant": amort_ant,
            "amort_exo": amort_exo, "prix_ces": prix_ces,
        })
    return rows


def view_import_suppl4(req, conn, user, exercice_id):
    """Importe un fichier xlsx Inventaire_immobilisation vers SUPPL4."""
    exo = conn.execute("SELECT * FROM exercices WHERE id=?", (exercice_id,)).fetchone()
    if not exo:
        return Response("Exercice introuvable", status="404 Not Found")
    client = conn.execute("SELECT * FROM clients WHERE id=?", (exo["client_id"],)).fetchone()
    is_admin = user["role"] == "admin"
    is_owner_gestionnaire = user["role"] == "gestionnaire" and client["created_by"] == user["id"]
    if not (is_admin or is_owner_gestionnaire):
        return Response("Accès refusé", status="403 Forbidden")

    if req.method != "POST":
        return redirect("/exercice/%d#suppl4" % exercice_id)

    raw_body = req._raw_body if hasattr(req, "_raw_body") else b""
    content_type = req.environ.get("CONTENT_TYPE", "")
    file_bytes = None

    if "multipart/form-data" in content_type:
        boundary = None
        for part in content_type.split(";"):
            part = part.strip()
            if part.startswith("boundary="):
                boundary = part[9:].strip().encode()
        if boundary:
            parts = raw_body.split(b"--" + boundary)
            for part in parts:
                if b'name="fichier_suppl4"' in part:
                    sep = part.find(b"\r\n\r\n")
                    if sep != -1:
                        file_bytes = part[sep + 4:].rstrip(b"\r\n--")
                    break

    if not file_bytes:
        return redirect("/exercice/%d#suppl4" % exercice_id)

    try:
        rows = _parse_suppl4_xlsx(file_bytes)
    except Exception:
        return redirect("/exercice/%d#suppl4" % exercice_id)

    if not rows:
        return redirect("/exercice/%d#suppl4" % exercice_id)

    conn.execute("DELETE FROM note3_manuel WHERE exercice_id=? AND sheet='SUPPL4'", (exercice_id,))
    conn.execute("DELETE FROM note_texte WHERE exercice_id=? AND sheet='SUPPL4'", (exercice_id,))
    conn.execute(
        "INSERT INTO note3_manuel (exercice_id, sheet, coord, valeur) VALUES (?,?,?,?)",
        (exercice_id, "SUPPL4", "_N_DETAIL", len(rows)),
    )
    for i, r in enumerate(rows):
        for champ, val in [("compte_%d" % i, r["compte"]), ("desig_%d" % i, r["desig"]), ("date_%d" % i, r["date"])]:
            if val:
                conn.execute(
                    "INSERT INTO note_texte (exercice_id, sheet, champ, texte) VALUES (?,?,?,?)",
                    (exercice_id, "SUPPL4", champ, val),
                )
        for coord, val in [("D_E_%d" % i, r["taux"]), ("D_G_%d" % i, r["valeur"]),
                            ("D_H_%d" % i, r["amort_ant"]), ("D_I_%d" % i, r["amort_exo"]),
                            ("D_L_%d" % i, r["prix_ces"])]:
            if val != "":
                conn.execute(
                    "INSERT INTO note3_manuel (exercice_id, sheet, coord, valeur) VALUES (?,?,?,?)",
                    (exercice_id, "SUPPL4", coord, val),
                )
    conn.commit()
    return redirect("/exercice/%d#suppl4" % exercice_id)


# ------------------------------------------------- dossier client (export / import) --

def _champs_multipart(req):
    """Champs texte d'un formulaire multipart (req.form reste vide dans ce
    cas). Fonction locale à l'import de dossier : ne change rien ailleurs."""
    champs = {}
    body = getattr(req, "_raw_body", b"") or b""
    ctype = req.environ.get("CONTENT_TYPE", "")
    if "boundary=" not in ctype:
        return champs
    boundary = ctype.split("boundary=")[-1].strip().strip('"').encode()
    for part in body.split(b"--" + boundary):
        if b"filename=" in part:
            continue
        entete, _, contenu = part.partition(b"\r\n\r\n")
        marque = entete.find(b'name="')
        if marque == -1:
            continue
        fin = entete.find(b'"', marque + 6)
        if fin == -1:
            continue
        nom = entete[marque + 6:fin].decode("utf-8", "replace")
        champs[nom] = contenu.rstrip(b"\r\n-").decode("utf-8", "replace")
    return champs


def _origine_dossier(conn):
    """Nom de l'installation d'origine, inscrit dans le manifeste."""
    cols = [r[1] for r in conn.execute("PRAGMA table_info(clients)")]
    return "TAFIROHA en ligne" if "created_by" in cols else "TAFIROHA bureau"


def view_dossier_export(req, conn, user, client_id):
    """Télécharge la totalité d'un dossier client dans une archive .tafiroha.

    Lecture seule : aucune écriture en base. Accessible à qui peut déjà
    consulter le client."""
    client = conn.execute("SELECT * FROM clients WHERE id=?", (client_id,)).fetchone()
    if not client:
        return Response("Client introuvable", status="404 Not Found")
    if not user_can_access_client(user, client, conn):
        return Response("Accès refusé", status="403 Forbidden")
    try:
        nom, octets = dossier.exporter(conn, client_id, _origine_dossier(conn))
    except ValueError as exc:
        return Response(str(exc), status="400 Bad Request")
    return Response(
        octets,
        content_type="application/octet-stream",
        headers=[("Content-Disposition", 'attachment; filename="%s"' % nom)],
    )


def view_dossier_import(req, conn, user):
    """Importe une archive .tafiroha : nouveau dossier, ou remplacement du
    contenu d'un dossier existant (ses utilisateurs rattachés sont conservés).

    Réservée aux rôles admin et gestionnaire."""
    if user["role"] not in ("admin", "gestionnaire"):
        return Response("Accès refusé", status="403 Forbidden")

    clients = _clients_visibles(conn, user)
    ctx = {"user": user, "clients": clients}

    if req.method != "POST":
        return Response(render("dossier_import.html", **ctx))

    octets = None
    if req.environ.get("CONTENT_TYPE", "").startswith("multipart/form-data"):
        octets = _extract_multipart_file(req, "fichier_dossier")
    if not octets:
        ctx["erreur"] = "Aucun fichier reçu. Choisissez une archive %s." % dossier.EXTENSION
        return Response(render("dossier_import.html", **ctx))

    form = _champs_multipart(req)
    mode = (form.get("mode") or "nouveau").strip()
    cible = (form.get("client_cible") or "").strip()
    nouveau_nom = (form.get("raison_sociale") or "").strip()

    # Lecture seule d'abord : on montre ce que contient l'archive avant
    # d'écrire quoi que ce soit.
    try:
        manifest, _ = dossier.lire(octets)
    except ValueError as exc:
        ctx["erreur"] = str(exc)
        return Response(render("dossier_import.html", **ctx))

    if mode == "remplacer":
        if not cible or not cible.isdigit() or not _client_visible(conn, user, int(cible)):
            ctx["erreur"] = "Choisissez le dossier existant à remplacer."
            ctx["manifest"] = manifest
            return Response(render("dossier_import.html", **ctx))
        if (form.get("confirme") or "") != "oui":
            ctx["erreur"] = (
                "Le remplacement efface les données actuelles du dossier choisi. "
                "Cochez la case de confirmation pour continuer."
            )
            ctx["manifest"] = manifest
            return Response(render("dossier_import.html", **ctx))

    try:
        res = dossier.importer(
            conn, octets, user["id"], mode=mode,
            client_cible=cible or None, raison_sociale=nouveau_nom or None,
        )
    except ValueError as exc:
        ctx["erreur"] = str(exc)
        ctx["manifest"] = manifest
        return Response(render("dossier_import.html", **ctx))
    except Exception as exc:
        ctx["erreur"] = "L'import a échoué, aucune donnée n'a été modifiée (%s)." % exc
        ctx["manifest"] = manifest
        return Response(render("dossier_import.html", **ctx))

    ctx["resultat"] = res
    ctx["manifest"] = res["manifest"]
    ctx["libelles"] = dossier.LIBELLES
    ctx["clients"] = _clients_visibles(conn, user)
    return Response(render("dossier_import.html", **ctx))


def dispatch(req, conn):
    path = req.path.rstrip("/") or "/"

    if path == "/login":
        return view_login(req, conn)

    if path == "/forgot-password":
        return view_forgot_password(req, conn)

    if path.startswith("/reset-password/"):
        return view_reset_password(req, conn, path[len("/reset-password/"):])

    user = require_login(req, conn)

    if path == "/logout":
        return view_logout(req, conn)

    if not user:
        return redirect("/login")

    if path == "/setup-account":
        return view_setup_account(req, conn, user)

    if path.startswith("/static/"):
        return view_static(req, conn, path[len("/static/"):])

    if path == "/" or path == "":
        if user["role"] == "admin":
            return redirect("/admin")
        elif user["role"] == "gestionnaire":
            return redirect("/gestionnaire")
        else:
            return redirect(destination_client(conn, user))

    if path == "/admin":
        return view_admin_dashboard(req, conn, user)

    if path == "/admin/clients/new":
        return view_client_new(req, conn, user)

    if path == "/admin/gestionnaires/new":
        return view_gestionnaire_new(req, conn, user)

    if path == "/admin/gestionnaires":
        return view_gestionnaires(req, conn, user)

    if path == "/admin/audit":
        return view_admin_audit(req, conn, user)

    if path.startswith("/admin/users/") and path.endswith("/clients"):
        target_id = int(path.split("/")[3])
        return view_user_clients(req, conn, user, target_id)

    if path.startswith("/admin/users/") and path.endswith("/reset-password"):
        target_id = int(path.split("/")[3])
        return view_admin_reset_user_password(req, conn, user, target_id)

    if path.startswith("/admin/users/") and path.endswith("/toggle-active"):
        target_id = int(path.split("/")[3])
        return view_admin_toggle_user(req, conn, user, target_id)

    if path == "/gestionnaire":
        return view_gestionnaire_dashboard(req, conn, user)

    if path == "/gestionnaire/clients/new":
        return view_client_new(req, conn, user)

    if path.startswith("/client/") and path.endswith("/users"):
        client_id = int(path.split("/")[2])
        return view_client_users(req, conn, user, client_id)

    if path == "/dossier/import":
        return view_dossier_import(req, conn, user)

    if path.startswith("/client/") and path.endswith("/dossier.tafiroha"):
        client_id = int(path.split("/")[2])
        return view_dossier_export(req, conn, user, client_id)

    if path.startswith("/client/") and path.endswith("/supprimer"):
        client_id = int(path.split("/")[2])
        return view_client_delete(req, conn, user, client_id)

    if path.startswith("/client/") and path.endswith("/exercices/new"):
        client_id = int(path.split("/")[2])
        return view_exercice_new(req, conn, user, client_id)

    if path.startswith("/client/"):
        client_id = int(path.split("/")[2])
        return view_client_dashboard(req, conn, user, client_id)

    if path == "/mes-clients":
        return view_mes_clients(req, conn, user)

    if path.startswith("/exercice/") and path.endswith("/pointage"):
        exercice_id = int(path.split("/")[2])
        return view_pointage(req, conn, user, exercice_id)

    if path.startswith("/exercice/") and path.endswith("/rapport.docx"):
        exercice_id = int(path.split("/")[2])
        return view_rapport_revision(req, conn, user, exercice_id)

    if path.startswith("/exercice/") and path.endswith("/revision"):
        exercice_id = int(path.split("/")[2])
        return view_revision(req, conn, user, exercice_id)

    if path.startswith("/exercice/") and path.endswith("/export.xlsx"):
        exercice_id = int(path.split("/")[2])
        return view_export_xlsx(req, conn, user, exercice_id)

    if path.startswith("/exercice/") and path.endswith("/export.xml"):
        exercice_id = int(path.split("/")[2])
        return view_export_xml(req, conn, user, exercice_id)

    if path.startswith("/exercice/") and path.endswith("/import-suppl4"):
        exercice_id = int(path.split("/")[2])
        return view_import_suppl4(req, conn, user, exercice_id)

    if path.startswith("/exercice/"):
        exercice_id = int(path.split("/")[2])
        return view_exercice(req, conn, user, exercice_id)

    return NOT_FOUND


def application(environ, start_response):
    req = Request(environ)
    conn = db.get_conn()
    try:
        resp = dispatch(req, conn)
    except Exception as exc:
        import traceback
        tb = traceback.format_exc()
        resp = Response("<pre>%s</pre>" % tb, status="500 Internal Server Error")
    finally:
        conn.close()
    start_response(resp.status, resp.headers)
    return [resp.body]


if __name__ == "__main__":
    db.init_db()
    port = int(os.environ.get("PORT", "8000"))
    print("TAFIROHA en ligne — http://127.0.0.1:%d  (login: admin@tafiroha.local / admin1234)" % port)
    make_server("0.0.0.0", port, application).serve_forever()
