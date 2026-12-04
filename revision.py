"""
Module de revision assistee TAFIROHA.

Analyse une balance (et les etats calcules) et produit une liste d'anomalies
classees par famille et par severite. Voir Controles_Revision_TAFIROHA.md pour
le catalogue complet et la justification de chaque controle.

Familles :
    MAP  integrite du mapping vers les etats (parametrage de l'application)
    INT  integrite de la balance
    SEN  comptes de sens anormal
    ATT  comptes d'attente et de regularisation
    FIS  coherence fiscale
    SOC  coherence sociale et paie
    IMM  immobilisations et amortissements
    STK  stocks
    VAR  variations N / N-1
    ETA  coherence inter-etats
    CPL  completude avant depot

Le moteur ne connait ni la base de donnees ni le web : il recoit un contexte
et retourne une liste de dictionnaires. La persistance est geree par app.py.
"""
import json
import os
import re
import sys

if getattr(sys, "frozen", False):
    BASE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(sys.executable)))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# --- referentiel des sens attendus, clef 4 chiffres -------------------------
#
# Ce fichier est indispensable : sans lui, aucun compte ne se resout et tous
# sont vus comme absents du plan comptable. Un repli silencieux transformerait
# donc un fichier manquant en centaines de fausses anomalies, sans le moindre
# diagnostic. On memorise l'erreur pour la signaler explicitement et desactiver
# les controles qui en dependent (INT-06 et toute la famille SEN).
SENS_PLAN_ERREUR = None
try:
    _chemin = os.path.join(BASE_DIR, "revision_sens.json")
    with open(_chemin, encoding="utf-8") as fh:
        SENS_PLAN = {int(k): v for k, v in json.load(fh).items()}
    if not SENS_PLAN:
        SENS_PLAN_ERREUR = "le fichier revision_sens.json est vide"
except Exception as _e:
    SENS_PLAN = {}
    SENS_PLAN_ERREUR = "%s (%s)" % (_e, os.path.join(BASE_DIR, "revision_sens.json"))

# --- comptes supprimes ou remplaces par le SYSCOHADA revise ----------------
try:
    with open(os.path.join(BASE_DIR, "revision_obsoletes.json"), encoding="utf-8") as fh:
        OBSOLETES = {k: v for k, v in json.load(fh).items() if not k.startswith("_")}
except Exception:
    OBSOLETES = {}

BLOQUANT, MAJEUR, JUSTIFIER, INFO = "bloquant", "majeur", "justifier", "informatif"

SEVERITE_ORDRE = {BLOQUANT: 0, MAJEUR: 1, JUSTIFIER: 2, INFO: 3}
SEVERITE_LABEL = {
    BLOQUANT: "Bloquant",
    MAJEUR: "Majeur",
    JUSTIFIER: "A justifier",
    INFO: "Informatif",
}
FAMILLE_LABEL = {
    "MAP": "Integrite du mapping",
    "INT": "Integrite de la balance",
    "SEN": "Comptes de sens anormal",
    "ATT": "Comptes d'attente et de regularisation",
    "FIS": "Coherence fiscale",
    "SOC": "Coherence sociale et paie",
    "IMM": "Immobilisations et amortissements",
    "STK": "Stocks",
    "VAR": "Variations N / N-1",
    "ETA": "Coherence inter-etats",
    "CPL": "Completude avant depot",
}

# --- parametres par defaut, surchargeables par client ----------------------
DEFAUTS = {
    "seuil_absolu": 100000.0,      # montant en dessous duquel on n'alerte pas
    "seuil_variation_pct": 30.0,   # variation N/N-1 declenchant VAR-01
    "seuil_signification_pct": 1.0,  # % du total bilan servant de seuil
    "taux_tva": 18.0,              # taux normal de TVA
    "tva_tolerance_points": 3.0,   # ecart tolere sur le taux implicite
    "ratio_social_min": 10.0,      # 664 / 661 minimum attendu, en %
    "ratio_social_max": 40.0,      # maximum attendu, en %
    # Profil de l'Etat OHADA dont releve le dossier. Le referentiel comptable
    # (AUDCIF) est commun aux 17 Etats ; la fiscalite et la teledeclaration
    # relevent de chacun. Les controles qui dependent d'une regle nationale
    # lisent ce profil au lieu de supposer la Cote d'Ivoire.
    "pays": None,
}


_MOIS_FR = ("janvier", "fevrier", "mars", "avril", "mai", "juin", "juillet",
            "aout", "septembre", "octobre", "novembre", "decembre")


def _fmt_periode(v):
    """\"2026-09\" -> \"septembre 2026\"."""
    morceaux = str(v or "").strip().split("-")
    if len(morceaux) >= 2:
        try:
            mois = int(morceaux[1])
            if 1 <= mois <= 12:
                return "%s %s" % (_MOIS_FR[mois - 1], morceaux[0])
        except ValueError:
            pass
    return str(v or "")


def _fmt_taux(x):
    """19.25 -> "19,25" ; 18.0 -> "18". Un taux affiche 19,2 au lieu de 19,25
    fait douter de tout le reste du message."""
    try:
        s = ("%.2f" % float(x)).rstrip("0").rstrip(".")
    except (TypeError, ValueError):
        return str(x)
    return s.replace(".", ",")


def _pays(p):
    """Profil de l'Etat du dossier, avec un repli neutre."""
    prof = p.get("pays") or {}
    return {
        "code": prof.get("code") or "CI",
        "nom": prof.get("nom") or "Cote d'Ivoire",
        "identifiant": prof.get("identifiant") or "NCC",
        "identifiant_long": prof.get("identifiant_long") or "Identifiant fiscal",
        "taux_tva": prof.get("taux_tva", 18.0),
        "teledeclaration": prof.get("teledeclaration", "xml_edi_ci"),
        "fiabilite": prof.get("fiabilite") or "verifie",
        "source": prof.get("source") or "",
        "verifie_le": prof.get("verifie_le") or "",
    }

# Nombre maximum d'occurrences detaillees par code avant condensation.
PLAFOND_DEFAUT = 40
PLAFOND = {
    "INT-08": 0,    # comptes sans libelle : purement indicatif
    "INT-10": 0,    # comptes de classe 9
    "MAP-09": 25,   # resolution au niveau 2 chiffres : le detail est diagnostique
    "INT-06": 15,   # comptes absents du plan
    "VAR-01": 20,   # variations significatives
    "VAR-02": 10,
    "VAR-03": 10,
    "ATT-08": 10,
    "FIS-08": 10,
    # Lignes de detail par compte : elles accompagnent une anomalie principale,
    # on en garde suffisamment pour couvrir les cas courants.
    "SOC-02D": 20,
    "SOC-03D": 20,
    "SOC-04D": 20,
    "IMM-02D": 20,
}

# En deca de ce nombre d'occurrences, le detail par compte est TOUJOURS affiche,
# quel que soit le plafond. Condenser trois lignes en une ligne de synthese fait
# perdre l'information sans rien gagner en lisibilite.
CONDENSATION_MINI = 12


# ---------------------------------------------------------------------------
# utilitaires
# ---------------------------------------------------------------------------
def _n(x):
    try:
        return float(x or 0)
    except (TypeError, ValueError):
        return 0.0


def _key4(table):
    """Clef 4 chiffres utilisee pour la resolution du sens."""
    return int(str(int(table))[:4])


def resolve_sens(table, overrides=None, mappings=None):
    """Resolution par prefixe le plus long : 4 puis 3 chiffres.

    La resolution s'arrete a 3 chiffres. Au-dela, le rattachement deviendrait
    trop approximatif : deux comptes partageant seulement leurs deux premiers
    chiffres peuvent avoir des sens opposes (421 debiteur / 422 crediteur).
    Un compte non resolu doit etre rattache explicitement par l'utilisateur
    via un compte de regularisation, plutot que devine.

    Ordre de priorite :
      1. rattachement saisi par l'utilisateur (mappings)
      2. surcharge client (overrides)
      3. referentiel, prefixe 4 puis 3

    Retourne (sens, niveau). niveau vaut 4, 3 ou 0 si non resolu.
    """
    key = _key4(table)
    if mappings and key in mappings:
        key = mappings[key]
    if overrides and key in overrides:
        return overrides[key], 4
    s = str(key)
    for n in (4, 3):
        prefixe = s[:n]
        for k, v in SENS_PLAN.items():
            if str(k)[:n] == prefixe and v:
                return v, n
    return None, 0


def resoudre_compte(table, mappings=None):
    """Compte OHADA auquel se rattache un compte de la balance.

    Reproduit la colonne Verif de la Table de conversion du classeur : un
    compte est reconnu s'il figure au plan sur ses 4 premiers chiffres, sinon
    on cherche sa racine a 3 chiffres, sinon il n'est pas codifie.

    Retourne (cle_ohada, niveau, origine) ou origine vaut :
      "manuel"  rattachement saisi par l'utilisateur
      "exact"   le compte figure tel quel au plan
      "racine"  rattache a un compte voisin partageant ses 3 premiers chiffres
      "inconnu" aucune correspondance : codification a faire
    """
    key = _key4(table)
    if mappings and key in mappings:
        return mappings[key], 4, "manuel"
    s = str(key)
    if key in SENS_PLAN:
        return key, 4, "exact"
    for k in sorted(SENS_PLAN):
        if str(k)[:3] == s[:3]:
            return k, 3, "racine"
    return None, 0, "inconnu"



def compte_obsolete(table):
    """Retourne (remplacant, libelle, severite) si le compte est supprime."""
    s = str(_key4(table))
    for n in (4, 3, 2):
        info = OBSOLETES.get(s[:n])
        if isinstance(info, dict):
            return (info.get("remplacant") or "",
                    info.get("libelle") or "Compte supprime du plan SYSCOHADA",
                    info.get("severite") or "majeur")
    return None


def _solde(r, quand="bs"):
    if quand == "be":
        return _n(r.get("be_debit")) - _n(r.get("be_credit"))
    if quand == "mvt":
        return _n(r.get("mvt_debit")) - _n(r.get("mvt_credit"))
    return _n(r.get("bs_debit")) - _n(r.get("bs_credit"))


def _somme(rows, lo, hi, champ="solde", quand="bs"):
    """Somme sur une plage de comptes [lo, hi[ exprimee en clef Table."""
    total = 0.0
    for r in rows or []:
        if lo <= r.get("table", 0) < hi:
            total += _solde(r, quand) if champ == "solde" else _n(r.get(champ))
    return total


def _dans(rows, lo, hi):
    return [r for r in (rows or []) if lo <= r.get("table", 0) < hi]


def _index(rows):
    """Indexe une balance par numero de compte."""
    return {str(r.get("compte")): r for r in (rows or [])}


class _Collecteur(object):
    def __init__(self, params):
        self.items = []
        self.p = params

    def add(self, code, famille, libelle, severite, compte=None, montant=None):
        self.items.append({
            "code": code,
            "famille": famille,
            "libelle": libelle,
            "severite": severite,
            "compte": str(compte) if compte is not None else None,
            "montant": round(_n(montant), 2) if montant is not None else None,
        })

    def seuil(self, montant):
        """Filtre de bruit : True si le montant merite une alerte."""
        return abs(_n(montant)) >= self.p["seuil_absolu"]


# ---------------------------------------------------------------------------
# MAP  integrite du mapping
# ---------------------------------------------------------------------------
_SUMIFS_RE = re.compile(
    r'SUMIFS\((?:Balance|TFT)(?:N1?)\[\w+\],'
    r'(?:Balance|TFT)(?:N1?)\[(?:Table|Compte)\],"(>=|<=|>|<)(\d+)",'
    r'(?:Balance|TFT)(?:N1?)\[(?:Table|Compte)\],"(>=|<=|>|<)(\d+)"\)'
)


_SUMIFS_TXT = (r'SUMIFS\((?:Balance|TFT)(?:N1?)\[\w+\],'
               r'(?:Balance|TFT)(?:N1?)\[(?:Table|Compte)\],">=\d+",'
               r'(?:Balance|TFT)(?:N1?)\[(?:Table|Compte)\],"<\d+"\)')
_PLATE_RE = re.compile(r'^=[+-]?' + _SUMIFS_TXT + r'(?:[+-]' + _SUMIFS_TXT + r')*$')
_TERME_RE = re.compile(r'([+-]?)(' + _SUMIFS_TXT + r')')
_DETAIL_RE = re.compile(r'\[(\w+)\],(?:Balance|TFT)(?:N1?)\[(?:Table|Compte)\],'
                        r'">=(\d+)",(?:Balance|TFT)(?:N1?)\[(?:Table|Compte)\],"<(\d+)"')
_TABLE_RE = re.compile(r'SUMIFS\(((?:Balance|TFT)(?:N1?))\[')


def controles_map(c, sheets_raw, balN, balN1):
    plages = []
    for feuille, cellules in (sheets_raw or {}).items():
        if not isinstance(cellules, dict):
            continue
        for coord, formule in cellules.items():
            if not (isinstance(formule, str) and "SUMIFS" in formule):
                continue
            for m in _SUMIFS_RE.finditer(formule):
                lo_op, lo, hi_op, hi = m.group(1), int(m.group(2)), m.group(3), int(m.group(4))
                if lo > 99999 or hi > 99999:
                    c.add("MAP-02", "MAP",
                          "%s!%s : borne hors domaine (la clef Table plafonne a 5 chiffres) "
                          "- la formule retourne toujours zero" % (feuille, coord), BLOQUANT)
                elif lo_op.startswith(">") and hi_op.startswith("<") and lo >= hi:
                    c.add("MAP-01", "MAP",
                          "%s!%s : plage impossible [%d, %d[ - la formule retourne toujours zero"
                          % (feuille, coord, lo, hi), BLOQUANT)
                else:
                    plages.append((lo_op, lo, hi_op, hi))
    # MAP-04 : double captage a l'interieur d'une meme cellule.
    #
    # Limite volontaire : l'analyse ne porte que sur les formules qui sont une
    # somme PLATE de SUMIFS. Sur les formules contenant IF(...) ou des groupes
    # parenthetiques du type -(A+B), le signe effectif de chaque terme ne peut
    # pas etre determine par une simple lecture lineaire, et toute detection y
    # serait un faux positif. Mieux vaut ne rien dire que se tromper.
    for feuille, cellules in (sheets_raw or {}).items():
        if not isinstance(cellules, dict):
            continue
        for coord, formule in cellules.items():
            if not (isinstance(formule, str) and "SUMIFS" in formule):
                continue
            compact = "".join(formule.split())
            if not _PLATE_RE.match(compact):
                continue
            termes = []
            for m in _TERME_RE.finditer(compact):
                signe = m.group(1) or "+"
                seg = m.group(2)
                det = _DETAIL_RE.search(seg)
                tab = _TABLE_RE.search(seg)
                if not (det and tab):
                    continue
                champ, lo, hi = det.groups()
                termes.append((signe, tab.group(1), champ, int(lo), int(hi)))
            for i, (s, tb, ch, a, b) in enumerate(termes):
                for (s2, tb2, ch2, c2, e2) in termes[i + 1:]:
                    if (s, tb, ch) != (s2, tb2, ch2):
                        continue
                    lo, hi = max(a, c2), min(b, e2)
                    if lo < hi:
                        c.add("MAP-04", "MAP",
                              "%s!%s : les comptes %d a %d sont captes deux fois par "
                              "les plages [%d, %d[ et [%d, %d[ - le montant est double"
                              % (feuille, coord, lo, hi - 1, a, b, c2, e2), MAJEUR)

    if not plages:
        return
    cmp_ = {">=": lambda x, b: x >= b, "<=": lambda x, b: x <= b,
            ">": lambda x, b: x > b, "<": lambda x, b: x < b}

    def capte(t):
        return any(cmp_[a](t, lo) and cmp_[b](t, hi) for a, lo, b, hi in plages)

    for label, rows in (("N", balN), ("N-1", balN1)):
        for r in rows or []:
            if not capte(r.get("table", 0)):
                c.add("MAP-03", "MAP",
                      "Compte present en balance %s mais capte par aucun etat : "
                      "il disparait du bilan" % label, BLOQUANT,
                      r.get("compte"), _solde(r))


# ---------------------------------------------------------------------------
# INT  integrite de la balance
# ---------------------------------------------------------------------------
def controles_int(c, balN, balN1, overrides=None, mappings=None):
    for label, rows in (("N", balN), ("N-1", balN1)):
        if not rows:
            continue
        for code, champ_d, champ_c, nom in (
            ("INT-02", "be_debit", "be_credit", "balance d'entree"),
            ("INT-01", "mvt_debit", "mvt_credit", "mouvements"),
            ("INT-03", "bs_debit", "bs_credit", "balance de sortie"),
        ):
            d = sum(_n(r.get(champ_d)) for r in rows)
            cr = sum(_n(r.get(champ_c)) for r in rows)
            if abs(d - cr) > 0.5:
                c.add(code, "INT",
                      "Balance %s desequilibree sur les %s : debit %s / credit %s"
                      % (label, nom, _fmt(d), _fmt(cr)), BLOQUANT, None, d - cr)

        vus = {}
        for r in rows:
            cpt = str(r.get("compte"))
            ecart = _solde(r, "be") + _solde(r, "mvt") - _solde(r)
            if abs(ecart) > 0.5:
                c.add("INT-04", "INT",
                      "Balance %s : incoherence arithmetique, "
                      "balance d'entree + mouvements different du solde de sortie" % label,
                      BLOQUANT, cpt, ecart)
            if cpt in vus:
                c.add("INT-05", "INT",
                      "Balance %s : compte present en double" % label, BLOQUANT, cpt)
            vus[cpt] = True
            if not str(r.get("designation") or "").strip():
                c.add("INT-08", "INT",
                      "Balance %s : compte sans libelle" % label, INFO, cpt)
            # compte supprime du referentiel SYSCOHADA revise
            obs = compte_obsolete(r.get("table", 0))
            if obs:
                remplacant, libelle, sev = obs
                # un rattachement deja enregistre route correctement le montant :
                # l'alerte se transforme en simple rappel de renumerotation
                rattache = bool(mappings and _key4(r.get("table", 0)) in mappings)
                if rattache:
                    msg = ("Balance %s : compte supprime du SYSCOHADA, deja rattache "
                           "au compte %s. Pensez a le renumeroter dans votre "
                           "comptabilite." % (label, mappings[_key4(r.get("table", 0))]))
                    severite = INFO
                else:
                    msg = "Balance %s : %s" % (label, libelle)
                    if remplacant:
                        msg += ". Utiliser desormais le compte %s" % remplacant
                    severite = BLOQUANT if sev == "bloquant" else MAJEUR
                c.add("INT-13", "INT", msg, severite, cpt, _solde(r))

            # sans referentiel charge, la resolution est impossible : on ne
            # signale rien plutot que de declarer toute la balance hors plan
            if SENS_PLAN and not obs:
                sens, niveau = resolve_sens(r.get("table", 0), overrides, mappings)
                # La resolution a 3 chiffres est fiable : les sous-comptes d'une
                # meme racine a 3 chiffres partagent leur sens (4011 a 4017 tous
                # crediteurs). Seul l'echec complet merite un signalement.
                if niveau == 0:
                    c.add("INT-06", "INT",
                          "Balance %s : le compte %s n'existe pas au plan SYSCOHADA. "
                          "Son montant n'alimente aucune ligne des etats financiers. "
                          "Indiquez un compte de regularisation depuis la page de "
                          "codification : le rattachement sera conserve pour cet "
                          "exercice et les suivants." % (label, cpt),
                          MAJEUR, cpt, _solde(r))
            if r.get("table", 0) >= 90000:
                c.add("INT-10", "INT",
                      "Compte de classe 9 present dans la balance generale", INFO, cpt)
            # Un numero de compte commence par un chiffre. Tester seulement
            # table == 0 laissait passer les sous-totaux du type "TOTAL CLASSE 1"
            # : account_table_code en retire les lettres, le rattache au compte
            # 1000 et son montant entre dans le bilan sans aucune alerte.
            if not r.get("table", 0) or not cpt[:1].isdigit():
                c.add("INT-14", "INT",
                      "Balance %s : \"%s\" n'est pas un numero de compte (en-tete, "
                      "sous-total ou libelle de rupture reste dans le fichier). "
                      "%s Retirez la ligne depuis la page de codification, bouton "
                      "\"Supprimer les lignes sans numero de compte\"."
                      % (label, cpt,
                         ("Son montant de %s est pourtant agrege au compte %d."
                          % (_fmt(_solde(r)), r.get("table", 0) // 10)
                          if r.get("table", 0) and _solde(r) else
                          "Elle n'alimente aucun etat financier.")),
                      MAJEUR, cpt, _solde(r))

    # INT-12 : report du resultat N-1 en balance d'entree N.
    #
    # A la cloture de N-1 le resultat vit encore dans les classes 6 a 8 ; il est
    # vire en 12xx/13xx a l'ouverture de N. Le solde d'ouverture de ces comptes
    # ne peut donc PAS etre compare a leur solde de cloture N-1 : l'ecart normal
    # vaut exactement le resultat de l'exercice precedent. Le classeur d'origine
    # applique le meme ajustement dans son controle global (TABLE DE CONVERSION
    # M6/Z6, qui corrige les totaux par les classes 6 a 9).
    #
    # Le numero de compte porteur du resultat change souvent d'un exercice a
    # l'autre (139100 en N-1, 130900 en N sur un dossier reel) : le controle se
    # fait donc sur l'agregat 12xx+13xx, jamais compte par compte.
    if balN and balN1:
        resultat_n1 = -_somme(balN1, 60000, 90000)
        be_n = _somme(balN, 12000, 14000, "solde", "be")
        bs_n1 = _somme(balN1, 12000, 14000)
        attendu = bs_n1 - resultat_n1
        ecart = be_n - attendu
        if abs(ecart) > 0.5:
            c.add("INT-12", "INT",
                  "Report du resultat N-1 incorrect : la balance d'entree des comptes "
                  "12xx et 13xx est de %s, alors que la cloture N-1 (%s) augmentee du "
                  "resultat N-1 (%s) donne %s"
                  % (_fmt(be_n), _fmt(bs_n1), _fmt(-resultat_n1), _fmt(attendu)),
                  BLOQUANT, None, ecart)

    # INT-09 : rupture de report a nouveau, compte par compte
    if balN and balN1:
        iN, i1 = _index(balN), _index(balN1)
        ecarts = []
        for cpt in set(iN) | set(i1):
            rN, r1 = iN.get(cpt), i1.get(cpt)
            table = (rN or r1).get("table", 0)
            if table >= 60000:
                continue
            # comptes de report a nouveau et de resultat : traites par INT-12
            if 12000 <= table < 14000:
                continue
            be = _solde(rN, "be") if rN else 0.0
            bs = _solde(r1) if r1 else 0.0
            if abs(be - bs) > 0.5:
                ecarts.append((cpt, be - bs))
        # un reclassement se compense : deux ecarts opposes -> informatif
        restants = list(ecarts)
        apparies = set()
        for i, (c1, e1) in enumerate(ecarts):
            if c1 in apparies:
                continue
            for c2, e2 in ecarts[i + 1:]:
                if c2 in apparies:
                    continue
                if abs(e1 + e2) < 0.5:
                    apparies.add(c1)
                    apparies.add(c2)
                    c.add("INT-09", "INT",
                          "Reclassement entre exercices : le solde d'ouverture N "
                          "differe de la cloture N-1, compense par le compte %s" % c2,
                          INFO, c1, e1)
                    c.add("INT-09", "INT",
                          "Reclassement entre exercices : le solde d'ouverture N "
                          "differe de la cloture N-1, compense par le compte %s" % c1,
                          INFO, c2, e2)
                    break
        for cpt, ec in restants:
            if cpt in apparies:
                continue
            c.add("INT-09", "INT",
                  "Rupture de report a nouveau : le solde d'ouverture N ne correspond "
                  "pas au solde de cloture N-1", BLOQUANT, cpt, ec)


def _fmt(x):
    return "{:,.0f}".format(_n(x)).replace(",", " ")


# ---------------------------------------------------------------------------
# SEN  comptes de sens anormal
# ---------------------------------------------------------------------------
def controles_sen(c, balN, overrides=None, mappings=None):
    if not SENS_PLAN:
        return
    for r in balN or []:
        table = r.get("table", 0)
        sens, niveau = resolve_sens(table, overrides, mappings)
        solde = _solde(r)
        cpt = r.get("compte")

        # "N" : compte de transit qui doit etre solde a la cloture. Ce n'est pas
        # un sens mais une exigence de solde nul (virements de fonds, virements
        # internes) : tout solde residuel signale une operation non affectee.
        if sens == "N":
            if abs(solde) >= 0.5:
                c.add("SEN-18", "SEN",
                      "Compte de transit non solde a la cloture : "
                      "une operation n'a pas ete affectee", BLOQUANT, cpt, solde)
            continue

        # Comptes bancaires : signalement independant du sens attendu. Ces
        # comptes sont parametres en "M" car un solde crediteur n'est pas une
        # erreur, mais il merite d'etre porte a la connaissance du reviseur.
        if 52000 <= table < 52700 and solde < -0.5:
            if c.seuil(solde):
                c.add("SEN-13", "SEN",
                      "Solde bancaire crediteur : a verifier", JUSTIFIER, cpt, solde)
            continue

        if sens in (None, "M") or niveau == 0:
            continue
        if abs(solde) < 0.5:
            continue
        anormal = (sens == "D" and solde < 0) or (sens == "C" and solde > 0)
        if not anormal:
            continue

        # cas particuliers, plus parlants que le message generique
        if 57000 <= table < 58000:
            c.add("SEN-01", "SEN",
                  "Caisse creditrice : physiquement impossible", BLOQUANT, cpt, solde)
        elif 31000 <= table < 39000:
            c.add("SEN-12", "SEN",
                  "Stock negatif", BLOQUANT, cpt, solde)
        elif 28000 <= table < 29000:
            c.add("SEN-09", "SEN",
                  "Amortissements cumules au debit : erreur de sens sur une dotation "
                  "ou une sortie", BLOQUANT, cpt, solde)
        elif 10100 <= table < 10500:
            c.add("SEN-08", "SEN",
                  "Capital au debit : erreur d'imputation", BLOQUANT, cpt, solde)
        # Charges creditrices et produits debiteurs : signales quel que soit le
        # montant. Les notes les deduisent desormais du poste concerne, comme
        # le fait le compte de resultat ; sans ce signalement l'avoir ou
        # l'annulation disparaitrait de la vue du reviseur. Le seuil de
        # materialite ne s'applique donc pas ici.
        elif 60000 <= table < 70000:
            c.add("SEN-19", "SEN",
                  "Compte de charge a solde crediteur : avoir, annulation ou erreur "
                  "d'imputation. Le montant est deduit du poste dans la note et dans "
                  "le compte de resultat ; verifiez qu'il s'agit bien d'une reduction "
                  "de charge.", JUSTIFIER, cpt, solde)
        elif 70000 <= table < 80000:
            c.add("SEN-20", "SEN",
                  "Compte de produit a solde debiteur : avoir sur vente, annulation ou "
                  "erreur d'imputation. Le montant est deduit du poste dans la note et "
                  "dans le compte de resultat ; verifiez qu'il s'agit bien d'une "
                  "reduction de produit.", JUSTIFIER, cpt, solde)
        elif not c.seuil(solde):
            continue
        else:
            attendu = "debiteur" if sens == "D" else "crediteur"
            constate = "crediteur" if sens == "D" else "debiteur"
            severite = MAJEUR if niveau >= 3 else JUSTIFIER
            c.add("SEN-00", "SEN",
                  "Sens anormal : compte attendu %s, constate %s" % (attendu, constate),
                  severite, cpt, solde)


# ---------------------------------------------------------------------------
# ATT  comptes d'attente et de regularisation
# ---------------------------------------------------------------------------
def controles_att(c, balN):
    REGLES = [
        ("ATT-01", 47500, 47600, BLOQUANT,
         "Compte transitoire d'ajustement non solde : une operation n'a pas ete affectee"),
        ("ATT-02", 58500, 58600, BLOQUANT,
         "Compte de virements internes non solde"),
        # 185 a 188 : la borne s'arretait a 18700 et laissait hors controle les
        # comptes de liaison "produits" (187) et "societes en participation"
        # (188), qui doivent eux aussi etre soldes a la cloture.
        ("ATT-03", 18500, 18900, MAJEUR,
         "Compte de liaison non solde : les comptes 185 a 188 doivent etre "
         "soldes a la cloture, leur solde ne figure dans aucun poste du bilan"),
        ("ATT-04", 47600, 47700, JUSTIFIER,
         "Charges constatees d'avance : verifier le calcul du prorata"),
        ("ATT-05", 47700, 47800, JUSTIFIER,
         "Produits constates d'avance : verifier le calcul du prorata"),
        ("ATT-06", 47800, 47900, MAJEUR,
         "Ecart de conversion Actif : verifier la provision pour perte de change"),
        ("ATT-07", 47900, 48000, JUSTIFIER,
         "Ecart de conversion Passif a justifier"),
    ]
    for code, lo, hi, sev, msg in REGLES:
        for r in _dans(balN, lo, hi):
            solde = _solde(r)
            if abs(solde) < 0.5:
                continue
            if sev in (JUSTIFIER, MAJEUR) and not c.seuil(solde):
                continue
            c.add(code, "ATT", msg, sev, r.get("compte"), solde)

    # ATT-08 s'appuie sur le seuil de signification, pas sur le seuil absolu :
    # sans cela le controle remonte des dizaines de lignes sur les gros dossiers.
    total = abs(_somme(balN, 10000, 60000))
    seuil = max(c.p["seuil_absolu"] * 10,
                total * c.p["seuil_signification_pct"] / 100.0)
    for r in _dans(balN, 47100, 47500):
        solde = _solde(r)
        if abs(solde) < seuil:
            continue
        # Un solde conforme au sens attendu du compte n'a rien d'anormal :
        # 4712 "Crediteurs divers" est crediteur par nature. Seuls les comptes
        # dont le sens est indetermine, ou dont le solde part dans le mauvais
        # sens, meritent une justification. Les seconds sont deja couverts par
        # la famille SEN, on ne les redouble pas ici.
        sens, niveau = resolve_sens(r.get("table", 0))
        if sens in ("D", "C") and niveau > 0:
            continue
        c.add("ATT-08", "ATT",
              "Compte divers d'un montant significatif, au sens indetermine : "
              "a justifier", JUSTIFIER, r.get("compte"), solde)


# ---------------------------------------------------------------------------
# FIS  coherence fiscale
# ---------------------------------------------------------------------------
def controles_fis(c, balN, resultat):
    p = c.p
    # TVA facturee de l'exercice = mouvements CREDITEURS des comptes 443x. Le
    # debit de ces comptes correspond au virement vers la TVA due (4441) en fin
    # de periode declarative : le retenir annulerait la mesure.
    tva_col = abs(_somme(balN, 44300, 44400, "mvt_credit"))
    # Chiffre d'affaires NET : credit moins debit, pour tenir compte des rabais,
    # remises et ristournes accordes (7019, 7029...) qui viennent en diminution.
    ca = _somme(balN, 70000, 71000, "mvt_credit") - _somme(balN, 70000, 71000, "mvt_debit")
    ca = abs(ca)
    tva_rec = abs(_somme(balN, 44500, 44600, "mvt_debit"))
    achats = abs(_somme(balN, 60000, 61000, "mvt_debit"))

    pays = _pays(p)
    # Le taux normal de TVA est national. Lorsqu'il est inconnu pour l'Etat du
    # dossier, les controles de taux implicite n'ont aucun sens : on le dit, au
    # lieu de comparer a 18 % par defaut.
    taux_attendu = p.get("taux_tva")
    if pays["taux_tva"] is None and "taux_tva" not in (getattr(c, "p_explicites", None) or ()):
        taux_attendu = None
    if taux_attendu is None and (tva_col > 0 or tva_rec > 0):
        c.add("FIS-15", "FIS",
              "Taux normal de TVA inconnu pour %s : les controles de taux implicite "
              "(FIS-01 et FIS-14) sont desactives. Renseignez le taux dans les "
              "parametres de revision du dossier pour les activer."
              % pays["nom"], INFO)

    # Un taux non garanti ne doit pas se presenter comme une certitude : le
    # collaborateur qui oppose un ecart de taux a son client doit savoir d'ou
    # vient le taux de reference et a quelle date il a ete constate.
    surcharge = "taux_tva" in (getattr(c, "p_explicites", None) or ())
    if taux_attendu is not None and not surcharge \
            and pays["fiabilite"] not in ("verifie", "saisi") \
            and (tva_col > 0 or tva_rec > 0):
        c.add("FIS-16", "FIS",
              "Taux normal de TVA de %s %% retenu pour %s : cette valeur n'est pas "
              "garantie (source : %s%s). Confirmez-la aupres de l'administration "
              "fiscale avant d'opposer un ecart de taux au client, ou saisissez le "
              "taux exact dans les parametres de revision du dossier."
              % (_fmt_taux(taux_attendu), pays["nom"],
                 pays["source"] or "non documentee",
                 (", constatee en %s" % _fmt_periode(pays["verifie_le"]))
                 if pays["verifie_le"] else ""),
              INFO)

    if ca > 0 and tva_col > 0 and taux_attendu is not None:
        taux = 100.0 * tva_col / ca
        if abs(taux - p["taux_tva"]) > p["tva_tolerance_points"]:
            # On expose le detail du calcul : sans les composantes, le taux seul
            # ne permet aucune analyse. Le CA taxable implicite indique quelle
            # part du chiffre d'affaires porte effectivement de la TVA.
            ca_taxable = tva_col / (p["taux_tva"] / 100.0) if p["taux_tva"] else 0
            part = 100.0 * ca_taxable / ca if ca else 0
            c.add("FIS-01", "FIS",
                  "Taux de TVA collectee implicite de %.2f %% contre %s %% attendu "
                  "(%s). Calcul : TVA facturee %s (comptes 443x, mouvements crediteurs) "
                  "rapportee au chiffre d'affaires net %s (comptes 70x). "
                  "Au taux de %s %%, cette TVA correspondrait a un chiffre d'affaires "
                  "taxable de %s, soit %.1f %% du total : verifier que le solde releve "
                  "bien d'operations exonerees ou exportees."
                  % (taux, _fmt_taux(p["taux_tva"]), pays["nom"], _fmt(tva_col), _fmt(ca),
                     _fmt_taux(p["taux_tva"]), _fmt(ca_taxable), part),
                  JUSTIFIER, None, tva_col)
    if tva_col > 0 and ca == 0:
        c.add("FIS-02", "FIS",
              "TVA collectee sans chiffre d'affaires comptabilise", MAJEUR, None, tva_col)
    if ca > 0 and tva_col == 0:
        c.add("FIS-03", "FIS",
              "Chiffre d'affaires sans TVA collectee : verifier le regime d'exoneration",
              JUSTIFIER, None, ca)
    if tva_rec > 0 and achats == 0:
        c.add("FIS-04", "FIS",
              "TVA recuperable de %s comptabilisee (comptes 445x) sans aucun achat "
              "sur les comptes 60x" % _fmt(tva_rec), MAJEUR, None, tva_rec)
    elif tva_rec > 0 and achats > 0 and taux_attendu is not None:
        taux_rec = 100.0 * tva_rec / achats
        if abs(taux_rec - p["taux_tva"]) > p["tva_tolerance_points"]:
            c.add("FIS-14", "FIS",
                  "Taux de TVA recuperable implicite de %.2f %% contre %s %% attendu "
                  "(%s). Calcul : TVA recuperable %s (comptes 445x) rapportee aux achats %s "
                  "(comptes 60x). Verifier les achats non soumis a TVA et la TVA non "
                  "deductible." % (taux_rec, _fmt_taux(p["taux_tva"]), pays["nom"],
                                   _fmt(tva_rec), _fmt(achats)),
                  JUSTIFIER, None, tva_rec)

    tva_immo = abs(_somme(balN, 44510, 44520, "mvt_debit"))
    acq_immo = _somme(balN, 21000, 28000, "mvt_debit")
    if tva_immo > 0 and acq_immo == 0:
        c.add("FIS-05", "FIS",
              "TVA recuperable sur immobilisations sans acquisition d'immobilisation",
              MAJEUR, None, tva_immo)

    for r in _dans(balN, 44700, 44800):
        solde = _solde(r)
        if c.seuil(solde):
            c.add("FIS-08", "FIS",
                  "Retenues a la source non reversees a la cloture : solde de %s sur le "
                  "compte %s" % (_fmt(solde), r.get("compte")),
                  JUSTIFIER, r.get("compte"), solde)

    impot = abs(_somme(balN, 89000, 90000, "mvt_debit"))
    resultat_av = _somme(balN, 70000, 80000, "mvt_credit") - _somme(balN, 60000, 70000, "mvt_debit")
    if impot == 0 and resultat_av > 0:
        c.add("FIS-09", "FIS",
              "Aucun impot sur le resultat comptabilise alors que le resultat "
              "avant impot est beneficiaire", MAJEUR, None, resultat_av)
    if impot == 0 and resultat_av <= 0:
        c.add("FIS-12", "FIS",
              "Resultat deficitaire : verifier l'application de l'impot minimum forfaitaire",
              JUSTIFIER, None, resultat_av)


# ---------------------------------------------------------------------------
# SOC  coherence sociale et paie
# ---------------------------------------------------------------------------
def _detail_comptes(c, code, famille, rows, lo, hi, champ, quand, libelle, mini=None):
    """Emet une ligne informative par compte contribuant a un agregat.

    Sans ce detail, un controle portant sur une plage de comptes affiche un
    montant sans dire d'ou il vient : le reviseur ne peut ni le verifier ni
    savoir ou intervenir."""
    seuil = mini if mini is not None else c.p["seuil_absolu"] / 10.0
    for r in _dans(rows, lo, hi):
        v = _solde(r, quand) if champ == "solde" else _n(r.get(champ))
        if abs(v) < seuil:
            continue
        c.add(code, famille, libelle, INFO, r.get("compte"), v)


def controles_soc(c, balN):
    p = c.p
    salaires = abs(_somme(balN, 66100, 66400, "mvt_debit"))
    charges = abs(_somme(balN, 66400, 66500, "mvt_debit"))

    if charges > 0 and salaires == 0:
        c.add("SOC-01", "SOC",
              "Charges sociales de %s comptabilisees (comptes 664x) sans aucune "
              "remuneration sur les comptes 661x a 663x" % _fmt(charges),
              MAJEUR, None, charges)

    if salaires > 0 and charges > 0:
        ratio = 100.0 * charges / salaires
        if ratio < p["ratio_social_min"] or ratio > p["ratio_social_max"]:
            c.add("SOC-02", "SOC",
                  "Ratio charges sociales sur salaires de %.1f %%, hors de l'intervalle "
                  "attendu (%.0f a %.0f %%). Calcul : charges sociales %s (comptes 664x) "
                  "rapportees aux remunerations %s (comptes 661x a 663x). Verifier les "
                  "exonerations, le personnel detache et les charges comptabilisees "
                  "ailleurs." % (ratio, p["ratio_social_min"], p["ratio_social_max"],
                                 _fmt(charges), _fmt(salaires)),
                  JUSTIFIER, None, charges)
            _detail_comptes(c, "SOC-02D", "SOC", balN, 66400, 66500, "mvt_debit",
                            None, "Charge sociale de l'exercice")
            _detail_comptes(c, "SOC-02D", "SOC", balN, 66100, 66400, "mvt_debit",
                            None, "Remuneration de l'exercice")

    if salaires > 0:
        du = abs(_somme(balN, 42200, 42300))
        mois = du / (salaires / 12.0) if salaires else 0
        if du > salaires / 12.0 * 2:
            c.add("SOC-03", "SOC",
                  "Remunerations dues de %s au bilan (comptes 422x), soit %.1f mois de "
                  "salaire pour une masse salariale annuelle de %s"
                  % (_fmt(du), mois, _fmt(salaires)), JUSTIFIER, None, du)
            _detail_comptes(c, "SOC-03D", "SOC", balN, 42200, 42300, "solde",
                            "bs", "Remuneration due")

    dette_soc = abs(_somme(balN, 43000, 44000))
    if salaires > 0 and dette_soc > salaires / 2:
        mois = dette_soc / (salaires / 12.0)
        c.add("SOC-04", "SOC",
              "Dette envers les organismes sociaux de %s (comptes 43x), soit %.1f mois "
              "de salaire pour une masse salariale annuelle de %s. Verifier les "
              "cotisations non reversees et les eventuels moratoires."
              % (_fmt(dette_soc), mois, _fmt(salaires)), JUSTIFIER, None, dette_soc)
        _detail_comptes(c, "SOC-04D", "SOC", balN, 43000, 44000, "solde",
                        "bs", "Dette sociale au bilan")


# ---------------------------------------------------------------------------
# IMM  immobilisations et amortissements
# ---------------------------------------------------------------------------
def controles_imm(c, balN, balN1, manual):
    # Correspondance SYSCOHADA immobilisation -> amortissement :
    # 21x -> 281x, 22x -> 282x, 23x -> 283x, 24x -> 284x. Ce n'est pas un
    # decalage constant, d'ou le tableau explicite.
    CORRESP = (
        (21000, 22000, 28100, 28200, "immobilisations incorporelles", True),
        (22000, 23000, 28200, 28300, "terrains", False),
        (23000, 24000, 28300, 28400, "batiments et installations", True),
        (24000, 25000, 28400, 28500, "materiel et mobilier", True),
    )
    for lo, hi, alo, ahi, nom, amortissable in CORRESP:
        brut = _somme(balN, lo, hi)
        amort = abs(_somme(balN, alo, ahi))
        if brut > 0 and amort > brut + 0.5:
            c.add("IMM-01", "IMM",
                  "Amortissements cumules (%s) superieurs a la valeur brute (%s) sur les %s"
                  % (_fmt(amort), _fmt(brut), nom), BLOQUANT, str(lo // 1000), amort - brut)
        if amortissable and brut > 0 and amort == 0:
            c.add("IMM-03", "IMM",
                  "Aucun amortissement comptabilise sur les %s alors que le brut est de %s"
                  % (nom, _fmt(brut)), MAJEUR, str(lo // 1000), brut)
        if amortissable and brut > 0 and abs(amort - brut) < 0.5:
            c.add("IMM-04", "IMM",
                  "Les %s sont totalement amorties : verifier si les biens sont "
                  "encore en service" % nom, INFO, str(lo // 1000), brut)

    # Dotation portee en charge (681x) contre dotation creditee aux comptes
    # d'amortissement (28xx). Ces deux montants doivent etre egaux : c'est la
    # meme ecriture vue de ses deux cotes.
    charge = abs(_somme(balN, 68100, 68200, "mvt_debit"))
    creditee = abs(_somme(balN, 28000, 29000, "mvt_credit"))
    sorties = abs(_somme(balN, 28000, 29000, "mvt_debit"))
    cumul_n = abs(_somme(balN, 28000, 29000))
    cumul_n1 = abs(_somme(balN1, 28000, 29000))
    variation = cumul_n - cumul_n1
    ecart = charge - creditee
    if (charge or creditee) and abs(ecart) > c.p["seuil_absolu"]:
        c.add("IMM-02", "IMM",
              "Dotation aux amortissements incoherente. Detail du calcul : "
              "dotation portee en charge (comptes 681x) %s, dotation creditee aux "
              "amortissements (comptes 28xx) %s, ecart %s. Pour memoire : cumul N %s, "
              "cumul N-1 %s, variation %s, sorties de l'exercice %s."
              % (_fmt(charge), _fmt(creditee), _fmt(ecart),
                 _fmt(cumul_n), _fmt(cumul_n1), _fmt(variation), _fmt(sorties)),
              MAJEUR, None, ecart)
        # Detail par categorie : indique ou se situe l'ecart.
        for lo, hi, nom in ((28100, 28200, "281 incorporelles"),
                            (28200, 28300, "282 terrains"),
                            (28300, 28400, "283 batiments"),
                            (28400, 28500, "284 materiel"),
                            (28500, 29000, "285-289 autres")):
            cn = abs(_somme(balN, lo, hi))
            c1 = abs(_somme(balN1, lo, hi))
            dot = abs(_somme(balN, lo, hi, "mvt_credit"))
            sor = abs(_somme(balN, lo, hi, "mvt_debit"))
            if not (cn or c1 or dot or sor):
                continue
            c.add("IMM-02D", "IMM",
                  "%s : cumul N %s, cumul N-1 %s, dotation de l'exercice %s, "
                  "sorties %s" % (nom, _fmt(cn), _fmt(c1), _fmt(dot), _fmt(sor)),
                  INFO, str(lo // 10), cn - c1)

    prod_cession = abs(_somme(balN, 82000, 83000, "mvt_credit"))
    if prod_cession > 0 and sorties == 0:
        c.add("IMM-05", "IMM",
              "Produit de cession comptabilise sans sortie d'amortissement",
              MAJEUR, None, prod_cession)

    # recoupement avec l'inventaire SUPPL4
    inv = (manual or {}).get("SUPPL4") or {}
    if inv:
        tot_acq = sum(_n(v) for k, v in inv.items() if str(k).upper().startswith("G"))
        brut_bal = _somme(balN, 21000, 28000)
        if tot_acq > 0 and abs(tot_acq - brut_bal) > c.p["seuil_absolu"]:
            c.add("IMM-08", "IMM",
                  "Ecart entre l'inventaire SUPPL4 (%s) et les comptes d'immobilisations "
                  "de la balance (%s)" % (_fmt(tot_acq), _fmt(brut_bal)),
                  MAJEUR, None, tot_acq - brut_bal)


# ---------------------------------------------------------------------------
# INV  rapprochement de l'inventaire SUPPL4 avec la balance
# ---------------------------------------------------------------------------
# SUPPL4 est saisi a la main (ou importe d'un fichier d'inventaire) tandis que
# les NOTES 3A et 3C se calculent sur la balance. Rien ne les rapprochait : un
# inventaire incomplet partait a la DGI avec des notes justes, et la
# contradiction n'apparaissait qu'au controle fiscal.

# Libelles des rubriques de la NOTE 3A, par ligne du modele. Les plages de
# comptes, elles, sont lues dans les formules du classeur : si la DGI les
# change, le controle suit sans retouche.
RUBRIQUES_3A = {
    12: "Frais de developpement et de prospection",
    13: "Brevets, licences, logiciels",
    14: "Fonds commercial et droit au bail",
    15: "Autres immobilisations incorporelles",
    17: "Terrains hors immeuble de placement",
    18: "Terrains - immeuble de placement",
    19: "Batiments hors immeuble de placement",
    20: "Batiments - immeuble de placement",
    21: "Amenagements, agencements et installations",
    22: "Materiel, mobilier et actifs biologiques",
    23: "Materiel de transport",
    25: "Avances et acomptes sur immobilisations incorporelles",
    26: "Avances et acomptes sur immobilisations corporelles",
    28: "Titres de participation",
    29: "Autres immobilisations financieres",
}


def _plages_rubriques_3a(sheets_raw):
    """{ligne du modele: (debut, fin)} lu dans les SUMIFS de la colonne D."""
    plages = {}
    raw = (sheets_raw or {}).get("NOTE 3A") or {}
    for ligne in RUBRIQUES_3A:
        f = raw.get("D%d" % ligne)
        if not isinstance(f, str):
            continue
        debut = re.search(r'">=\s*(\d+)"', f)
        fin = re.search(r'"<\s*(\d+)"', f)
        if debut and fin:
            plages[ligne] = (int(debut.group(1)), int(fin.group(1)))
    return plages


def _lignes_suppl4(manual, textes):
    """Lignes de l'inventaire : [{rang, compte, designation, G, H, I, L}]."""
    raw = (manual or {}).get("SUPPL4") or {}
    txt = (textes or {}).get("SUPPL4") or {}
    rangs = set()
    for cle in list(raw) + list(txt):
        m = re.match(r"^(?:D|desig|compte|date)_?([A-Za-z]*)_?(\d+)$", str(cle))
        m2 = re.match(r"^D_([A-Za-z])_(\d+)$", str(cle))
        m3 = re.match(r"^(?:desig|compte|date)_(\d+)$", str(cle))
        if m2:
            rangs.add(int(m2.group(2)))
        elif m3:
            rangs.add(int(m3.group(1)))
    lignes = []
    for i in sorted(rangs):
        def v(col):
            for cle in ("D_%s_%d" % (col, i), "D_%s_%d" % (col.lower(), i)):
                if cle in raw:
                    return _n(raw[cle])
            return 0.0
        lignes.append({
            "rang": i,
            "compte": str(txt.get("compte_%d" % i, "") or "").strip(),
            "designation": str(txt.get("desig_%d" % i, "") or "").strip(),
            "G": v("G"), "H": v("H"), "I": v("I"), "L": v("L"),
        })
    return lignes


def _cle_compte(compte):
    """Numero de compte ramene a la clef Table a 5 chiffres de la balance."""
    chiffres = "".join(c for c in str(compte) if c.isdigit())
    if not chiffres:
        return None
    return int(chiffres[:5].ljust(5, "0"))


def controles_inventaire(c, manual, textes, balN, notes, sheets_raw):
    """Rapproche l'inventaire SUPPL4 des NOTES 3A et 3C."""
    lignes = _lignes_suppl4(manual, textes)
    if not lignes:
        return                      # pas d'inventaire saisi : rien a rapprocher

    n3a = (notes or {}).get("NOTE 3A") or {}
    n3c = (notes or {}).get("NOTE 3C") or {}
    m3a = (manual or {}).get("NOTE 3A") or {}
    seuil = 1000.0                  # en deca, c'est un arrondi de saisie

    inv_brut = sum(l["G"] for l in lignes)
    inv_ant  = sum(l["H"] for l in lignes)
    inv_exo  = sum(l["I"] for l in lignes)
    inv_cess = sum(l["L"] for l in lignes)

    def comparer(code, libelle, inventaire, liasse, precision):
        ecart = inventaire - liasse
        if abs(ecart) < 0.5:
            return
        gravite = JUSTIFIER if abs(ecart) >= seuil else INFO
        c.add(code, "IMM",
              "%s : l'inventaire SUPPL4 totalise %s, %s en annonce %s, soit un "
              "ecart de %s. %s"
              % (libelle, _fmt(inventaire), precision, _fmt(liasse), _fmt(ecart),
                 "Completez l'inventaire ou corrigez la balance."
                 if abs(ecart) >= seuil else
                 "Ecart inferieur a 1 000 : il s'agit vraisemblablement d'arrondis "
                 "de saisie ligne a ligne."),
              gravite, None, abs(ecart))

    if "J30" in n3a:
        comparer("IMM-20", "Valeurs brutes des immobilisations", inv_brut,
                 _n(n3a.get("J30")), "la NOTE 3A (immobilisations brutes a la cloture)")
    if "D24" in n3c:
        comparer("IMM-21", "Amortissements anterieurs", inv_ant,
                 _n(n3c.get("D24")), "la NOTE 3C (cumul a l'ouverture)")
    if "F24" in n3c:
        comparer("IMM-22", "Dotations aux amortissements de l'exercice", inv_exo,
                 _n(n3c.get("F24")), "la NOTE 3C (dotations de l'exercice)")

    # --- cessions : la NOTE 3A les connait, l'inventaire doit les detailler ---
    plages = _plages_rubriques_3a(sheets_raw)
    for ligne, (lo, hi) in sorted(plages.items()):
        # Meme calcul que le classeur : mouvements crediteurs de la plage,
        # moins les virements de poste a poste saisis en colonne I.
        mvt = _somme(balN, lo, hi, "mvt_credit")
        virements = _n(m3a.get("I%d" % ligne))
        cession = mvt - virements
        if cession < seuil:
            continue
        candidates = [l for l in lignes
                      if (_cle_compte(l["compte"]) or 0) >= lo
                      and (_cle_compte(l["compte"]) or 0) < hi]
        detaille = sum(l["L"] for l in candidates)
        if abs(detaille - cession) < 0.5:
            continue
        # Lignes les plus probables : meme rubrique, aucun prix de cession
        # saisi, valeur d'acquisition la plus proche du montant sorti.
        probables = sorted((l for l in candidates if not l["L"]),
                           key=lambda l: abs(l["G"] - cession))[:3]
        pistes = " ; ".join(
            "ligne %d compte %s \"%s\" (valeur %s)"
            % (l["rang"] + 1, l["compte"] or "?", (l["designation"] or "sans libelle")[:40],
               _fmt(l["G"]))
            for l in probables)
        c.add("IMM-23", "IMM",
              "%s : la NOTE 3A constate une sortie de %s (mouvements crediteurs "
              "%d a %d, hors virements de poste a poste), alors que l'inventaire "
              "SUPPL4 ne detaille que %s de prix de cession sur cette rubrique. "
              "La valeur finale reste juste, mais la sortie n'apparait pas dans le "
              "tableau des amortissements : e-impots y verra une contradiction "
              "entre deux notes.%s"
              % (RUBRIQUES_3A.get(ligne, "Rubrique %d" % ligne), _fmt(cession),
                 lo, hi, _fmt(detaille),
                 (" Lignes probables : " + pistes + ".") if pistes else
                 " Aucune ligne d'inventaire ne porte sur cette rubrique."),
              JUSTIFIER, None, abs(cession - detaille))

    # --- cas inverse : une cession saisie que la balance ne connait pas ------
    if inv_cess:
        total_sorties = 0.0
        for ligne, (lo, hi) in plages.items():
            total_sorties += max(0.0, _somme(balN, lo, hi, "mvt_credit")
                                 - _n(m3a.get("I%d" % ligne)))
        if inv_cess - total_sorties >= seuil:
            c.add("IMM-24", "IMM",
                  "L'inventaire SUPPL4 declare %s de prix de cession alors que la "
                  "balance ne fait apparaitre que %s de sorties d'immobilisations. "
                  "Verifiez que les cessions ont bien ete comptabilisees."
                  % (_fmt(inv_cess), _fmt(total_sorties)),
                  JUSTIFIER, None, inv_cess - total_sorties)

    # Totaux SUPPL4 non transmis : la limite vient du portail, pas de nous.
    # Le collaborateur doit savoir pourquoi sa ligne TOTAL sera vide sur le
    # brouillon DGI, sans quoi il croira a une regression de l'application.
    if len(lignes) > 30:
        c.add("IMM-26", "IMM",
              "Inventaire de %d lignes : la ligne de total n'est volontairement "
              "pas transmise dans le fichier XML. Le portail e-impots n'imprime "
              "qu'une seule page du tableau SUPPL4 lorsqu'il recoit ce total : "
              "vous perdriez %d lignes sur le brouillon. Les montants restent "
              "justes et la DGI recalcule le total ; l'export Excel, lui, porte "
              "bien la ligne de total (%s de valeur d'acquisition)."
              % (len(lignes), len(lignes) - 30, _fmt(inv_brut)), INFO)

    # --- lignes rattachees a un compte hors immobilisations -----------------
    hors = [l for l in lignes if l["compte"] and not (
        21000 <= (_cle_compte(l["compte"]) or 0) < 28000)]
    if hors:
        c.add("IMM-25", "IMM",
              "%d ligne(s) d'inventaire portent un compte hors de la classe des "
              "immobilisations (21 a 27) : %s. Elles alourdissent le tableau sans "
              "etre rapprochables des notes."
              % (len(hors), " ; ".join("ligne %d compte %s" % (l["rang"] + 1, l["compte"])
                                       for l in hors[:5])),
              INFO)

# ---------------------------------------------------------------------------
# STK  stocks
# ---------------------------------------------------------------------------
def controles_stk(c, balN, balN1):
    # variation de stocks : mvt(603x) doit valoir -(SF - SI)
    for lo, hi, lo_v, hi_v, nom in (
        (31000, 32000, 60310, 60320, "marchandises"),
        (32000, 33000, 60320, 60330, "matieres premieres"),
        (33000, 34000, 60330, 60340, "autres approvisionnements"),
    ):
        sf = _somme(balN, lo, hi)
        si = _somme(balN, lo, hi, "solde", "be")
        var = _somme(balN, lo_v, hi_v, "solde", "mvt")
        if abs(sf - si) < 0.5 and abs(var) < 0.5:
            continue
        ecart = var + (sf - si)
        if abs(ecart) > c.p["seuil_absolu"]:
            c.add("STK-01", "STK",
                  "Variation de stock %s incoherente : ecriture de variation %s, "
                  "variation reelle du stock %s" % (nom, _fmt(var), _fmt(sf - si)),
                  BLOQUANT, None, ecart)
        if abs(sf - si) > 0.5 and abs(var) < 0.5:
            c.add("STK-03", "STK",
                  "Stock %s modifie sans ecriture de variation" % nom,
                  BLOQUANT, None, sf - si)

    for lo, hi in ((31000, 39000),):
        for r in _dans(balN, lo, hi):
            table = r.get("table", 0)
            if 39000 <= table:
                continue
    depr = abs(_somme(balN, 39000, 40000))
    brut = _somme(balN, 31000, 39000)
    if depr > brut + 0.5:
        c.add("STK-04", "STK",
              "Depreciation des stocks superieure a la valeur brute", BLOQUANT, None, depr - brut)

    sf_tot = _somme(balN, 31000, 39000)
    sf_n1 = _somme(balN1, 31000, 39000)
    if sf_tot > 0 and abs(sf_tot - sf_n1) < 0.5:
        c.add("STK-05", "STK",
              "Stock strictement identique a N-1 : l'inventaire physique a-t-il ete realise ?",
              MAJEUR, None, sf_tot)


# ---------------------------------------------------------------------------
# VAR  variations N / N-1
# ---------------------------------------------------------------------------
def controles_var(c, balN, balN1, bilan):
    p = c.p
    iN, i1 = _index(balN), _index(balN1)
    total_bilan = abs(_somme(balN, 10000, 60000))
    seuil = max(p["seuil_absolu"] * 10,
                total_bilan * p["seuil_signification_pct"] / 100.0)

    for cpt in set(iN) | set(i1):
        rN, r1 = iN.get(cpt), i1.get(cpt)
        sN = _solde(rN) if rN else 0.0
        s1 = _solde(r1) if r1 else 0.0
        ecart = sN - s1
        if rN and not r1 and abs(sN) >= seuil:
            c.add("VAR-03", "VAR", "Compte nouveau en N", INFO, cpt, sN)
            continue
        if r1 and not rN and abs(s1) >= seuil:
            c.add("VAR-02", "VAR",
                  "Compte mouvemente en N-1 et absent en N", JUSTIFIER, cpt, s1)
            continue
        if abs(ecart) >= seuil and abs(s1) > 0:
            pct = 100.0 * ecart / abs(s1)
            if abs(pct) >= p["seuil_variation_pct"]:
                c.add("VAR-01", "VAR",
                      "Variation de %+.0f %% par rapport a N-1 (%s -> %s)"
                      % (pct, _fmt(s1), _fmt(sN)), JUSTIFIER, cpt, ecart)

    cp = -_somme(balN, 10000, 20000)
    capital = -_somme(balN, 10100, 10500)
    if capital > 0 and cp < capital / 2:
        c.add("VAR-09", "VAR",
              "Capitaux propres inferieurs a la moitie du capital social : "
              "regularisation exigee par l'Acte uniforme OHADA", MAJEUR, None, cp)

    for r in _dans(balN, 46200, 46300):
        solde = _solde(r)
        if solde > 0 and c.seuil(solde):
            c.add("VAR-10", "VAR",
                  "Compte courant d'associe debiteur : interdit dans certaines formes sociales",
                  MAJEUR, r.get("compte"), solde)


# ---------------------------------------------------------------------------
# ETA  coherence inter-etats
# ---------------------------------------------------------------------------
# Definition exacte de la tresorerie retenue par le TFT, relevee sur la
# cellule TFT!I10 du classeur officiel. Le bilan applique la meme, a ceci
# pres qu'il ignore le compte 4726. Toute comparaison doit partir de la
# meme definition, sans quoi l'ecart annonce n'est pas celui que le
# comptable peut corriger.
#   (signe, colonne, borne basse, borne haute)
TRESORERIE_TFT = (
    (+1, "debit",  50000, 51000),   # titres de placement
    (-1, "credit", 59000, 59100),
    (+1, "debit",  51000, 52000),   # valeurs a encaisser
    (-1, "credit", 59100, 59200),
    (+1, "debit",  52000, 58000),   # banques, caisses
    (+1, "debit",  58100, 58300),   # virements de fonds
    (-1, "credit", 59200, 59500),
    (-1, "credit", 56400, 56600),   # concours bancaires
    (-1, "credit", 52000, 54000),   # banques crediteurs
    (-1, "credit", 56100, 56200),
    (-1, "credit", 56600, 56700),
    (-1, "credit", 47260, 47270),   # present dans le TFT, absent du bilan
)


def _tresorerie_tft(rows, quand="bs"):
    """Tresorerie au sens du TFT, sur la balance d'entree ou de sortie."""
    total = 0.0
    for signe, colonne, lo, hi in TRESORERIE_TFT:
        champ = "%s_%s" % (quand, colonne)
        for r in rows or []:
            if lo <= r.get("table", 0) < hi:
                total += signe * _n(r.get(champ))
    return total


def _mouvements_tresorerie(rows, tol):
    """Variation de chaque compte de tresorerie, de l'ouverture a la cloture."""
    bornes = {(lo, hi) for _s, _c, lo, hi in TRESORERIE_TFT}
    mouvements = []
    for r in rows or []:
        t = r.get("table", 0)
        if not any(lo <= t < hi for lo, hi in bornes):
            continue
        variation = _solde(r) - _solde(r, "be")
        if abs(variation) > tol:
            mouvements.append((str(r.get("compte")), variation))
    mouvements.sort(key=lambda x: -abs(x[1]))
    return mouvements


def controles_eta(c, bilan, resultat, tft, balN, balN1=None, notes=None,
                  manual=None, tftn=None, sheets_raw=None):
    def v(d, k):
        return _n((d or {}).get(k))

    # Coordonnees reelles du classeur : BILAN actif total general = H39,
    # passif total general = M39, RESULTAT net = I52, TFT tresorerie 31/12 = I40.
    tol = max(1.0, c.p["seuil_absolu"] / 1000.0)

    actif = v(bilan, "H39")
    passif = v(bilan, "M39")
    if actif and passif and abs(actif - passif) > tol:
        # Le constat seul ("le bilan ne tombe pas juste") n'oriente vers rien.
        # On donne la decomposition de l'actif (brut moins amortissements) et
        # le montant des comptes de bilan que la codification laisse de cote :
        # dans la quasi-totalite des cas l'ecart vient de la.
        brut = v(bilan, "F39")
        amort = v(bilan, "G39")
        ecart = actif - passif
        detail = ("Actif brut %s moins amortissements et depreciations %s = actif net %s."
                  % (_fmt(brut), _fmt(amort), _fmt(actif)))
        # L'ecart se lit presque toujours dans l'une de ces trois directions.
        if amort and abs(abs(ecart) - abs(amort)) <= tol:
            detail += (" L'ecart est exactement egal aux amortissements : verifiez que "
                       "les comptes 28xx / 29xx sont bien crediteurs en balance.")
        detail += (" Un ecart de ce type vient d'un compte de bilan qu'aucune ligne des "
                   "etats ne capte : ouvrez la page Codification des comptes et traitez "
                   "les comptes marques NON CODIFIE ou Par racine, en commencant par ceux "
                   "dont le solde approche %s." % _fmt(abs(ecart)))
        c.add("ETA-01", "ETA",
              "Bilan desequilibre : total actif %s, total passif %s. %s"
              % (_fmt(actif), _fmt(passif), detail),
              BLOQUANT, None, ecart)

    # A la cloture de N le resultat n'est pas encore vire en 13xx : il vit dans
    # les classes 6 a 8. La reference est donc le solde de ces classes, pas le
    # compte 13. Ce controle valide le mapping de la feuille RESULTAT.
    # ETA-15 : le resultat doit egaler le solde des comptes de bilan de la
    # BALANCE BRUTE, avant toute codification. Un rattachement qui fait changer
    # un compte de classe deplace son montant entre bilan et resultat sans
    # desequilibrer le bilan : aucun autre controle ne le verrait.
    res_cr_ = v(resultat, "I52")
    brut_15 = sum(_solde(r) for r in (balN or [])
                  if 10000 <= r.get("table_origine", r.get("table", 0)) < 60000)
    if res_cr_ and abs(res_cr_ - brut_15) > tol:
        c.add("ETA-15", "ETA",
              "Le resultat de l'exercice (%s) ne correspond pas au solde des comptes "
              "de bilan de la balance (%s), ecart de %s. Verifiez la codification : "
              "un compte rattache a une autre classe deplace son montant entre le "
              "bilan et le compte de resultat."
              % (_fmt(res_cr_), _fmt(brut_15), _fmt(res_cr_ - brut_15)),
              BLOQUANT, None, res_cr_ - brut_15)

    res_cr = v(resultat, "I52")
    res_bal = -_somme(balN, 60000, 90000)
    if res_cr and abs(res_cr - res_bal) > tol:
        c.add("ETA-02", "ETA",
              "Resultat du compte de resultat (%s) different du resultat calcule "
              "directement sur les classes 6 a 8 de la balance (%s)"
              % (_fmt(res_cr), _fmt(res_bal)), BLOQUANT, None, res_cr - res_bal)

    # ── TFT : coherence interne et rattachement a la balance ────────────────
    A = v(tft, "I10")     # tresorerie au 1er janvier
    B = v(tft, "I19")     # flux operationnels
    C_ = v(tft, "I26")    # flux d'investissement
    F = v(tft, "I38")     # flux de financement (D+E)
    VARI = v(tft, "I39")  # variation de la periode
    FIN = v(tft, "I40")   # tresorerie au 31 decembre
    tres_n = _somme(balN, 50000, 60000)
    tres_n1 = _somme(balN1, 50000, 60000)

    if any((A, B, C_, F, VARI, FIN)):
        if abs(B + C_ + F - VARI) > tol:
            c.add("ETA-10", "ETA",
                  "TFT : la variation de tresorerie (%s) ne correspond pas a la somme "
                  "des flux operationnels, d'investissement et de financement (%s)"
                  % (_fmt(VARI), _fmt(B + C_ + F)), BLOQUANT, None, B + C_ + F - VARI)
        if abs(A + VARI - FIN) > tol:
            c.add("ETA-11", "ETA",
                  "TFT : tresorerie d'ouverture (%s) plus variation (%s) ne donne pas "
                  "la tresorerie de cloture (%s)" % (_fmt(A), _fmt(VARI), _fmt(FIN)),
                  BLOQUANT, None, A + VARI - FIN)
        # Comparaison a definition egale : la cloture attendue se calcule sur
        # la balance de sortie avec la formule meme du TFT (voir TFT!I10),
        # et non sur une somme brute de la classe 5 qui n'a pas les memes
        # bornes. L'ecart restant est alors reellement imputable au TFT.
        cloture_reelle = _tresorerie_tft(balN, "bs")
        ouverture_reelle = _tresorerie_tft(balN, "be")
        if abs(FIN - cloture_reelle) > tol:
            variation_reelle = cloture_reelle - ouverture_reelle
            mouvements = _mouvements_tresorerie(balN, tol)
            detail = ", ".join("%s (%s)" % (cpt, _fmt(m)) for cpt, m in mouvements[:6])
            manque_detail = ""
            if not tftn and any(abs(m) > tol for _c, m in mouvements):
                manque_detail = (" Le detail TFT (feuille Table TFT) n'a pas ete "
                                 "importe alors que les comptes de tresorerie ont "
                                 "bouge : plusieurs lignes de flux restent a zero.")
            transit = sum(_n(r.get("bs_debit")) for r in (balN or [])
                          if 58300 <= r.get("table", 0) < 59000)
            if abs(transit) > tol:
                manque_detail += (" A noter : %s figurent sur des comptes 583 a 589 "
                                  "(virements de fonds). Le bilan les compte dans la "
                                  "tresorerie, le TFT non. Ces comptes de transit "
                                  "doivent etre soldes a la cloture." % _fmt(transit))
            c.add("ETA-12", "ETA",
                  "TFT : tresorerie de cloture (%s) differente de la tresorerie de la "
                  "balance au sens du TFT, comptes 50 a 582 moins les 59 et les "
                  "concours bancaires (%s), ecart de %s. Decomposition : ouverture %s + flux du "
                  "TFT %s = %s, alors que la variation reelle des comptes de tresorerie "
                  "est de %s. L'ecart porte donc sur les flux, repartis en operationnels "
                  "%s, investissement %s, financement %s.%s Comptes de tresorerie ayant "
                  "le plus bouge : %s."
                  % (_fmt(FIN), _fmt(cloture_reelle), _fmt(FIN - cloture_reelle),
                     _fmt(ouverture_reelle), _fmt(VARI), _fmt(ouverture_reelle + VARI),
                     _fmt(variation_reelle), _fmt(B), _fmt(C_), _fmt(F),
                     manque_detail, detail or "aucun"),
                  BLOQUANT, None, FIN - cloture_reelle)
        if balN1 and abs(A - tres_n1) > tol:
            # Sans le detail par compte, ce constat n'indique pas ou chercher.
            # La cause est toujours la meme : pour au moins un compte 5x, la
            # balance d'entree de N ne reprend pas la balance de sortie de N-1.
            ouverture = {}
            for r in (balN or []):
                if 50000 <= r.get("table", 0) < 60000:
                    cpt = str(r.get("compte"))
                    ouverture[cpt] = ouverture.get(cpt, 0.0) + _solde(r, "be")
            cloture = {}
            for r in (balN1 or []):
                if 50000 <= r.get("table", 0) < 60000:
                    cpt = str(r.get("compte"))
                    cloture[cpt] = cloture.get(cpt, 0.0) + _solde(r)
            ecarts = []
            for cpt in sorted(set(ouverture) | set(cloture)):
                d = ouverture.get(cpt, 0.0) - cloture.get(cpt, 0.0)
                if abs(d) > tol:
                    ecarts.append((cpt, ouverture.get(cpt, 0.0), cloture.get(cpt, 0.0), d))
            ecarts.sort(key=lambda x: -abs(x[3]))
            CONSEIL = ("La balance d'entree de N doit reprendre a l'identique la balance "
                       "de sortie de N-1 : corrigez le report des a-nouveaux dans votre "
                       "logiciel de comptabilite, puis reimportez la balance.")
            # Une anomalie par compte : elle porte alors un numero, remonte dans
            # la page de revue en face du compte concerne, et se justifie ou se
            # solde compte par compte. Une ligne globale sans numero n'est
            # actionnable par personne.
            for cpt, ouv, clo, d in ecarts:
                if not clo:
                    motif = ("le compte n'existe pas dans la balance N-1 alors qu'il "
                             "s'ouvre a %s en N" % _fmt(ouv))
                elif not ouv:
                    motif = ("le compte clot a %s en N-1 mais ne s'ouvre pas en N"
                             % _fmt(clo))
                else:
                    motif = ("ouverture N %s contre cloture N-1 %s" % (_fmt(ouv), _fmt(clo)))
                c.add("ETA-13", "ETA",
                      "Report des a-nouveaux : %s, soit un ecart de %s. %s"
                      % (motif, _fmt(d), CONSEIL),
                      BLOQUANT, cpt, d)
            # Le TFT peut porter une tresorerie d'ouverture saisie a la main :
            # elle ne se deduit alors d'aucun compte et le detail ci-dessus ne
            # la couvre pas. On ne signale ce residu que s'il existe vraiment.
            residu = (A - tres_n1) - sum(x[3] for x in ecarts)
            if abs(residu) > tol or not ecarts:
                c.add("ETA-13", "ETA",
                      "TFT : tresorerie d'ouverture (%s) differente de la cloture des "
                      "comptes de tresorerie en N-1 (%s)%s. La tresorerie d'ouverture du "
                      "TFT ne se deduit pas des comptes 5x de la balance : verifiez la "
                      "saisie de la feuille TFT."
                      % (_fmt(A), _fmt(tres_n1),
                         ", dont %s sans compte identifiable" % _fmt(residu) if ecarts else ""),
                      BLOQUANT, None, residu if ecarts else A - tres_n1)
        tres_bilan = v(bilan, "H37") - v(bilan, "M37")
        if tres_bilan and abs(FIN - tres_bilan) > tol:
            # Le TFT retranche le compte 4726, pas le bilan : c'est la seule
            # difference de definition entre les deux, et elle s'explique.
            c4726 = sum(_n(r.get("bs_credit")) for r in (balN or [])
                        if 47260 <= r.get("table", 0) < 47270)
            # Le bilan compte les comptes 583 a 589 dans la tresorerie (cellule
            # F36, bornes 58100-59000), le TFT s'arrete a 58300. Avec le 4726,
            # ce sont les deux seules differences de definition entre les deux
            # etats : le pont ci-dessous explique l'ecart en entier.
            transit = sum(_n(r.get("bs_debit")) for r in (balN or [])
                          if 58300 <= r.get("table", 0) < 59000)
            ecart = FIN - tres_bilan
            ponts = []
            if abs(transit) > tol:
                ponts.append("comptes 583 a 589, virements de fonds, que le bilan "
                             "compte et pas le TFT : %s" % _fmt(transit))
            if abs(c4726) > tol:
                ponts.append("compte 4726, que le TFT retranche et pas le bilan : %s"
                             % _fmt(c4726))
            reste = ecart + transit + c4726
            if ponts:
                piste = (" Difference de definition entre les deux etats : %s. Reste %s "
                         "imputable aux flux du TFT : voir le detail donne par ETA-12."
                         % (" ; ".join(ponts), _fmt(reste)))
            else:
                piste = (" Le bilan et le TFT retiennent ici la meme definition de la "
                         "tresorerie : l'ecart vient entierement des flux du TFT, voir "
                         "le detail donne par ETA-12.")
            c.add("ETA-14", "ETA",
                  "TFT : tresorerie de cloture (%s) differente de la tresorerie nette "
                  "du bilan, actif moins passif (%s), ecart de %s.%s"
                  % (_fmt(FIN), _fmt(tres_bilan), _fmt(ecart), piste),
                  BLOQUANT, None, ecart)

    # ── Notes : rattachement du total de chaque note a la balance ───────────
    #
    # Chaque note doit se recouper avec les comptes qui l'alimentent. Un ecart
    # signale soit une saisie manuelle incoherente, soit un compte que la note
    # ne capte pas. Le cas le plus frequent est la note vide alors que les
    # comptes correspondants sont mouvementes.
    NOTES = [
        ("ETA-20", "NOTE 3A", "J30", 21000, 28000, False,
         "Immobilisations brutes"),
        ("ETA-21", "NOTE 3C", "N24", 28000, 29000, True,
         "Amortissements cumules"),
        # La NOTE 3C BIS ne couvre que les depreciations des immobilisations
        # incorporelles et corporelles (291 a 295). Celles des immobilisations
        # financieres (296 titres de participation, 297 autres) relevent de la
        # NOTE 4, d'ou la borne haute a 29600 et le controle ETA-28 plus bas.
        ("ETA-22", "NOTE 3C BIS", "N24", 29100, 29600, True,
         "Depreciations des immobilisations incorporelles et corporelles"),
        ("ETA-27", "NOTE 4", "F18", 26000, 28000, False,
         "Immobilisations financieres brutes"),
        ("ETA-28", "NOTE 4", "F19", 29600, 29800, True,
         "Depreciations des immobilisations financieres"),
        ("ETA-23", "NOTE 6", "E17", 31000, 39000, False,
         "Stocks bruts"),
        ("ETA-25", "NOTE 16A", "K19", 16000, 17000, True,
         "Emprunts et dettes financieres"),
        ("ETA-26", "NOTE 16A", "K25", 17000, 18000, True,
         "Dettes de location-acquisition"),
    ]
    # ETA-16 : la NOTE 21 ventile le chiffre d'affaires sur des sous-plages
    # etroites (70110-70120, 70210-70220, 70510-70520...), la ou le compte de
    # resultat somme des plages larges (70100-70200, 70200-70500, 70500-70700).
    # Un compte place a un niveau intermediaire — 70100000 par exemple — est
    # donc capte par le compte de resultat et pas par la note : l'ecart est
    # invisible et la note est fausse. Les produits accessoires (707) sont
    # exclus : ils se saisissent dans le bloc detaille de la ligne 27.
    n21 = (notes or {}).get("NOTE 21")
    if n21:
        note_ca = _n(n21.get("F14")) + _n(n21.get("F20")) + _n(n21.get("F26"))
        bal_ca = abs(_somme(balN, 70100, 70700))
        if abs(note_ca - bal_ca) > tol:
            c.add("ETA-16", "ETA",
                  "NOTE 21 : le chiffre d'affaires ventile (%s) ne correspond pas aux "
                  "comptes 701 a 706 de la balance (%s), ecart de %s. Un compte de "
                  "vente est place a un niveau que la note ne capte pas : codifiez-le "
                  "sur un sous-compte detaille depuis la page Codification."
                  % (_fmt(note_ca), _fmt(bal_ca), _fmt(note_ca - bal_ca)),
                  MAJEUR, None, note_ca - bal_ca)

    # ETA-17 : meme logique que ETA-16, cote achats. La NOTE 22 ventile les
    # comptes 60 sur des sous-plages etroites ; le compte de resultat somme
    # 601-603 et 604-609 en entier. Un compte pose a un niveau intermediaire
    # (60500000 par exemple) n'est capte par aucune ligne de la note et
    # l'annexe sort fausse sans que rien ne le signale.
    n22 = (notes or {}).get("NOTE 22")
    if n22:
        note_achats = _n(n22.get("F13")) + _n(n22.get("F18")) + _n(n22.get("F33"))
        bal_achats = _somme(balN, 60100, 60300) + _somme(balN, 60400, 60900)
        if abs(note_achats - bal_achats) > tol:
            c.add("ETA-17", "ETA",
                  "NOTE 22 : le total des achats ventiles (%s) ne correspond pas aux "
                  "comptes 601 a 608 de la balance (%s), ecart de %s. Un compte d'achat "
                  "est place a un niveau que la note ne capte pas : codifiez-le sur un "
                  "sous-compte detaille depuis la page Codification."
                  % (_fmt(note_achats), _fmt(bal_achats), _fmt(note_achats - bal_achats)),
                  MAJEUR, None, note_achats - bal_achats)

    # ETA-18 : la colonne "AMORT. ET DEPREC." du bilan est alimentee par une
    # mosaique de sous-plages (28100-28120, 28181-28182, 28182-28190...). Elle
    # laisse des trous : un amortissement pose sur un compte racine (2818,
    # 2918, 2939...) n'est deduit nulle part et l'actif ressort surevalue,
    # sans desequilibre apparent puisque le passif n'est pas concerne. On
    # rapproche donc le total de la colonne de la somme reelle des comptes
    # d'amortissement et de depreciation de la balance.
    # ETA-18 : la colonne "AMORT. ET DEPREC." du bilan est alimentee par une
    # mosaique de sous-plages (28100-28120, 28181-28182, 28182-28190...). Elle
    # laisse des trous : un amortissement pose sur un compte racine (2818,
    # 2918, 2939...) n'est deduit nulle part et l'actif ressort surevalue,
    # sans desequilibre apparent puisque le passif n'est pas concerne.
    #
    # Les comptes 499 (risques provisionnes) et 599 sont exclus du
    # rapprochement : le bilan les porte au PASSIF, lignes "Provisions pour
    # risques a court terme" (M32) et "Dettes circulantes" (M45). Les compter
    # comme deduits de l'actif produisait une anomalie que rien ne pouvait
    # corriger, la balance etant juste.
    amort_bilan = v(bilan, "G39")
    amort_balance = -(_somme(balN, 28000, 30000) + _somme(balN, 39000, 40000)
                      + _somme(balN, 49000, 49900) + _somme(balN, 59000, 59500))
    if (amort_bilan or amort_balance) and abs(amort_bilan - amort_balance) > tol:
        # Nommer les comptes en cause. Les plages reellement captees par la
        # colonne sont relues dans les formules du classeur : la liste reste
        # juste meme si le modele evolue.
        # Seules les lignes 11 a 37 de la colonne G alimentent le total G39.
        # Le bloc G43-G48, plus bas, est un recapitulatif a plages larges :
        # l'inclure masquerait justement les comptes mal places.
        captees = []
        for coord, formule in (sheets_raw or {}).get("BILAN", {}).items():
            if not (coord.startswith("G") and isinstance(formule, str)):
                continue
            try:
                ligne = int(coord[1:])
            except ValueError:
                continue
            if not (11 <= ligne <= 37):
                continue
            bornes = re.findall(r'"(?:>=|<)(\d+)"', formule)
            for i in range(0, len(bornes) - 1, 2):
                captees.append((int(bornes[i]), int(bornes[i + 1])))
        orphelins = []
        for r in (balN or []):
            t = r.get("table", 0)
            if not (28000 <= t < 30000 or 39000 <= t < 40000
                    or 49000 <= t < 49900 or 59000 <= t < 59500):
                continue
            if any(lo <= t < hi for lo, hi in captees):
                continue
            solde = _solde(r)
            if abs(solde) > tol:
                orphelins.append((str(r.get("compte")), -solde))
        orphelins.sort(key=lambda x: -abs(x[1]))
        if orphelins:
            piste = (" Comptes qu'aucune ligne du bilan ne capte, pour %s au total : "
                     "%s. Codifiez-les sur un sous-compte detaille depuis la page "
                     "Codification."
                     % (_fmt(sum(x[1] for x in orphelins)),
                        ", ".join("%s (%s)" % (cpt, _fmt(m)) for cpt, m in orphelins[:8])))
        else:
            piste = (" Tous les comptes d'amortissement et de depreciation sont captes "
                     "par une ligne du bilan : l'ecart ne vient pas d'un compte mal "
                     "place mais d'une ligne du bilan, a examiner note par note.")
        c.add("ETA-18", "ETA",
              "Bilan : les amortissements et depreciations deduits de l'actif (%s) ne "
              "correspondent pas aux comptes 28, 29, 39, 490 a 498 et 590 a 594 de la "
              "balance (%s), ecart de %s.%s"
              % (_fmt(amort_bilan), _fmt(amort_balance),
                 _fmt(amort_bilan - amort_balance), piste),
              BLOQUANT, None, amort_bilan - amort_balance)

    # ETA-29 : rapprochement de l'inventaire des immobilisations (feuille
    # SUPPL4, tableau des amortissements) avec l'actif immobilise net du
    # bilan. Purement informatif : l'inventaire est une piece de travail, et
    # un ecart peut etre legitime (immobilisations entierement amorties encore
    # listees, biens non encore immobilises comptablement, arrondis). Il vaut
    # neanmoins d'etre connu avant le depot, c'est l'un des premiers
    # rapprochements que demande un controle fiscal.
    suppl4 = (manual or {}).get("SUPPL4") or {}
    if suppl4:
        def _colonne_suppl4(lettre):
            prefixe = "D_%s_" % lettre
            return sum(_n(val) for cle, val in suppl4.items()
                       if isinstance(cle, str) and cle.startswith(prefixe))
        acquisition = _colonne_suppl4("G")
        residuelle = acquisition - _colonne_suppl4("H") - _colonne_suppl4("I")
        net_bilan = v(bilan, "H26")
        ecart = residuelle - net_bilan
        if acquisition and net_bilan and abs(ecart) > tol:
            c.add("ETA-29", "ETA",
                  "Inventaire des immobilisations : la valeur residuelle totale de la "
                  "feuille SUPPL4 (%s) differe de l'actif immobilise net du bilan (%s), "
                  "ecart de %s. Information, non bloquante : l'inventaire peut "
                  "legitimement s'ecarter de la comptabilite (biens entierement amortis "
                  "encore inventories, acquisitions non encore immobilisees, arrondis). "
                  "Rapprochez les deux avant le depot, c'est l'un des premiers controles "
                  "demandes en cas de verification."
                  % (_fmt(residuelle), _fmt(net_bilan), _fmt(ecart)),
                  INFO, None, ecart)

    # ETA-19 a ETA-23 et ETA-26 : chaque note de charges est rapprochee de la
    # ligne correspondante du compte de resultat. Les notes ventilent sur des
    # sous-plages etroites ; un compte tenu a un niveau plus agrege echappe a
    # leur grille et l'annexe sort fausse sans desequilibrer quoi que ce soit.
    # Meme principe qu'ETA-16 (NOTE 21) et ETA-17 (NOTE 22).
    NOTES_CHARGES = [
        ("ETA-19", "NOTE 23",  "F16", 61000, 62000, "Transports"),
        ("ETA-20", "NOTE 24",  "F24", 62000, 64000, "Services exterieurs"),
        ("ETA-21", "NOTE 25",  "F14", 64000, 65000, "Impots et taxes"),
        ("ETA-22", "NOTE 26",  "F19", 65000, 66000, "Autres charges"),
        ("ETA-23", "NOTE 27A", "F17", 66000, 67000, "Charges de personnel"),
        ("ETA-26", "NOTE 29",  "F19", 67000, 68000, "Frais financiers"),
    ]
    for code, feuille, coord, lo, hi, libelle in NOTES_CHARGES:
        note = (notes or {}).get(feuille)
        if note is None:
            continue
        montant = _n(note.get(coord))
        attendu = _somme(balN, lo, hi)
        if abs(montant - attendu) <= tol:
            continue
        c.add(code, "ETA",
              "%s : le total de la %s (%s) ne correspond pas aux comptes %d a %d de la "
              "balance (%s), ecart de %s. Un compte est place a un niveau que la note "
              "ne capte pas : codifiez-le sur un sous-compte detaille depuis la page "
              "Codification."
              % (libelle, feuille, _fmt(montant), lo // 100, hi // 100 - 1,
                 _fmt(attendu), _fmt(montant - attendu)),
              MAJEUR, None, montant - attendu)

    for code, feuille, coord, lo, hi, absolu, libelle in NOTES:
        note = (notes or {}).get(feuille)
        if note is None:
            continue
        montant = _n(note.get(coord))
        attendu = _somme(balN, lo, hi)
        if absolu:
            attendu = abs(attendu)
        if abs(montant - attendu) <= tol:
            continue
        if abs(montant) < 0.5 and abs(attendu) >= 0.5:
            c.add(code, "ETA",
                  "%s : la note est vide alors que les comptes correspondants de la "
                  "balance totalisent %s" % (feuille, _fmt(attendu)),
                  MAJEUR, None, attendu)
        else:
            c.add(code, "ETA",
                  "%s (%s) : total de %s contre %s dans la balance"
                  % (feuille, libelle, _fmt(montant), _fmt(attendu)),
                  MAJEUR, None, montant - attendu)

    # NOTE 7 : le total brut inclut les clients crediteurs, qu'il faut retrancher
    n7 = (notes or {}).get("NOTE 7")
    if n7 is not None:
        brut = _n(n7.get("E17")) - _n(n7.get("E23"))
        attendu = _somme(balN, 41000, 42000)
        if abs(brut) >= 0.5 or abs(attendu) >= 0.5:
            if abs(brut - attendu) > tol:
                c.add("ETA-24", "ETA",
                      "NOTE 7 : le total des clients de la note (%s) ne correspond pas aux "
                      "comptes 410 a 419 de la balance (%s), ecart de %s. La note ventile "
                      "sur des sous-comptes (4111, 4191...) ; un compte tenu a un niveau "
                      "plus agrege, 419 par exemple, n'est capte par aucune de ses lignes. "
                      "Codifiez-le sur un sous-compte detaille depuis la page Codification."
                      % (_fmt(brut), _fmt(attendu), _fmt(brut - attendu)),
                      MAJEUR, None, brut - attendu)


# ---------------------------------------------------------------------------
# CPL  completude avant depot
# ---------------------------------------------------------------------------
def _controle_listes_imposees(c, textes):
    """CPL-11 : valeurs hors referentiel sur les colonnes que e-impots impose.

    La plateforme refuse la liasse entiere avec "La valeur ne fait pas partie
    de celles autorisees". Mieux vaut le savoir ici que sur le portail : une
    nationalite saisie "IVOIRIENNE" doit etre le pays, "Cote d'Ivoire"."""
    try:
        import xml_engine as xe
        import app as _app
    except Exception:
        return
    listes = getattr(_app, "LISTES_NOTE13", None) or {}
    if not listes or not textes:
        return
    index = {cle: {xe._cle_comparaison(v) for v in (vals or ())}
             for cle, vals in listes.items()}
    libelles = {"F": "Nationalite", "G": "Autres nationalites",
                "H": "Pays de residence", "I": "Nature des actions ou parts"}
    fautifs = []
    for (feuille, colonne), cle in sorted(xe.LISTES_IMPOSEES.items()):
        valides = index.get(cle)
        source = (textes or {}).get(feuille) or {}
        if not valides:
            continue
        for champ, valeur in sorted(source.items()):
            m = re.match(r"^assoc_([A-Z])_(\d+)$", str(champ), re.I)
            if not m or m.group(1).upper() != colonne:
                continue
            txt = str(valeur or "").strip()
            if txt and xe._cle_comparaison(txt) not in valides:
                fautifs.append("%s ligne %d : \"%s\""
                               % (libelles.get(colonne, colonne), int(m.group(2)) + 1, txt))
    if fautifs and _pays(c.p)["teledeclaration"] == "xml_edi_ci":
        c.add("CPL-11", "CPL",
              "NOTE 13 : %d valeur(s) hors du referentiel DGI — %s. e-impots "
              "rejette la liasse entiere avec le message \"La valeur ne fait pas "
              "partie de celles autorisees\". Ces colonnes attendent un nom de "
              "pays du referentiel officiel : choisissez-le dans la liste "
              "deroulante de la NOTE 13."
              % (len(fautifs), " ; ".join(fautifs[:6])),
              BLOQUANT, None, None)


def controles_cpl(c, client, exo, manual, balN, textes=None):
    pays = _pays(c.p)
    edi = pays["teledeclaration"] == "xml_edi_ci"
    # Les referentiels de valeurs imposees (listes deroulantes) et le controle
    # du referentiel pays de la NOTE 13 sont ceux du portail e-impots ivoirien.
    # Hors Cote d'Ivoire, ils bloqueraient un depot qui n'existe pas.
    if edi:
        _controle_listes_imposees(c, textes)
    if not (client and str(client["ncc"] or "").strip()):
        if edi:
            c.add("CPL-01", "CPL",
                  "%s du client non renseigne : le fichier XML sera rejete par la DGI"
                  % pays["identifiant"], BLOQUANT)
        else:
            c.add("CPL-01", "CPL",
                  "%s du client non renseigne (%s, %s)"
                  % (pays["identifiant"], pays["identifiant_long"], pays["nom"]),
                  MAJEUR)
    if not edi:
        c.add("CPL-12", "CPL",
              "Dossier rattache a %s : aucun format de teledeclaration n'est "
              "disponible pour cet Etat. La liasse Excel et le rapport de revision "
              "sont produits normalement ; les etats propres a la Cote d'Ivoire "
              "(NOTE 37 taux d'impot BIC, feuilles SUPPL et DGI-INS, fichier XML "
              "e-impots) ne sont pas a servir." % pays["nom"], INFO)
    d1 = exo["date_debut"] if exo else None
    d2 = exo["date_fin"] if exo else None
    if not (d1 and d2):
        c.add("CPL-02", "CPL",
              "Dates de debut et de fin d'exercice non renseignees", BLOQUANT)
    else:
        try:
            from datetime import datetime
            a = datetime.strptime(str(d1)[:10], "%Y-%m-%d")
            b = datetime.strptime(str(d2)[:10], "%Y-%m-%d")
            mois = (b.year - a.year) * 12 + (b.month - a.month) + 1
            if mois != 12:
                c.add("CPL-02", "CPL",
                      "Duree de l'exercice de %d mois : a justifier s'il ne s'agit pas "
                      "du premier exercice" % mois, JUSTIFIER)
        except Exception:
            pass
    if not balN:
        c.add("CPL-10", "CPL", "Aucune balance importee pour l'exercice N", BLOQUANT)

    # Les fiches R1/R2/R3 sont saisies en texte libre et rangees dans
    # note_texte, pas dans note3_manuel : c'est "textes" qu'il faut lire ici.
    # Interroger "manual" faisait echouer ces trois controles en permanence,
    # meme sur un dossier entierement renseigne.
    t = textes or {}
    r1 = t.get("FICHE R1") or {}
    manquants = [lbl for cle, lbl in (("signataire_nom", "nom du signataire"),
                                      ("signataire_date", "date de signature"))
                 if not str(r1.get(cle, "") or "").strip()]
    if manquants:
        c.add("CPL-03", "CPL",
              "Fiche R1 incomplete : %s a renseigner." % " et ".join(manquants),
              MAJEUR)

    r2 = t.get("FICHE R2") or {}
    indices = sorted({int(k.split("_")[1]) for k in r2
                      if k.startswith("activite_") and k.split("_")[1].isdigit()})
    lignes = [("activite_%d" % i) for i in indices] + ["activite_divers"]
    avec_designation = [p for p in lignes
                        if str(r2.get(p + "_designation", "") or "").strip()]
    sans_code = [p for p in avec_designation
                 if not str(r2.get(p + "_code", "") or "").strip()]
    if not avec_designation:
        c.add("CPL-04", "CPL",
              "Fiche R2 : aucune activite renseignee. La designation et le code "
              "CIAP d'au moins une activite sont obligatoires.", MAJEUR)
    elif sans_code:
        c.add("CPL-04", "CPL",
              "Fiche R2 : %d activite%s sans code CIAP (%s)."
              % (len(sans_code), "s" if len(sans_code) > 1 else "",
                 ", ".join(str(r2.get(p + "_designation", ""))[:28] for p in sans_code[:4])),
              MAJEUR)

    r3 = t.get("FICHE R3") or {}
    dirigeants = [k for k in r3
                  if k.startswith("dirigeant_") and k.endswith("_nom")
                  and str(r3.get(k, "") or "").strip()]
    if not dirigeants:
        c.add("CPL-05", "CPL", "Fiche R3 : aucun dirigeant renseigne", MAJEUR)


# ---------------------------------------------------------------------------
# point d'entree
# ---------------------------------------------------------------------------

# Rapprochements de la feuille "Controle Mouvement" du classeur : une
# dotation doit se retrouver au credit du compte d'amortissement ou de
# depreciation correspondant, une reprise au debit. Un ecart signale une
# ecriture passee d'un seul cote — cause frequente d'un bilan qui ne se
# recoupe plus avec ses notes, et piste la plus directe quand ETA-18 reste
# inexplique.
#   (code, libelle, [(sens, champ, lo, hi, nom)...])
CONTROLES_MOUVEMENT = (
    ("ETA-30", "Dotations aux provisions pour risques et charges",
     [(+1, "mvt_debit", 69100, 69500, "691 dotations"),
      (+1, "mvt_debit", 69200, 69300, "697 dotations HAO"),
      (+1, "mvt_debit", 85300, 85400, "853 dotations HAO"),
      (-1, "mvt_credit", 29000, 30000, "29 provisions"),
      (-1, "mvt_credit", 19000, 20000, "19 provisions financieres")]),
    ("ETA-31", "Reprises de provisions pour risques et charges",
     [(+1, "mvt_debit", 29000, 30000, "29 provisions"),
      (+1, "mvt_debit", 19000, 20000, "19 provisions financieres"),
      (-1, "mvt_credit", 79100, 79200, "791 reprises"),
      (-1, "mvt_credit", 79700, 79800, "797 reprises HAO"),
      (-1, "mvt_credit", 86300, 86400, "863 reprises HAO")]),
    ("ETA-32", "Dotations aux depreciations d'actif circulant",
     [(+1, "mvt_debit", 65900, 66000, "659 charges"),
      (+1, "mvt_debit", 83900, 84000, "839 charges HAO"),
      (-1, "mvt_credit", 39000, 40000, "39 depreciations de stocks"),
      (-1, "mvt_credit", 49000, 50000, "49 depreciations de tiers")]),
    ("ETA-33", "Reprises de depreciations d'actif circulant",
     [(+1, "mvt_debit", 39000, 40000, "39 depreciations de stocks"),
      (+1, "mvt_debit", 49000, 50000, "49 depreciations de tiers"),
      (-1, "mvt_credit", 75900, 76000, "759 reprises"),
      (-1, "mvt_credit", 84900, 85000, "849 reprises HAO")]),
    ("ETA-34", "Dotations et reprises sur comptes de tresorerie",
     [(+1, "mvt_debit", 67900, 68000, "679 charges"),
      (-1, "mvt_credit", 59000, 60000, "59 depreciations"),
      (+1, "mvt_debit", 59000, 60000, "59 depreciations"),
      (-1, "mvt_credit", 77900, 78000, "779 reprises")]),
    ("ETA-35", "Dotations aux amortissements",
     [(+1, "mvt_debit", 68000, 69000, "68 dotations"),
      (-1, "mvt_credit", 28000, 29000, "28 amortissements")]),
)


def controles_mouvement(c, balN):
    """Rapproche les charges et reprises de leurs comptes de contrepartie."""
    tol = max(1.0, c.p["seuil_absolu"] / 1000.0)
    for code, libelle, postes in CONTROLES_MOUVEMENT:
        total, detail = 0.0, []
        for signe, champ, lo, hi, nom in postes:
            montant = _somme(balN, lo, hi, champ=champ)
            total += signe * montant
            if abs(montant) > tol:
                detail.append("%s %s" % (nom, _fmt(montant)))
        if abs(total) > tol and detail:
            c.add(code, "ETA",
                  "%s : l'ecriture ne se boucle pas, ecart de %s sur les mouvements de "
                  "l'exercice (%s). Une dotation doit avoir sa contrepartie au credit du "
                  "compte d'amortissement ou de depreciation, une reprise au debit. "
                  "Verifiez le journal des operations d'inventaire."
                  % (libelle, _fmt(total), " ; ".join(detail)),
                  JUSTIFIER, None, total)


def run_controls(balN, balN1, bilan=None, resultat=None, tft=None, manual=None,
                 client=None, exo=None, sheets_raw=None, params=None, overrides=None,
                 mappings=None, notes=None, condenser=True, textes=None,
                 tftn=None, pays=None):
    """Execute l'ensemble des familles et retourne la liste des anomalies.

    condenser=False renvoie le detail integral, sans regroupement : c'est ce que
    l'export CSV utilise, pour que le collaborateur dispose de la liste complete
    compte par compte meme quand la page en resume une partie."""
    p = dict(DEFAUTS)
    p.update(params or {})
    if pays is not None:
        p["pays"] = pays
    c = _Collecteur(p)
    # Memoire des parametres explicitement surcharges pour ce dossier : un taux
    # de TVA saisi a la main doit primer sur le silence du referentiel pays.
    # Les autres cles de params viennent des defauts ou du referentiel : elles
    # n'engagent pas le collaborateur.
    c.p_explicites = set(p.get("_surcharges") or ())

    if SENS_PLAN_ERREUR:
        c.add("MAP-11", "MAP",
              "Referentiel des sens comptables introuvable : %s. "
              "Les controles de sens (famille SEN) et la detection des comptes "
              "hors plan (INT-06) sont desactives. Verifiez que revision_sens.json "
              "accompagne bien l'application." % SENS_PLAN_ERREUR, BLOQUANT)

    try:
        controles_int(c, balN, balN1, overrides, mappings)
    except Exception as e:
        c.add("INT-ERR", "INT", "Erreur interne du controle : %s" % e, INFO)
    for fn, args, fam in (
        (controles_sen, (balN, overrides, mappings), "SEN"),
        (controles_att, (balN,), "ATT"),
        (controles_fis, (balN, resultat), "FIS"),
        (controles_soc, (balN,), "SOC"),
        (controles_imm, (balN, balN1, manual), "IMM"),
        (controles_stk, (balN, balN1), "STK"),
        (controles_var, (balN, balN1, bilan), "VAR"),
        (controles_eta, (bilan, resultat, tft, balN, balN1, notes, manual, tftn,
                         sheets_raw), "ETA"),
        (controles_mouvement, (balN,), "ETA"),
        (controles_inventaire, (manual, textes, balN, notes, sheets_raw), "IMM"),
        (controles_cpl, (client, exo, manual, balN, textes), "CPL"),
    ):
        try:
            fn(c, *args)
        except Exception as e:
            c.add("%s-ERR" % fam, fam, "Erreur interne du controle : %s" % e, INFO)
    if sheets_raw:
        try:
            controles_map(c, sheets_raw, balN, balN1)
        except Exception as e:
            c.add("MAP-ERR", "MAP", "Erreur interne du controle : %s" % e, INFO)

    items = _condenser(c.items) if condenser else list(c.items)
    items.sort(key=lambda a: (SEVERITE_ORDRE.get(a["severite"], 9),
                              a["famille"], a["code"], a["compte"] or ""))
    return items


def _condenser(items):
    """Anti-bruit : au-dela d'un plafond, ne garder que les plus gros montants
    et resumer le reste en une ligne. Un module qui remonte 400 anomalies ne
    sera pas utilise ; ce filtre est ce qui rend la page exploitable."""
    groupes = {}
    for a in items:
        groupes.setdefault(a["code"], []).append(a)
    out = []
    for code, lot in groupes.items():
        # Un plafond bas ne doit jamais supprimer TOUT le detail : on montre
        # toujours au moins CONDENSATION_MINI occurrences, les plus grosses,
        # avant de resumer le reste. Sans ce plancher, un code plafonne a zero
        # n'affichait qu'une ligne de synthese sans aucun compte.
        plafond = max(PLAFOND.get(code, PLAFOND_DEFAUT), CONDENSATION_MINI)
        if len(lot) <= plafond:
            out.extend(lot)
            continue
        lot.sort(key=lambda a: -abs(_n(a.get("montant"))))
        garde = lot[:plafond]
        reste = lot[plafond:]
        out.extend(garde)
        total = sum(_n(a.get("montant")) for a in reste)
        modele = lot[0]
        out.append({
            "code": code,
            "famille": modele["famille"],
            "libelle": "%d autre%s compte%s concerne%s par ce controle%s "
                       "- utilisez l'export CSV pour la liste complete"
                       % (len(reste),
                          "s" if len(reste) > 1 else "",
                          "s" if len(reste) > 1 else "",
                          "s" if len(reste) > 1 else "",
                          " (total %s)" % _fmt(total) if total else ""),
            "severite": INFO,
            "compte": None,
            "montant": round(total, 2) if total else None,
            "agrege": len(reste),
        })
    return out


def synthese(anomalies):
    """Compteurs par severite, pour l'entete de la page et le tableau de bord."""
    out = {BLOQUANT: 0, MAJEUR: 0, JUSTIFIER: 0, INFO: 0}
    for a in anomalies:
        out[a["severite"]] = out.get(a["severite"], 0) + 1
    out["total"] = len(anomalies)
    return out
