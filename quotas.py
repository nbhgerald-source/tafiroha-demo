"""Plafond de dossiers clients selon la formule souscrite.

Regle de comptage retenue : un dossier ne consomme une place qu'a partir du
moment ou il porte au moins un exercice. Un dossier cree puis laisse vide ne
compte pas — un essai ne doit pas etre facture. Le blocage intervient donc a
la creation d'un exercice, pas a la creation du dossier : c'est la que la
place est reellement prise.

Les formules a periodicite annuelle ("20 dossiers par an") se recomptent par
annee d'exercice : vingt liasses 2025 et vingt liasses 2026 sont deux choses
distinctes, c'est ainsi qu'un cabinet raisonne.
"""
import json
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

try:
    with open(os.path.join(BASE_DIR, "formules.json"), encoding="utf-8") as _fh:
        _REF = json.load(_fh)
except Exception:
    _REF = {"defaut": "cabinet_illimite", "formules": {}}

FORMULES = _REF.get("formules", {})
FORMULE_DEFAUT = _REF.get("defaut", "cabinet_illimite")


def formule(code):
    return FORMULES.get(code or "") or FORMULES.get(FORMULE_DEFAUT) or {}


def dossiers_consommes(conn, annee=None, gestionnaire_id=None, colonne_proprietaire=None):
    """Nombre de dossiers occupant une place, et leurs identifiants.

    annee=None compte sur toute la duree de vie ; sinon seuls les dossiers
    portant un exercice de cette annee sont comptes.
    """
    sql = ("SELECT DISTINCT e.client_id FROM exercices e "
           "JOIN clients c ON c.id = e.client_id WHERE 1=1")
    params = []
    if annee is not None:
        sql += " AND e.annee = ?"
        params.append(int(annee))
    if gestionnaire_id is not None and colonne_proprietaire:
        sql += " AND c.%s = ?" % colonne_proprietaire
        params.append(gestionnaire_id)
    ids = {r[0] for r in conn.execute(sql, params).fetchall()}
    return len(ids), ids


def etat_quota(conn, plafond, periodicite="annuelle", annee=None,
               gestionnaire_id=None, colonne_proprietaire=None):
    """Etat du quota : (utilises, plafond, annee_reference, dossiers)."""
    ref = annee if periodicite == "annuelle" else None
    utilises, ids = dossiers_consommes(conn, ref, gestionnaire_id, colonne_proprietaire)
    return utilises, plafond, ref, ids


def place_disponible(conn, client_id, plafond, periodicite="annuelle", annee=None,
                     gestionnaire_id=None, colonne_proprietaire=None):
    """Ce dossier peut-il recevoir un exercice sans depasser le plafond ?

    Un dossier qui occupe deja une place pour la periode consideree n'en prend
    pas une seconde : ajouter un deuxieme exercice 2025 a un client deja
    traite ne coute rien.
    """
    if plafond is None:
        return True, 0, None
    utilises, _p, _ref, ids = etat_quota(conn, plafond, periodicite, annee,
                                         gestionnaire_id, colonne_proprietaire)
    if client_id in ids:
        return True, utilises, plafond
    return (utilises < int(plafond)), utilises, plafond


def message_plafond(nom_formule, plafond, periodicite, annee, suivante_nom,
                    suivante_prix, suivante_argument, recours=None,
                    avec_formule=True):
    """Message affiché quand le plafond est atteint.

    Il doit dire trois choses et pas une de plus : où en est l'utilisateur,
    ce qui reste possible, et par quoi continuer. Un refus qui n'indique pas
    la sortie est une impasse."""
    periode = (" pour l'exercice %s" % annee) if (periodicite == "annuelle" and annee) else ""
    tete = ("Formule %s" % nom_formule) if avec_formule else "Plafond alloué par le cabinet"
    texte = ("%s : %s dossier%s%s, plafond atteint. "
             % (tete, plafond, "s" if int(plafond) > 1 else "", periode))
    texte += ("Les dossiers déjà ouverts restent pleinement utilisables ; seule "
              "l'ouverture d'un exercice sur un nouveau dossier est suspendue. ")
    if suivante_nom and avec_formule:
        texte += ("Pour aller plus loin, la formule %s (%s) donne : %s."
                  % (suivante_nom, suivante_prix or "nous consulter",
                     suivante_argument or "un nombre de dossiers supérieur"))
    if recours:
        texte += " " + recours
    return texte
