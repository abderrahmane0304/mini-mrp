"""Comparaison des résultats aux valeurs de contrôle de l'annexe (cas ÉCOCYCLE).

Module sans interface graphique : il lit un `ResultatMRP` et renvoie, pour
chaque contrôle de l'annexe du cahier des charges, la valeur attendue, la
valeur calculée et le verdict. Utilisé par l'écran « Contrôle annexe ».
"""

from __future__ import annotations

from typing import Callable, Dict, List

from .models import ResultatMRP

ARTICLES_ECOCYCLE = {"KIT-V", "ROUE", "CAD-U", "BAT", "RAYON", "MOT"}


def _fmt(valeur: object) -> str:
    """Formate un nombre avec un espace comme séparateur de milliers."""
    if isinstance(valeur, float) and valeur.is_integer():
        valeur = int(valeur)
    if isinstance(valeur, int):
        return f"{valeur:,}".replace(",", " ")
    return str(valeur)


def est_jeu_ecocycle(resultat: ResultatMRP) -> bool:
    """Vrai si le jeu chargé contient les articles du cas ÉCOCYCLE."""
    return ARTICLES_ECOCYCLE.issubset(resultat.tableaux.keys())


def valeurs_controle_ecocycle(resultat: ResultatMRP) -> List[Dict[str, object]]:
    """Calcule les 9 lignes de contrôle de l'annexe (attendu / calculé / conforme)."""
    t = resultat.tableaux

    def bat_s1() -> str:
        semaine = 1 + t["BAT"].article.delai_semaines
        return f"{_fmt(t['BAT'].lancements_planifies[0])} (S{semaine} : {_fmt(t['BAT'].receptions_planifiees[semaine - 1])})"

    def alerte_mot() -> str:
        al = [
            a for a in resultat.alertes
            if a.article == "MOT" and a.type_alerte == "ALLOCATION"
        ]
        return ", ".join(f"S{a.semaine} ({_fmt(a.valeur)} > {_fmt(a.seuil)})" for a in al) or "aucune"

    controles: List[tuple[str, str, Callable[[], str]]] = [
        ("Code de plus bas niveau de KIT-V", "2", lambda: _fmt(resultat.niveaux["KIT-V"])),
        ("Besoin brut ROUE en S1", "520", lambda: _fmt(t["ROUE"].besoins_bruts[0])),
        ("Retard ROUE", "50", lambda: _fmt(t["ROUE"].retard)),
        ("Besoin brut KIT-V en S1", "750", lambda: _fmt(t["KIT-V"].besoins_bruts[0])),
        (
            "Lancements CAD-U S1 à S4 (POQ 2)",
            "350 ; 0 ; 600 ; 0",
            lambda: " ; ".join(_fmt(v) for v in t["CAD-U"].lancements_planifies[:4]),
        ),
        ("Lancement BAT en S1 (réception en S4)", "850 (S4 : 850)", bat_s1),
        ("Besoin brut RAYON en S1", "23 400", lambda: _fmt(t["RAYON"].besoins_bruts[0])),
        ("Alerte d'allocation MOT", "S7 (420 > 400)", alerte_mot),
        (
            f"Nombre d'ordres suggérés sur {resultat.horizon} semaines",
            "68",
            lambda: _fmt(len(resultat.ordres_suggeres)),
        ),
    ]

    lignes: List[Dict[str, object]] = []
    for libelle, attendu, calcul in controles:
        try:
            calcule = calcul()
        except (KeyError, IndexError) as exc:  # jeu incomplet : pas de plantage
            calcule = f"indisponible ({exc})"
        lignes.append(
            {
                "controle": libelle,
                "attendu": attendu,
                "calcule": calcule,
                "conforme": calcule == attendu,
            }
        )
    return lignes
