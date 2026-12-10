"""Moteur de calcul mini-MRP (F2 à F7) et analyses complémentaires (B1, B2, B3, B6).

Ce module est strictement indépendant de toute interface graphique : il prend
un objet `DonneesMRP` validé et produit un objet `ResultatMRP` déterministe.
"""

from __future__ import annotations

import copy
import math
from typing import Dict, List, Optional, Tuple

from .models import (
    Alerte,
    Article,
    DonneesMRP,
    LienNomenclature,
    Nombre,
    OrdreSuggere,
    ResultatMRP,
    TableauArticleMRP,
)


def _normaliser_nombre(valeur: float) -> Nombre:
    """Retourne un int si la valeur est mathématiquement entière, sinon un float arrondi."""
    if isinstance(valeur, int):
        return valeur
    if abs(valeur - round(valeur)) < 1e-9:
        return int(round(valeur))
    return round(valeur, 4)


def calculer_niveaux_llc(donnees: DonneesMRP) -> Dict[str, int]:
    """Calcule le code de plus bas niveau (LLC) de chaque article (F2).

    Le niveau d'un article correspond à la longueur du plus long chemin
    depuis une racine de la nomenclature (les racines sont au niveau 0).
    """
    parents_par_composant: Dict[str, List[str]] = {
        code: [] for code in donnees.articles
    }
    for lien in donnees.nomenclature:
        parents_par_composant[lien.composant].append(lien.parent)

    niveaux: Dict[str, int] = {}

    def _niveau(code: str) -> int:
        if code in niveaux:
            return niveaux[code]
        parents = parents_par_composant[code]
        if not parents:
            niveaux[code] = 0
        else:
            niveaux[code] = 1 + max(_niveau(p) for p in parents)
        return niveaux[code]

    for code in donnees.articles:
        _niveau(code)

    return niveaux


def _calculer_lot(
    regle: str,
    param: Nombre,
    besoin_net: Nombre,
    semaine_idx: int,
    horizon: int,
    besoins_bruts: List[Nombre],
    receptions_programmees: List[Nombre],
) -> Nombre:
    """Applique la règle de lotissement normative (F4) lorsque besoin_net > 0."""
    if besoin_net <= 0:
        return 0

    if regle == "LFL":
        return _normaliser_nombre(besoin_net)

    if regle == "MIN":
        return _normaliser_nombre(max(besoin_net, param))

    if regle == "MULT":
        multiples = math.ceil((besoin_net / param) - 1e-12)
        return _normaliser_nombre(multiples * param)

    if regle == "POQ":
        p = int(param)
        fin_idx = min(horizon - 1, semaine_idx + p - 1)
        besoins_futurs = sum(
            besoins_bruts[k] for k in range(semaine_idx + 1, fin_idx + 1)
        )
        receptions_futures = sum(
            receptions_programmees[k] for k in range(semaine_idx + 1, fin_idx + 1)
        )
        couverture = besoin_net + besoins_futurs - receptions_futures
        return _normaliser_nombre(max(besoin_net, couverture))

    raise ValueError(f"Règle de lot non supportée : {regle}")


def executer_mrp(donnees: DonneesMRP) -> ResultatMRP:
    """Exécute le calcul MRP complet selon la spécification normative (F2 à F7)."""
    horizon = donnees.horizon
    niveaux = calculer_niveaux_llc(donnees)
    ordre_calcul = sorted(donnees.articles.keys(), key=lambda c: (niveaux[c], c))

    # Regrouper les liens parents par composant pour le calcul des besoins bruts
    parents_de: Dict[str, List[LienNomenclature]] = {
        code: [] for code in donnees.articles
    }
    for lien in donnees.nomenclature:
        parents_de[lien.composant].append(lien)

    tableaux: Dict[str, TableauArticleMRP] = {}
    ordres_suggeres: List[OrdreSuggere] = []
    ordres_produits_finis: List[OrdreSuggere] = []
    alertes: List[Alerte] = []

    # Avertissement non bloquant : un article au PDP qui est aussi composant d'un
    # autre article. Conformément à la section 4 du cahier des charges, il est
    # traité comme un produit fini (ordres = PDP - réceptions) et la demande
    # dépendante issue de ses parents n'est pas ajoutée.
    avertissements: List[str] = []
    for code in sorted(donnees.pdp):
        if parents_de.get(code):
            parents = ", ".join(sorted({l.parent for l in parents_de[code]}))
            avertissements.append(
                f"{code} est au PDP et aussi composant de {parents} : traité comme "
                f"produit fini (besoins dépendants de {parents} non ajoutés)."
            )

    for code in ordre_calcul:
        article = donnees.articles[code]
        est_au_pdp = code in donnees.pdp

        rec_prog: List[Nombre] = [
            _normaliser_nombre(donnees.receptions.get(code, {}).get(s, 0))
            for s in range(1, horizon + 1)
        ]
        besoins_bruts: List[Nombre] = [0] * horizon
        stock_avant_ordre: List[Nombre] = [0] * horizon
        stock_projete: List[Nombre] = [0] * horizon
        besoins_nets: List[Nombre] = [0] * horizon
        rec_plan: List[Nombre] = [0] * horizon
        lancements: List[Nombre] = [0] * horizon
        retard: Nombre = 0

        if est_au_pdp:
            # Branche PDP : ordres planifiés = MAX(0 ; PDP(s) - réceptions programmées(s))
            stock = article.stock_initial
            for idx in range(horizon):
                s = idx + 1
                demande_pdp = donnees.pdp[code].get(s, 0)
                besoins_bruts[idx] = _normaliser_nombre(demande_pdp)
                avant = stock + rec_prog[idx] - demande_pdp
                ordre = max(0, demande_pdp - rec_prog[idx])
                stock = avant + ordre

                stock_avant_ordre[idx] = _normaliser_nombre(avant)
                besoins_nets[idx] = 0  # Pas de calcul de besoin net standard au PDP
                rec_plan[idx] = _normaliser_nombre(ordre)
                stock_projete[idx] = _normaliser_nombre(stock)
        else:
            # Explosion des besoins bruts depuis les lancements planifiés des parents
            for idx in range(horizon):
                somme_parent = sum(
                    tableaux[lien.parent].lancements_planifies[idx] * lien.quantite
                    for lien in parents_de[code]
                )
                besoins_bruts[idx] = _normaliser_nombre(somme_parent)

            # Calcul semaine par semaine : stock avant ordre, besoin net, lotissement
            stock = article.stock_initial
            for idx in range(horizon):
                avant = stock + rec_prog[idx] - besoins_bruts[idx]
                net = max(0, article.stock_securite - avant)
                ordre = _calculer_lot(
                    regle=article.regle_lot,
                    param=article.param_lot,
                    besoin_net=net,
                    semaine_idx=idx,
                    horizon=horizon,
                    besoins_bruts=besoins_bruts,
                    receptions_programmees=rec_prog,
                )
                stock = avant + ordre

                stock_avant_ordre[idx] = _normaliser_nombre(avant)
                besoins_nets[idx] = _normaliser_nombre(net)
                rec_plan[idx] = _normaliser_nombre(ordre)
                stock_projete[idx] = _normaliser_nombre(stock)

        # F5 : Décalage des délais et cumul des retards
        for idx in range(horizon):
            q_plan = rec_plan[idx]
            if q_plan <= 0:
                continue
            s_besoin = idx + 1
            s_lancement = s_besoin - article.delai_semaines
            if s_lancement < 1:
                retard = _normaliser_nombre(retard + q_plan)
            elif s_lancement <= horizon:
                lancements[s_lancement - 1] = _normaliser_nombre(
                    lancements[s_lancement - 1] + q_plan
                )

            # F6 : Ordres suggérés. Les ordres des composants forment la liste
            # officielle (68 sur ÉCOCYCLE) ; les OF des produits finis (PDP) sont
            # conservés dans une liste séparée pour l'affichage.
            if s_lancement < 1:
                statut = "EN RETARD"
            elif s_lancement == 1:
                statut = "À LANCER"
            else:
                statut = "PLANIFIÉ"

            type_ordre = "OF" if article.type in ("PF", "FAB") else "OA"
            ordre = OrdreSuggere(
                article=code,
                designation=article.designation,
                type_ordre=type_ordre,
                quantite=q_plan,
                semaine_lancement=s_lancement,
                semaine_besoin=s_besoin,
                statut=statut,
            )
            if est_au_pdp:
                ordres_produits_finis.append(ordre)
            else:
                ordres_suggeres.append(ordre)

        # F7 : Détection des alertes
        if retard > 0:
            alertes.append(
                Alerte(
                    article=code,
                    type_alerte="RETARD",
                    semaine=None,
                    severite="CRITIQUE",
                    message=(
                        f"{code} : lancement en retard cumulé de {retard} unité(s) "
                        f"(délai {article.delai_semaines} sem.)."
                    ),
                    valeur=retard,
                    seuil=0,
                )
            )

        if article.allocation_max_semaine > 0:
            for idx in range(horizon):
                if rec_plan[idx] > article.allocation_max_semaine:
                    s = idx + 1
                    alertes.append(
                        Alerte(
                            article=code,
                            type_alerte="ALLOCATION",
                            semaine=s,
                            severite="CRITIQUE",
                            message=(
                                f"{code} en S{s} : réception planifiée ({rec_plan[idx]}) "
                                f"> allocation max ({article.allocation_max_semaine})."
                            ),
                            valeur=rec_plan[idx],
                            seuil=article.allocation_max_semaine,
                        )
                    )

        for idx in range(horizon):
            if stock_projete[idx] < article.stock_securite:
                s = idx + 1
                alertes.append(
                    Alerte(
                        article=code,
                        type_alerte="STOCK_SECURITE",
                        semaine=s,
                        severite="AVERTISSEMENT",
                        message=(
                            f"{code} en S{s} : stock projeté ({stock_projete[idx]}) "
                            f"< stock de sécurité ({article.stock_securite})."
                        ),
                        valeur=stock_projete[idx],
                        seuil=article.stock_securite,
                    )
                )

        tableaux[code] = TableauArticleMRP(
            article=article,
            niveau=niveaux[code],
            horizon=horizon,
            est_au_pdp=est_au_pdp,
            besoins_bruts=besoins_bruts,
            receptions_programmees=rec_prog,
            stock_avant_ordre=stock_avant_ordre,
            stock_projete=stock_projete,
            besoins_nets=besoins_nets,
            receptions_planifiees=rec_plan,
            lancements_planifies=lancements,
            retard=retard,
        )

    ordres_suggeres.sort(
        key=lambda o: (o.semaine_lancement, o.semaine_besoin, o.article)
    )
    ordres_produits_finis.sort(
        key=lambda o: (o.semaine_lancement, o.semaine_besoin, o.article)
    )

    return ResultatMRP(
        horizon=horizon,
        niveaux=niveaux,
        ordre_calcul=ordre_calcul,
        tableaux=tableaux,
        ordres_suggeres=ordres_suggeres,
        alertes=alertes,
        donnees=donnees,
        ordres_produits_finis=ordres_produits_finis,
        avertissements=avertissements,
    )


# ---------------------------------------------------------------------------
# Fonctions analytiques complémentaires (B1, B2, B3, B6)
# ---------------------------------------------------------------------------


def calculer_pegging(resultat: ResultatMRP, code_composant: str) -> List[Dict[str, object]]:
    """Trace l'origine des besoins bruts d'un composant par parent et semaine (B1)."""
    if resultat.donnees is None or code_composant not in resultat.tableaux:
        return []

    lignes: List[Dict[str, object]] = []
    liens_parents = [
        lien
        for lien in resultat.donnees.nomenclature
        if lien.composant == code_composant
    ]

    for lien in liens_parents:
        tab_parent = resultat.tableaux[lien.parent]
        for idx in range(resultat.horizon):
            lanc_parent = tab_parent.lancements_planifies[idx]
            if lanc_parent > 0:
                lignes.append(
                    {
                        "composant": code_composant,
                        "semaine": idx + 1,
                        "parent": lien.parent,
                        "lancement_parent": lanc_parent,
                        "coefficient": lien.quantite,
                        "besoin_genere": _normaliser_nombre(lanc_parent * lien.quantite),
                    }
                )

    lignes.sort(key=lambda r: (int(r["semaine"]), str(r["parent"])))  # type: ignore[arg-type]
    return lignes


def simuler_variante(
    donnees: DonneesMRP,
    code_article: str,
    delai_semaines: Optional[int] = None,
    regle_lot: Optional[str] = None,
    param_lot: Optional[Nombre] = None,
    stock_securite: Optional[Nombre] = None,
) -> ResultatMRP:
    """Exécute une simulation paramétrique sur un clone des données (B2)."""
    if code_article not in donnees.articles:
        raise KeyError(f"Article inconnu : {code_article}")

    clone = copy.deepcopy(donnees)
    art = clone.articles[code_article]
    clone.articles[code_article] = Article(
        code=art.code,
        designation=art.designation,
        type=art.type,
        delai_semaines=art.delai_semaines if delai_semaines is None else delai_semaines,
        stock_initial=art.stock_initial,
        stock_securite=art.stock_securite if stock_securite is None else stock_securite,
        regle_lot=art.regle_lot if regle_lot is None else regle_lot,
        param_lot=art.param_lot if param_lot is None else param_lot,
        cout_unitaire=art.cout_unitaire,
        cout_commande=art.cout_commande,
        allocation_max_semaine=art.allocation_max_semaine,
    )
    return executer_mrp(clone)


def calculer_couts_et_wilson(
    resultat: ResultatMRP,
    taux_possession_annuel: float = 0.20,
) -> List[Dict[str, object]]:
    """Calcule les coûts de passation, possession et la QEC de Wilson par article (B3)."""
    h = resultat.horizon
    lignes: List[Dict[str, object]] = []

    for code in resultat.ordre_calcul:
        tab = resultat.tableaux[code]
        art = tab.article
        nb_ordres = sum(1 for q in tab.receptions_planifiees if q > 0)
        cout_passation = nb_ordres * art.cout_commande

        # Stock moyen hebdomadaire sur l'horizon (taux annuel proratisé H / 52)
        stock_moyen = sum(max(0, s) for s in tab.stock_projete) / h if h > 0 else 0.0
        taux_horizon = taux_possession_annuel * (h / 52.0)
        cout_possession = stock_moyen * art.cout_unitaire * taux_horizon
        cout_total = cout_passation + cout_possession

        demande_totale = sum(tab.besoins_bruts)
        demande_annuelle = demande_totale * (52.0 / h) if h > 0 else 0.0
        cout_stockage_unitaire_an = art.cout_unitaire * taux_possession_annuel

        if (
            demande_annuelle > 0
            and art.cout_commande > 0
            and cout_stockage_unitaire_an > 0
        ):
            qec_wilson = math.sqrt(
                (2.0 * demande_annuelle * art.cout_commande)
                / cout_stockage_unitaire_an
            )
        else:
            qec_wilson = 0.0

        lignes.append(
            {
                "code": code,
                "designation": art.designation,
                "type": art.type,
                "regle_lot": art.regle_lot,
                "nb_ordres": nb_ordres,
                "demande_horizon": demande_totale,
                "stock_moyen": round(stock_moyen, 1),
                "cout_passation": round(cout_passation, 2),
                "cout_possession": round(cout_possession, 2),
                "cout_total": round(cout_total, 2),
                "wilson_qec": round(qec_wilson, 1),
            }
        )
    return lignes


def comparer_regles_article(
    donnees: DonneesMRP,
    code_article: str,
    param_min: Optional[Nombre] = None,
    param_mult: Optional[Nombre] = None,
    param_poq: int = 2,
    taux_possession_annuel: float = 0.20,
) -> List[Dict[str, object]]:
    """Compare les 4 règles de lotissement (LFL, MIN, MULT, POQ) pour un article (B3)."""
    art = donnees.articles[code_article]
    defaut_q = art.param_lot if art.param_lot > 0 else 100
    configs: List[Tuple[str, Nombre]] = [
        ("LFL", 0),
        ("MIN", param_min if param_min and param_min > 0 else defaut_q),
        ("MULT", param_mult if param_mult and param_mult > 0 else defaut_q),
        ("POQ", max(1, param_poq)),
    ]

    comparatif: List[Dict[str, object]] = []
    for regle, param in configs:
        res = simuler_variante(
            donnees,
            code_article,
            regle_lot=regle,
            param_lot=param,
        )
        couts = next(
            c
            for c in calculer_couts_et_wilson(res, taux_possession_annuel)
            if c["code"] == code_article
        )
        tab = res.tableaux[code_article]
        comparatif.append(
            {
                "regle": f"{regle}" if regle == "LFL" else f"{regle} ({param})",
                "nb_ordres": couts["nb_ordres"],
                "stock_moyen": couts["stock_moyen"],
                "cout_passation": couts["cout_passation"],
                "cout_possession": couts["cout_possession"],
                "cout_total": couts["cout_total"],
                "retard": tab.retard,
            }
        )
    return comparatif


def calculer_charge_postes(
    resultat: ResultatMRP,
    temps_par_article: Dict[str, float],
    capacite_hebdo: float,
) -> List[Dict[str, object]]:
    """Calcule la charge hebdomadaire des ordres de fabrication (OF) vs capacité (B6)."""
    articles_of = [
        tab
        for tab in resultat.tableaux.values()
        if tab.article.type in ("PF", "FAB")
    ]
    lignes: List[Dict[str, object]] = []
    for idx in range(resultat.horizon):
        semaine = idx + 1
        charge = 0.0
        detail: List[str] = []
        for tab in articles_of:
            q_lanc = tab.lancements_planifies[idx]
            temps_u = temps_par_article.get(tab.article.code, 0.0)
            if q_lanc > 0 and temps_u > 0:
                heures = float(q_lanc) * temps_u
                charge += heures
                detail.append(f"{tab.article.code}: {round(heures, 1)}h")
        taux = (charge / capacite_hebdo * 100.0) if capacite_hebdo > 0 else 0.0
        lignes.append(
            {
                "semaine": f"S{semaine}",
                "semaine_num": semaine,
                "charge_heures": round(charge, 2),
                "capacite_heures": round(capacite_hebdo, 2),
                "taux_utilisation_pct": round(taux, 1),
                "surcharge": charge > capacite_hebdo,
                "detail": ", ".join(detail) if detail else "—",
            }
        )
    return lignes
