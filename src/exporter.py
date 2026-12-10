"""Module d'export des résultats MRP en CSV et Excel (.xlsx) multi-feuilles (F8).

Ce module ne dépend d'aucune interface graphique et retourne des flux binaires
(`bytes`) directement téléchargeables ou enregistrables sur disque.
"""

from __future__ import annotations

import csv
import io
from pathlib import Path
from typing import Any, Dict, List

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .models import ResultatMRP, TableauArticleMRP


def tableau_article_en_lignes(tab: TableauArticleMRP) -> List[Dict[str, Any]]:
    """Convertit le tableau MRP d'un article en liste de lignes structurées (S1..SH)."""
    semaines_cols = [f"S{s}" for s in range(1, tab.horizon + 1)]
    series = [
        ("Besoins bruts", tab.besoins_bruts),
        ("Réceptions programmées", tab.receptions_programmees),
        ("Stock avant ordre", tab.stock_avant_ordre),
        ("Stock projeté", tab.stock_projete),
        ("Besoins nets", tab.besoins_nets),
        ("Réceptions planifiées", tab.receptions_planifiees),
        ("Lancements planifiés", tab.lancements_planifies),
    ]
    lignes: List[Dict[str, Any]] = []
    for libelle, valeurs in series:
        ligne: Dict[str, Any] = {
            "Indicateur": libelle,
            "S0 / Initial": tab.article.stock_initial if libelle == "Stock projeté" else "",
        }
        for col, val in zip(semaines_cols, valeurs):
            ligne[col] = val
        ligne["Retard"] = tab.retard if libelle == "Lancements planifiés" else ""
        lignes.append(ligne)
    return lignes


def _dict_rows_to_csv_bytes(
    entetes: List[str],
    lignes: List[List[Any]],
) -> bytes:
    """Sérialise des lignes en CSV UTF-8 avec BOM (séparateur ';') pour Excel."""
    tampon = io.StringIO()
    writer = csv.writer(tampon, delimiter=";", lineterminator="\n")
    writer.writerow(entetes)
    writer.writerows(lignes)
    return tampon.getvalue().encode("utf-8-sig")


def exporter_tableaux_mrp_csv(resultat: ResultatMRP) -> bytes:
    """Exporte l'ensemble des tableaux MRP de tous les articles au format CSV."""
    semaines = [f"S{s}" for s in range(1, resultat.horizon + 1)]
    entetes = [
        "Code",
        "Désignation",
        "Niveau_LLC",
        "Type",
        "Règle_Lot",
        "Param_Lot",
        "Délai",
        "Stock_Initial",
        "Stock_Sécurité",
        "Indicateur",
        *semaines,
        "Retard",
    ]
    lignes: List[List[Any]] = []
    for code in resultat.ordre_calcul:
        tab = resultat.tableaux[code]
        art = tab.article
        for row_dict in tableau_article_en_lignes(tab):
            ind = row_dict["Indicateur"]
            lignes.append(
                [
                    art.code,
                    art.designation,
                    tab.niveau,
                    art.type,
                    art.regle_lot,
                    art.param_lot,
                    art.delai_semaines,
                    art.stock_initial,
                    art.stock_securite,
                    ind,
                    *[row_dict[s] for s in semaines],
                    row_dict["Retard"],
                ]
            )
    return _dict_rows_to_csv_bytes(entetes, lignes)


def exporter_ordres_csv(resultat: ResultatMRP) -> bytes:
    """Exporte la liste des ordres suggérés (OF / OA) au format CSV."""
    entetes = [
        "Article",
        "Désignation",
        "Type_Ordre",
        "Quantité",
        "Semaine_Lancement",
        "Semaine_Besoin",
        "Statut",
    ]
    lignes = [
        [
            o.article,
            o.designation,
            o.type_ordre,
            o.quantite,
            o.semaine_lancement,
            o.semaine_besoin,
            o.statut,
        ]
        for o in resultat.ordres_suggeres
    ]
    return _dict_rows_to_csv_bytes(entetes, lignes)


def exporter_alertes_csv(resultat: ResultatMRP) -> bytes:
    """Exporte la liste des alertes MRP au format CSV."""
    entetes = [
        "Article",
        "Type_Alerte",
        "Semaine",
        "Sévérité",
        "Valeur",
        "Seuil",
        "Message",
    ]
    lignes = [
        [
            a.article,
            a.type_alerte,
            f"S{a.semaine}" if a.semaine is not None else "Retard",
            a.severite,
            a.valeur,
            a.seuil,
            a.message,
        ]
        for a in resultat.alertes
    ]
    return _dict_rows_to_csv_bytes(entetes, lignes)


def _styliser_entete(ws: Any, nb_cols: int) -> None:
    """Applique un style uniforme à la première ligne d'une feuille Excel."""
    fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    font = Font(bold=True, color="FFFFFF")
    for col_idx in range(1, nb_cols + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"


def _ajuster_largeur_colonnes(ws: Any) -> None:
    """Ajuste automatiquement la largeur des colonnes selon leur contenu."""
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = "" if cell.value is None else str(cell.value)
            if len(val_str) > max_len:
                max_len = len(val_str)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 42)


def exporter_excel_multisheets(resultat: ResultatMRP) -> bytes:
    """Génère un classeur Excel (.xlsx) multi-feuilles complet en mémoire."""
    wb = Workbook()

    # 1. Feuille Synthèse
    ws_syn = wb.active
    ws_syn.title = "Synthese"
    ws_syn.append(["Indicateur", "Valeur"])
    nb_of = sum(1 for o in resultat.ordres_suggeres if o.type_ordre == "OF")
    nb_oa = sum(1 for o in resultat.ordres_suggeres if o.type_ordre == "OA")
    nb_retards = sum(1 for o in resultat.ordres_suggeres if o.statut == "EN RETARD")
    nb_s1 = sum(1 for o in resultat.ordres_suggeres if o.statut == "À LANCER")
    lignes_syn = [
        ["Horizon de planification (semaines)", resultat.horizon],
        ["Nombre total d'articles", len(resultat.tableaux)],
        ["Nombre d'ordres suggérés (total)", len(resultat.ordres_suggeres)],
        ["Ordres de fabrication (OF)", nb_of],
        ["Ordres d'achat (OA)", nb_oa],
        ["Ordres en retard", nb_retards],
        ["Ordres à lancer en S1", nb_s1],
        ["Nombre total d'alertes", len(resultat.alertes)],
        ["OF produits finis (PDP, hors décompte)", len(resultat.ordres_produits_finis)],
    ]
    for row in lignes_syn:
        ws_syn.append(row)
    _styliser_entete(ws_syn, 2)
    _ajuster_largeur_colonnes(ws_syn)

    # 2. Feuille Tableaux MRP
    ws_mrp = wb.create_sheet("Tableaux_MRP")
    semaines = [f"S{s}" for s in range(1, resultat.horizon + 1)]
    entetes_mrp = [
        "Code",
        "Désignation",
        "LLC",
        "Type",
        "Règle",
        "Param",
        "Délai",
        "SI",
        "SS",
        "Indicateur",
        *semaines,
        "Retard",
    ]
    ws_mrp.append(entetes_mrp)
    fill_sep = PatternFill(start_color="EEF3F8", end_color="EEF3F8", fill_type="solid")
    for idx_art, code in enumerate(resultat.ordre_calcul):
        tab = resultat.tableaux[code]
        art = tab.article
        for row_dict in tableau_article_en_lignes(tab):
            ws_mrp.append(
                [
                    art.code,
                    art.designation,
                    tab.niveau,
                    art.type,
                    art.regle_lot,
                    art.param_lot,
                    art.delai_semaines,
                    art.stock_initial,
                    art.stock_securite,
                    row_dict["Indicateur"],
                    *[row_dict[s] for s in semaines],
                    row_dict["Retard"],
                ]
            )
            if idx_art % 2 == 1:
                for c in range(1, len(entetes_mrp) + 1):
                    ws_mrp.cell(row=ws_mrp.max_row, column=c).fill = fill_sep
    _styliser_entete(ws_mrp, len(entetes_mrp))
    _ajuster_largeur_colonnes(ws_mrp)

    # 3. Feuille Ordres suggérés
    ws_ord = wb.create_sheet("Ordres_Suggeres")
    entetes_ord = [
        "Article",
        "Désignation",
        "Type_Ordre",
        "Quantité",
        "Semaine_Lancement",
        "Semaine_Besoin",
        "Statut",
    ]
    ws_ord.append(entetes_ord)
    fill_retard = PatternFill(start_color="FDE2E1", end_color="FDE2E1", fill_type="solid")
    fill_s1 = PatternFill(start_color="FFF4CC", end_color="FFF4CC", fill_type="solid")
    for o in resultat.ordres_suggeres:
        ws_ord.append(
            [
                o.article,
                o.designation,
                o.type_ordre,
                o.quantite,
                o.semaine_lancement,
                o.semaine_besoin,
                o.statut,
            ]
        )
        if o.statut == "EN RETARD":
            for c in range(1, len(entetes_ord) + 1):
                ws_ord.cell(row=ws_ord.max_row, column=c).fill = fill_retard
        elif o.statut == "À LANCER":
            for c in range(1, len(entetes_ord) + 1):
                ws_ord.cell(row=ws_ord.max_row, column=c).fill = fill_s1
    _styliser_entete(ws_ord, len(entetes_ord))
    _ajuster_largeur_colonnes(ws_ord)

    # 3 bis. Feuille OF des produits finis (articles au PDP)
    ws_pf = wb.create_sheet("OF_Produits_Finis")
    ws_pf.append(entetes_ord)
    for o in resultat.ordres_produits_finis:
        ws_pf.append(
            [
                o.article,
                o.designation,
                o.type_ordre,
                o.quantite,
                o.semaine_lancement,
                o.semaine_besoin,
                o.statut,
            ]
        )
    _styliser_entete(ws_pf, len(entetes_ord))
    _ajuster_largeur_colonnes(ws_pf)

    # 4. Feuille Alertes
    ws_al = wb.create_sheet("Alertes")
    entetes_al = ["Article", "Type_Alerte", "Semaine", "Sévérité", "Valeur", "Seuil", "Message"]
    ws_al.append(entetes_al)
    for a in resultat.alertes:
        ws_al.append(
            [
                a.article,
                a.type_alerte,
                f"S{a.semaine}" if a.semaine is not None else "Retard",
                a.severite,
                a.valeur,
                a.seuil,
                a.message,
            ]
        )
    _styliser_entete(ws_al, len(entetes_al))
    _ajuster_largeur_colonnes(ws_al)

    # 5. Feuille Nomenclature & LLC
    ws_nom = wb.create_sheet("Nomenclature_LLC")
    ws_nom.append(["Parent", "Composant", "Quantité", "Niveau_Parent", "Niveau_Composant"])
    if resultat.donnees is not None:
        for lien in resultat.donnees.nomenclature:
            ws_nom.append(
                [
                    lien.parent,
                    lien.composant,
                    lien.quantite,
                    resultat.niveaux.get(lien.parent, 0),
                    resultat.niveaux.get(lien.composant, 0),
                ]
            )
    _styliser_entete(ws_nom, 5)
    _ajuster_largeur_colonnes(ws_nom)

    sortie = io.BytesIO()
    wb.save(sortie)
    return sortie.getvalue()


def sauvegarder_export_excel(resultat: ResultatMRP, chemin: Path) -> Path:
    """Écrit le classeur Excel multi-feuilles sur disque."""
    chemin.parent.mkdir(parents=True, exist_ok=True)
    chemin.write_bytes(exporter_excel_multisheets(resultat))
    return chemin
