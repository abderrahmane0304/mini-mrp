"""Tests automatisés du prototype mini-MRP (cas ÉCOCYCLE, exercice du cours et contrôles F1-F8)."""

from __future__ import annotations

import io
from pathlib import Path

import openpyxl
import pytest

from src.exporter import (
    exporter_alertes_csv,
    exporter_excel_multisheets,
    exporter_ordres_csv,
    exporter_tableaux_mrp_csv,
)
from src.models import MRPValidationError
from src.mrp_engine import (
    calculer_charge_postes,
    calculer_couts_et_wilson,
    calculer_pegging,
    executer_mrp,
    simuler_variante,
)
from src.validator import charger_dossier, valider_et_charger_depuis_textes

RACINE = Path(__file__).resolve().parents[1]
DOSSIER_ECOCYCLE = RACINE / "data" / "ecocycle"
DOSSIER_COURS = RACINE / "data" / "exercice_cours"


def _exiger_affichage_graphique():
    """Saute les tests du logiciel bureau si tkinter ou un écran est indisponible
    (ex. serveur Linux sans affichage) au lieu de les faire échouer."""
    tk = pytest.importorskip("tkinter")
    try:
        racine = tk.Tk()
        racine.destroy()
    except tk.TclError:
        pytest.skip("Pas d'affichage graphique disponible")


@pytest.fixture(scope="module")
def resultat_ecocycle():
    """Charge et exécute le calcul MRP sur le jeu de référence ÉCOCYCLE."""
    donnees = charger_dossier(DOSSIER_ECOCYCLE)
    return executer_mrp(donnees)


@pytest.fixture(scope="module")
def resultat_cours():
    """Charge et exécute le calcul MRP sur l'exercice du cours (produit P)."""
    donnees = charger_dossier(DOSSIER_COURS)
    return executer_mrp(donnees)


# ---------------------------------------------------------------------------
# 1. Valeurs de contrôle normatives — Cas ÉCOCYCLE (Annexe cahier des charges)
# ---------------------------------------------------------------------------


def test_ecocycle_llc_kit_v(resultat_ecocycle):
    """Code de plus bas niveau de KIT-V = 2 (utilisé aux niveaux 1 et 2)."""
    assert resultat_ecocycle.niveaux["KIT-V"] == 2
    assert resultat_ecocycle.niveaux["VU"] == 0
    assert resultat_ecocycle.niveaux["VC"] == 0
    assert resultat_ecocycle.niveaux["ROUE"] == 1


def test_ecocycle_roue_s1_et_retard(resultat_ecocycle):
    """Besoin brut de ROUE en S1 = 520 et retard cumulé = 50."""
    tab_roue = resultat_ecocycle.tableaux["ROUE"]
    assert tab_roue.pour_semaine(1, "besoins_bruts") == 520
    assert tab_roue.pour_semaine(1, "receptions_planifiees") == 50
    assert tab_roue.retard == 50


def test_ecocycle_kit_v_s1(resultat_ecocycle):
    """Besoin brut de KIT-V en S1 = 750 (200 + 2*60 + 350 + 2*40)."""
    tab_kit = resultat_ecocycle.tableaux["KIT-V"]
    assert tab_kit.pour_semaine(1, "besoins_bruts") == 750


def test_ecocycle_cad_u_lancements_s1_s4(resultat_ecocycle):
    """Lancements de CAD-U de S1 à S4 (POQ 2) = [350, 0, 600, 0]."""
    tab_cadu = resultat_ecocycle.tableaux["CAD-U"]
    assert tab_cadu.lancements_planifies[:4] == [350, 0, 600, 0]


def test_ecocycle_bat_lancement_s1_reception_s4(resultat_ecocycle):
    """Lancement BAT en S1 (POQ 2) = 850 avec réception planifiée en S4."""
    tab_bat = resultat_ecocycle.tableaux["BAT"]
    assert tab_bat.pour_semaine(1, "lancements_planifies") == 850
    assert tab_bat.pour_semaine(4, "receptions_planifiees") == 850


def test_ecocycle_rayon_s1(resultat_ecocycle):
    """Besoin brut de RAYON en S1 = 23 400 (650 roues × 36)."""
    tab_rayon = resultat_ecocycle.tableaux["RAYON"]
    assert tab_rayon.pour_semaine(1, "besoins_bruts") == 23400


def test_ecocycle_alerte_allocation_mot_s7(resultat_ecocycle):
    """Alerte d'allocation sur MOT en S7 (420 > 400)."""
    alertes_mot_alloc = [
        a
        for a in resultat_ecocycle.alertes
        if a.article == "MOT" and a.type_alerte == "ALLOCATION"
    ]
    assert len(alertes_mot_alloc) == 1
    alerte = alertes_mot_alloc[0]
    assert alerte.semaine == 7
    assert alerte.valeur == 420
    assert alerte.seuil == 400


def test_ecocycle_nombre_total_ordres_suggeres(resultat_ecocycle):
    """Nombre total d'ordres suggérés sur 12 semaines = 68."""
    assert resultat_ecocycle.horizon == 12
    assert len(resultat_ecocycle.ordres_suggeres) == 68
    statuts_roue = [
        o for o in resultat_ecocycle.ordres_suggeres if o.article == "ROUE"
    ]
    assert any(o.statut == "EN RETARD" and o.quantite == 50 for o in statuts_roue)


# ---------------------------------------------------------------------------
# 2. Validation sur data/exercice_cours (Produit P)
# ---------------------------------------------------------------------------


def test_exercice_cours_complet(resultat_cours):
    """Vérifie le calcul complet de référence sur l'exercice du cours (8 semaines)."""
    assert resultat_cours.horizon == 8
    assert resultat_cours.niveaux == {"P": 0, "A": 1, "B": 1, "C": 2}

    assert resultat_cours.tableaux["P"].lancements_planifies == [0, 100, 0, 150, 0, 100, 0, 0]
    assert resultat_cours.tableaux["A"].besoins_nets == [0, 150, 0, 300, 0, 200, 0, 0]
    assert resultat_cours.tableaux["B"].receptions_planifiees == [0, 0, 0, 200, 0, 100, 0, 0]
    assert resultat_cours.tableaux["C"].besoins_bruts == [450, 100, 900, 150, 600, 100, 0, 0]
    assert resultat_cours.tableaux["C"].receptions_planifiees == [0, 500, 500, 500, 500, 0, 0, 0]
    assert resultat_cours.tableaux["C"].stock_projete == [50, 450, 50, 400, 300, 200, 200, 200]


# ---------------------------------------------------------------------------
# 3. Contrôles bloquants F1 (fichier + ligne) & absence de receptions.csv
# ---------------------------------------------------------------------------


ARTICLES_VALIDE = (
    "code;designation;type;delai_semaines;stock_initial;stock_securite;"
    "regle_lot;param_lot;cout_unitaire;cout_commande;allocation_max_semaine\n"
    "P;Produit P;PF;1;0;0;LFL;0;100;0;0\n"
    "A;Composant A;ACHAT;1;10;0;MIN;50;10;50;0\n"
)
NOMENCLATURE_VALIDE = "parent;composant;quantite\nP;A;2\n"
PDP_VALIDE = "article;semaine;quantite\nP;1;20\nP;2;30\n"


def test_receptions_facultatif_sans_erreur(tmp_path):
    """L'absence de receptions.csv doit être gérée sans erreur."""
    (tmp_path / "articles.csv").write_text(ARTICLES_VALIDE, encoding="utf-8")
    (tmp_path / "nomenclature.csv").write_text(NOMENCLATURE_VALIDE, encoding="utf-8")
    (tmp_path / "pdp.csv").write_text(PDP_VALIDE, encoding="utf-8")

    donnees = charger_dossier(tmp_path)
    res = executer_mrp(donnees)
    assert res.tableaux["A"].receptions_programmees == [0, 0]


@pytest.mark.parametrize(
    "nom_csv,nom_fichier_attendu,ligne_attendue",
    [
        ("nomenclature_inconnu", "nomenclature.csv", 2),
        ("pdp_inconnu", "pdp.csv", 3),
        ("receptions_inconnu", "receptions.csv", 2),
    ],
)
def test_validation_article_inconnu(nom_csv, nom_fichier_attendu, ligne_attendue):
    """Refuse un article inconnu dans nomenclature, pdp ou receptions avec fichier + ligne."""
    nom = NOMENCLATURE_VALIDE
    pdp = PDP_VALIDE
    rec = "article;semaine;quantite\nA;1;5\n"

    if nom_csv == "nomenclature_inconnu":
        nom = "parent;composant;quantite\nP;INCONNU;2\n"
    elif nom_csv == "pdp_inconnu":
        pdp = "article;semaine;quantite\nP;1;20\nFANTOME;2;30\n"
    elif nom_csv == "receptions_inconnu":
        rec = "article;semaine;quantite\nINCONNU;1;5\n"

    with pytest.raises(MRPValidationError) as exc_info:
        valider_et_charger_depuis_textes(ARTICLES_VALIDE, nom, pdp, rec)

    assert exc_info.value.fichier == nom_fichier_attendu
    assert exc_info.value.ligne == ligne_attendue


def test_validation_valeur_non_numerique_et_delai_negatif():
    """Refuse valeurs non numériques et délais négatifs avec fichier + ligne."""
    art_non_num = (
        "code;designation;type;delai_semaines;stock_initial;stock_securite;"
        "regle_lot;param_lot;cout_unitaire;cout_commande;allocation_max_semaine\n"
        "P;Produit P;PF;abc;0;0;LFL;0;100;0;0\n"
    )
    with pytest.raises(MRPValidationError) as exc_1:
        valider_et_charger_depuis_textes(art_non_num, "parent;composant;quantite\n", PDP_VALIDE)
    assert exc_1.value.fichier == "articles.csv"
    assert exc_1.value.ligne == 2

    art_neg = (
        "code;designation;type;delai_semaines;stock_initial;stock_securite;"
        "regle_lot;param_lot;cout_unitaire;cout_commande;allocation_max_semaine\n"
        "P;Produit P;PF;-2;0;0;LFL;0;100;0;0\n"
    )
    with pytest.raises(MRPValidationError) as exc_2:
        valider_et_charger_depuis_textes(art_neg, "parent;composant;quantite\n", PDP_VALIDE)
    assert exc_2.value.fichier == "articles.csv"
    assert exc_2.value.ligne == 2


def test_validation_regle_et_param_lot():
    """Refuse une règle de lot inconnue ou un param_lot <= 0 / manquant pour MIN/MULT/POQ."""
    art_regle = (
        "code;designation;type;delai_semaines;stock_initial;stock_securite;"
        "regle_lot;param_lot;cout_unitaire;cout_commande;allocation_max_semaine\n"
        "P;Produit P;PF;1;0;0;EOQ;10;100;0;0\n"
    )
    with pytest.raises(MRPValidationError) as exc_1:
        valider_et_charger_depuis_textes(art_regle, "parent;composant;quantite\n", PDP_VALIDE)
    assert exc_1.value.fichier == "articles.csv"
    assert exc_1.value.ligne == 2

    for regle in ("MIN", "MULT", "POQ"):
        art_param = (
            "code;designation;type;delai_semaines;stock_initial;stock_securite;"
            "regle_lot;param_lot;cout_unitaire;cout_commande;allocation_max_semaine\n"
            f"P;Produit P;PF;1;0;0;{regle};0;100;0;0\n"
        )
        with pytest.raises(MRPValidationError) as exc_2:
            valider_et_charger_depuis_textes(art_param, "parent;composant;quantite\n", PDP_VALIDE)
        assert exc_2.value.fichier == "articles.csv"
        assert exc_2.value.ligne == 2


def test_validation_cycle_nomenclature():
    """Détecte les cycles dans la nomenclature par parcours DFS."""
    art_cycle = (
        "code;designation;type;delai_semaines;stock_initial;stock_securite;"
        "regle_lot;param_lot;cout_unitaire;cout_commande;allocation_max_semaine\n"
        "P;P;PF;1;0;0;LFL;0;0;0;0\n"
        "A;A;FAB;1;0;0;LFL;0;0;0;0\n"
        "B;B;FAB;1;0;0;LFL;0;0;0;0\n"
    )
    nom_cycle = (
        "parent;composant;quantite\n"
        "P;A;1\n"
        "A;B;1\n"
        "B;A;1\n"
    )
    with pytest.raises(MRPValidationError) as exc_info:
        valider_et_charger_depuis_textes(art_cycle, nom_cycle, PDP_VALIDE)
    assert exc_info.value.fichier == "nomenclature.csv"
    assert exc_info.value.ligne == 4
    assert "Cycle" in str(exc_info.value)


# ---------------------------------------------------------------------------
# 4. Exports CSV / Excel et modules analytiques B1-B3-B6
# ---------------------------------------------------------------------------


def test_exports_csv_et_excel(resultat_ecocycle):
    """Vérifie la génération des exports CSV et du classeur Excel multi-feuilles."""
    csv_mrp = exporter_tableaux_mrp_csv(resultat_ecocycle).decode("utf-8-sig")
    csv_ord = exporter_ordres_csv(resultat_ecocycle).decode("utf-8-sig")
    csv_al = exporter_alertes_csv(resultat_ecocycle).decode("utf-8-sig")
    assert "KIT-V" in csv_mrp
    assert len(csv_ord.strip().splitlines()) == 69  # 1 en-tête + 68 ordres
    assert "MOT" in csv_al

    xlsx_bytes = exporter_excel_multisheets(resultat_ecocycle)
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
    assert wb.sheetnames == [
        "Synthese",
        "Tableaux_MRP",
        "Ordres_Suggeres",
        "OF_Produits_Finis",
        "Alertes",
        "Nomenclature_LLC",
    ]
    assert wb["OF_Produits_Finis"].max_row == 23  # 1 en-tête + 22 OF (VU, VC)
    assert wb["Ordres_Suggeres"].max_row == 69


def test_modules_analytiques_pegging_simulation_couts_charge(resultat_ecocycle):
    """Vérifie les helpers B1 (pegging), B2 (simulation), B3 (coûts/Wilson) et B6 (charge)."""
    peg_kit_s1 = [
        p for p in calculer_pegging(resultat_ecocycle, "KIT-V") if p["semaine"] == 1
    ]
    assert sum(p["besoin_genere"] for p in peg_kit_s1) == 750

    res_sim = simuler_variante(
        resultat_ecocycle.donnees, "ROUE", delai_semaines=0
    )
    assert res_sim.tableaux["ROUE"].retard == 0

    couts = calculer_couts_et_wilson(resultat_ecocycle)
    assert len(couts) == 12

    charge = calculer_charge_postes(
        resultat_ecocycle, {"VU": 1.0, "VC": 1.5, "CAD-U": 0.5, "CAD-C": 0.8, "ROUE": 0.2}, 800.0
    )
    assert len(charge) == 12


def test_desktop_app_toutes_vues():
    """Vérifie que le logiciel bureau natif (desktop_app.py) démarre et rend ses 8 vues."""
    _exiger_affichage_graphique()
    from desktop_app import DOSSIER_COURS, MiniMRPApp

    app = MiniMRPApp()
    try:
        app.withdraw()
        assert app.resultat is not None
        assert len(app.resultat.ordres_suggeres) == 68
        for vue in ("control", "overview", "tables", "orders", "alerts", "sim", "bom", "edit_export"):
            app._changer_vue(vue)
            app.update_idletasks()
        app.charger_depuis_dossier(DOSSIER_COURS, "Cours")
        assert app.resultat.horizon == 8
    finally:
        app.destroy()


# ---------------------------------------------------------------------------
# 5. Écran « Contrôle annexe », OF produits finis et avertissements
# ---------------------------------------------------------------------------


def test_controle_annexe_toutes_conformes(resultat_ecocycle):
    """Les 9 lignes de l'écran Contrôle annexe sont conformes sur ÉCOCYCLE."""
    from src.controle import est_jeu_ecocycle, valeurs_controle_ecocycle

    assert est_jeu_ecocycle(resultat_ecocycle)
    lignes = valeurs_controle_ecocycle(resultat_ecocycle)
    assert len(lignes) == 9
    assert all(l["conforme"] for l in lignes), [l for l in lignes if not l["conforme"]]


def test_of_produits_finis_hors_decompte(resultat_ecocycle, resultat_cours):
    """Les OF des produits finis sont listés à part et ne changent pas le décompte de 68."""
    assert len(resultat_ecocycle.ordres_suggeres) == 68
    assert len(resultat_ecocycle.ordres_produits_finis) == 22
    assert {o.article for o in resultat_ecocycle.ordres_produits_finis} == {"VU", "VC"}
    assert all(o.type_ordre == "OF" for o in resultat_ecocycle.ordres_produits_finis)
    assert [o.quantite for o in resultat_cours.ordres_produits_finis] == [100, 150, 100]


def test_avertissement_article_pdp_aussi_composant():
    """Un article au PDP qui est aussi composant déclenche un avertissement non bloquant."""
    nom = "parent;composant;quantite\nP;A;2\n"
    pdp = "article;semaine;quantite\nP;2;20\nA;2;5\n"
    donnees = valider_et_charger_depuis_textes(ARTICLES_VALIDE, nom, pdp)
    res = executer_mrp(donnees)
    assert len(res.avertissements) == 1
    assert "A est au PDP" in res.avertissements[0]


def test_tolerances_lecture_csv():
    """Coûts/allocation vides = 0, entier écrit '2.0' accepté, fichier Excel cp1252 accepté."""
    articles = (
        "code;designation;type;delai_semaines;stock_initial;stock_securite;"
        "regle_lot;param_lot;cout_unitaire;cout_commande;allocation_max_semaine\n"
        "P;Vélo;PF;1.0;0;0;LFL;0;;;\n"
        "A;Composant;ACHAT;1;0;0;POQ;2.0;10;50;0\n"
    )
    donnees = valider_et_charger_depuis_textes(
        articles.encode("cp1252"), NOMENCLATURE_VALIDE, PDP_VALIDE
    )
    assert donnees.articles["P"].designation == "Vélo"
    assert donnees.articles["P"].cout_unitaire == 0
    assert donnees.articles["P"].allocation_max_semaine == 0
    assert donnees.articles["A"].param_lot == 2
