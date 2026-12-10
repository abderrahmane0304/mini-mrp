"""Suite de tests complète de bout en bout pour toute la solution mini-MRP.

Couvre :
- Un jeu de données caché complet (type soutenance) de l'import jusqu'à l'export Excel
- Tous les cas d'erreurs bloquantes F1 (encodage, colonnes, doublons, cycles, POQ...)
- Les cas limites du moteur MRP F2-F7 (POQ borné, alertes SS, statuts, hors horizon)
- La cohérence mathématique des modules B1 à B6 sur les 12 semaines d'ÉCOCYCLE
- Les exports disque/mémoire (F8) et les interactions du logiciel bureau (`desktop_app.py`)
"""

from __future__ import annotations

import io
from pathlib import Path
from unittest.mock import patch

import openpyxl
import pytest

from src.exporter import (
    exporter_alertes_csv,
    exporter_excel_multisheets,
    exporter_ordres_csv,
    exporter_tableaux_mrp_csv,
    sauvegarder_export_excel,
)
from src.models import MRPValidationError
from src.mrp_engine import (
    calculer_charge_postes,
    calculer_couts_et_wilson,
    calculer_pegging,
    comparer_regles_article,
    executer_mrp,
    simuler_variante,
)
from src.validator import charger_dossier, valider_et_charger_depuis_textes

RACINE = Path(__file__).resolve().parents[1]
DOSSIER_ECOCYCLE = RACINE / "data" / "ecocycle"


def _exiger_affichage_graphique():
    """Saute les tests du logiciel bureau si tkinter ou un écran est indisponible
    (ex. serveur Linux sans affichage) au lieu de les faire échouer."""
    tk = pytest.importorskip("tkinter")
    try:
        racine = tk.Tk()
        racine.destroy()
    except tk.TclError:
        pytest.skip("Pas d'affichage graphique disponible")


# ---------------------------------------------------------------------------
# 1. Scénario complet sur un jeu de données inédit ("jeu caché" soutenance)
# ---------------------------------------------------------------------------


def test_pipeline_complet_jeu_cache(tmp_path):
    """Simule un jeu caché complet : import CSV -> MRP -> pegging -> exports."""
    (tmp_path / "articles.csv").write_text(
        "code;designation;type;delai_semaines;stock_initial;stock_securite;"
        "regle_lot;param_lot;cout_unitaire;cout_commande;allocation_max_semaine\n"
        "VESTE;Veste technique;PF;1;0;0;LFL;0;450;0;0\n"
        "DOUBL;Doublure assemblée;FAB;1;20;10;POQ;3;80;200;0\n"
        "TISSU;Tissu imperméable;ACHAT;2;50;20;MULT;50;25;150;120\n"
        "ZIP;Fermeture éclair;ACHAT;1;100;25;MIN;100;5;80;0\n",
        encoding="utf-8",
    )
    (tmp_path / "nomenclature.csv").write_text(
        "parent;composant;quantite\n"
        "VESTE;DOUBL;1\n"
        "VESTE;ZIP;2\n"
        "DOUBL;TISSU;1.5\n",
        encoding="utf-8",
    )
    (tmp_path / "pdp.csv").write_text(
        "article;semaine;quantite\n"
        "VESTE;2;40\n"
        "VESTE;4;60\n"
        "VESTE;6;50\n",
        encoding="utf-8",
    )
    # receptions.csv volontairement absent

    donnees = charger_dossier(tmp_path)
    assert donnees.horizon == 6
    res = executer_mrp(donnees)

    assert res.niveaux == {"VESTE": 0, "DOUBL": 1, "ZIP": 1, "TISSU": 2}
    # VESTE lancements: S1=40, S3=60, S5=50 -> DOUBL brut = [40, 0, 60, 0, 50, 0]
    assert res.tableaux["DOUBL"].besoins_bruts == [40, 0, 60, 0, 50, 0]
    # DOUBL S1: avant = 20 - 40 = -20, net = 30. POQ 3 couvre S1..S3: 30 + 0 + 60 = 90
    assert res.tableaux["DOUBL"].pour_semaine(1, "receptions_planifiees") == 90
    assert res.tableaux["DOUBL"].retard == 90  # delai=1 -> s_lancement=0

    # Export Excel sur disque et relecture
    xlsx_path = sauvegarder_export_excel(res, tmp_path / "exports" / "jeu_cache.xlsx")
    assert xlsx_path.exists()
    wb = openpyxl.load_workbook(xlsx_path)
    assert wb["Synthese"]["B2"].value == 6  # Horizon


# ---------------------------------------------------------------------------
# 2. Contrôles bloquants F1 exhaustifs
# ---------------------------------------------------------------------------


ARTICLES_BASE = (
    "code;designation;type;delai_semaines;stock_initial;stock_securite;"
    "regle_lot;param_lot;cout_unitaire;cout_commande;allocation_max_semaine\n"
    "P;Produit;PF;1;0;0;LFL;0;100;0;0\n"
    "A;Composant;ACHAT;1;0;0;LFL;0;10;0;0\n"
)
NOM_BASE = "parent;composant;quantite\nP;A;1\n"
PDP_BASE = "article;semaine;quantite\nP;1;10\n"


def test_validation_encodage_et_colonnes():
    """Refuse un fichier non UTF-8 ou avec séparateur/colonnes manquantes."""
    with pytest.raises(MRPValidationError) as exc_utf8:
        valider_et_charger_depuis_textes(b"\xff\xfe\x00\x00", NOM_BASE, PDP_BASE)
    assert exc_utf8.value.fichier == "articles.csv"

    with pytest.raises(MRPValidationError) as exc_sep:
        valider_et_charger_depuis_textes(
            "code,designation,type\nP,Prod,PF\n", NOM_BASE, PDP_BASE
        )
    assert exc_sep.value.fichier == "articles.csv"
    assert exc_sep.value.ligne == 1


def test_validation_doublon_type_inconnu_et_poq_flottant():
    """Refuse doublons de code, type inconnu et paramètre POQ non entier."""
    art_doublon = ARTICLES_BASE + (
        "A;Doublon;ACHAT;1;0;0;LFL;0;10;0;0\n"
    )
    with pytest.raises(MRPValidationError) as exc_dup:
        valider_et_charger_depuis_textes(art_doublon, NOM_BASE, PDP_BASE)
    assert exc_dup.value.fichier == "articles.csv"
    assert exc_dup.value.ligne == 4

    art_type = (
        "code;designation;type;delai_semaines;stock_initial;stock_securite;"
        "regle_lot;param_lot;cout_unitaire;cout_commande;allocation_max_semaine\n"
        "P;Produit;INCONNU;1;0;0;LFL;0;100;0;0\n"
    )
    with pytest.raises(MRPValidationError) as exc_type:
        valider_et_charger_depuis_textes(art_type, "parent;composant;quantite\n", PDP_BASE)
    assert exc_type.value.fichier == "articles.csv"
    assert exc_type.value.ligne == 2

    art_poq_float = (
        "code;designation;type;delai_semaines;stock_initial;stock_securite;"
        "regle_lot;param_lot;cout_unitaire;cout_commande;allocation_max_semaine\n"
        "P;Produit;PF;1;0;0;POQ;2.5;100;0;0\n"
    )
    with pytest.raises(MRPValidationError) as exc_poq:
        valider_et_charger_depuis_textes(
            art_poq_float, "parent;composant;quantite\n", PDP_BASE
        )
    assert exc_poq.value.fichier == "articles.csv"
    assert exc_poq.value.ligne == 2


def test_validation_semaines_quantites_self_cycle_et_entete_seul():
    """Contrôle semaines < 1, quantités <= 0 en nomenclature, auto-cycle et PDP vide."""
    with pytest.raises(MRPValidationError) as exc_sem:
        valider_et_charger_depuis_textes(
            ARTICLES_BASE, NOM_BASE, "article;semaine;quantite\nP;0;10\n"
        )
    assert exc_sem.value.fichier == "pdp.csv"
    assert exc_sem.value.ligne == 2

    with pytest.raises(MRPValidationError) as exc_qte:
        valider_et_charger_depuis_textes(
            ARTICLES_BASE, "parent;composant;quantite\nP;A;0\n", PDP_BASE
        )
    assert exc_qte.value.fichier == "nomenclature.csv"
    assert exc_qte.value.ligne == 2

    with pytest.raises(MRPValidationError) as exc_self:
        valider_et_charger_depuis_textes(
            ARTICLES_BASE, "parent;composant;quantite\nA;A;1\n", PDP_BASE
        )
    assert exc_self.value.fichier == "nomenclature.csv"
    assert exc_self.value.ligne == 2

    with pytest.raises(MRPValidationError) as exc_pdp_vide:
        valider_et_charger_depuis_textes(
            ARTICLES_BASE, NOM_BASE, "article;semaine;quantite\n"
        )
    assert exc_pdp_vide.value.fichier == "pdp.csv"

    # Un fichier receptions.csv contenant uniquement l'en-tête doit passer sans erreur
    donnees = valider_et_charger_depuis_textes(
        ARTICLES_BASE, NOM_BASE, PDP_BASE, "article;semaine;quantite\n"
    )
    assert donnees.receptions == {}


# ---------------------------------------------------------------------------
# 3. Cas limites du moteur MRP F2-F7 (POQ borné, alerte SS, statuts)
# ---------------------------------------------------------------------------


def test_moteur_poq_borne_alerte_ss_et_statuts():
    """Vérifie POQ face à de fortes réceptions futures, alerte SS et statuts d'ordres."""
    articles = (
        "code;designation;type;delai_semaines;stock_initial;stock_securite;"
        "regle_lot;param_lot;cout_unitaire;cout_commande;allocation_max_semaine\n"
        "PF1;Fini;PF;1;0;50;LFL;0;100;0;0\n"
        "C1;Comp;ACHAT;1;0;0;POQ;3;10;50;0\n"
    )
    nom = "parent;composant;quantite\nPF1;C1;1\n"
    pdp = "article;semaine;quantite\nPF1;2;20\nPF1;3;20\nPF1;4;30\n"
    # Réception programmée importante en S2 sur C1 : ne doit pas réduire POQ sous besoin_net
    rec = "article;semaine;quantite\nC1;2;500\n"

    donnees = valider_et_charger_depuis_textes(articles, nom, pdp, rec)
    res = executer_mrp(donnees)

    # PF1 a stock_initial=0 et stock_securite=50 -> stock_projete=0 < 50 déclenche alerte SS
    alertes_ss = [a for a in res.alertes if a.type_alerte == "STOCK_SECURITE"]
    assert len(alertes_ss) == res.horizon
    assert all(a.article == "PF1" for a in alertes_ss)

    # C1 brut = [20, 20, 30, 0], rp[2] = 500 -> en S1 net = 20, couverture bornée >= net (20)
    assert res.tableaux["C1"].pour_semaine(1, "receptions_planifiees") == 20
    # C1 ordre S1 avec délai 1 -> s_lancement = 0 -> EN RETARD
    assert res.ordres_suggeres[0].statut == "EN RETARD"
    assert res.ordres_suggeres[0].type_ordre == "OA"


# ---------------------------------------------------------------------------
# 4. Cohérence B1-B6 et exports F8 sur ÉCOCYCLE
# ---------------------------------------------------------------------------


def test_coherence_b1_b6_et_exports_ecocycle():
    """Vérifie pegging == besoins bruts, non-mutation B2, comparateur B3, B6 et exports."""
    donnees = charger_dossier(DOSSIER_ECOCYCLE)
    res = executer_mrp(donnees)

    # B1 : Pour chaque composant hors PDP, la somme du pegging semaine par semaine == besoin brut
    for code, tab in res.tableaux.items():
        if tab.est_au_pdp:
            continue
        peg = calculer_pegging(res, code)
        for s in range(1, res.horizon + 1):
            somme_peg_s = sum(p["besoin_genere"] for p in peg if p["semaine"] == s)
            assert somme_peg_s == tab.pour_semaine(s, "besoins_bruts")

    # B2 : simuler_variante ne doit jamais modifier l'objet DonneesMRP d'origine
    delai_roue_avant = donnees.articles["ROUE"].delai_semaines
    res_sim = simuler_variante(donnees, "ROUE", delai_semaines=0, regle_lot="LFL", param_lot=0)
    assert donnees.articles["ROUE"].delai_semaines == delai_roue_avant
    assert res_sim.tableaux["ROUE"].retard == 0

    # B3 : coûts & comparateur des 4 règles sur CAD-U
    couts = calculer_couts_et_wilson(res, taux_possession_annuel=0.20)
    assert all(c["cout_total"] >= 0 and c["wilson_qec"] >= 0 for c in couts)
    comp = comparer_regles_article(donnees, "CAD-U", param_min=400, param_mult=100, param_poq=2)
    assert len(comp) == 4

    # B6 : détection de surcharge si capacité très faible
    charge = calculer_charge_postes(res, {"VU": 2.0, "VC": 2.0}, capacite_hebdo=100.0)
    assert any(ligne["surcharge"] for ligne in charge)

    # F8 : vérification du contenu des 5 feuilles Excel et des 3 CSV
    xlsx_bytes = exporter_excel_multisheets(res)
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
    assert wb["Synthese"]["B4"].value == 68
    assert wb["Alertes"].max_row == len(res.alertes) + 1
    assert wb["Nomenclature_LLC"].max_row == len(donnees.nomenclature) + 1

    assert len(exporter_tableaux_mrp_csv(res)) > 0
    assert len(exporter_ordres_csv(res).decode("utf-8-sig").splitlines()) == 69
    assert len(exporter_alertes_csv(res).decode("utf-8-sig").splitlines()) == len(res.alertes) + 1


# ---------------------------------------------------------------------------
# 5. Test complet du logiciel bureau (desktop_app.py) : thèmes, B5, erreurs
# ---------------------------------------------------------------------------


def test_desktop_app_interactions_completes(tmp_path):
    """Teste thèmes clair/sombre, édition B5 et gestion d'erreur F1 dans MiniMRPApp."""
    _exiger_affichage_graphique()
    from desktop_app import MiniMRPApp

    app = MiniMRPApp()
    try:
        app.withdraw()

        # 1. Bascule de thème Sombre puis retour Clair sur toutes les vues
        app._basculer_theme()
        for vue in ("control", "overview", "tables", "orders", "alerts", "sim", "bom", "edit_export"):
            app._changer_vue(vue)
            app.update_idletasks()
        app._basculer_theme()

        # 2. Édition contrôlée (B5) : modification du délai de ROUE à 0 -> retard = 0
        assert app.donnees is not None
        art_csv = app._serialiser_articles_modifies(
            app.donnees,
            "ROUE",
            {
                "designation": "Roue assemblée",
                "type": "FAB",
                "delai_semaines": "0",
                "stock_initial": "500",
                "stock_securite": "100",
                "regle_lot": "MULT",
                "param_lot": "50",
                "cout_unitaire": "420.0",
                "cout_commande": "600.0",
                "allocation_max_semaine": "0",
            },
        )
        nouvelles = valider_et_charger_depuis_textes(
            articles_csv=art_csv,
            nomenclature_csv=app._serialiser_nomenclature(app.donnees),
            pdp_csv=app._serialiser_calendrier(app.donnees.pdp),
            receptions_csv=app._serialiser_calendrier(app.donnees.receptions),
        )
        app._appliquer_donnees(nouvelles, "ÉCOCYCLE (édité)")
        assert app.resultat is not None
        assert app.resultat.tableaux["ROUE"].retard == 0

        # 2 bis. Ouverture du tableau MRP depuis une alerte (semaine mise en évidence)
        app.ouvrir_tableau("MOT", 7)
        app.update_idletasks()
        assert app.vue_active == "tables"

        # 3. Gestion d'erreur F1 sans plantage lors d'un dossier invalide
        with patch("desktop_app.messagebox.showerror") as mock_err:
            app.charger_depuis_dossier(tmp_path / "inexistant", "Invalide")
            assert mock_err.called
            assert "❌" in app.lbl_banniere.cget("text")
    finally:
        app.destroy()
