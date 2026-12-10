"""Interface utilisateur Streamlit du prototype mini-MRP ÉCOCYCLE (F8 + B1 à B6).

Ce module orchestre uniquement l'affichage, le chargement des jeux de données
et les interactions utilisateur ; toute la logique métier réside dans `src/`.
"""

from __future__ import annotations

import csv
import io
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import altair as alt
import pandas as pd
import streamlit as st

from src.exporter import (
    exporter_alertes_csv,
    exporter_excel_multisheets,
    exporter_ordres_csv,
    exporter_tableaux_mrp_csv,
    tableau_article_en_lignes,
)
from src.models import DonneesMRP, MRPValidationError, ResultatMRP
from src.mrp_engine import (
    calculer_charge_postes,
    calculer_couts_et_wilson,
    calculer_pegging,
    comparer_regles_article,
    executer_mrp,
    simuler_variante,
)
from src.validator import charger_dossier, valider_et_charger_depuis_textes

RACINE_PROJET = Path(__file__).resolve().parent
DOSSIER_ECOCYCLE = RACINE_PROJET / "data" / "ecocycle"
DOSSIER_COURS = RACINE_PROJET / "data" / "exercice_cours"

st.set_page_config(
    page_title="Mini-MRP ÉCOCYCLE",
    page_icon="🚲",
    layout="wide",
)


def _df_vers_csv_semicolon(df: pd.DataFrame) -> str:
    """Sérialise un DataFrame en CSV UTF-8 séparé par ';' pour revalidation."""
    tampon = io.StringIO()
    df.to_csv(tampon, sep=";", index=False, lineterminator="\n")
    return tampon.getvalue()


def _donnees_vers_dataframes(donnees: DonneesMRP) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Convertit un `DonneesMRP` validé en 4 DataFrames éditables (B5)."""
    df_art = pd.DataFrame(
        [
            {
                "code": a.code,
                "designation": a.designation,
                "type": a.type,
                "delai_semaines": a.delai_semaines,
                "stock_initial": a.stock_initial,
                "stock_securite": a.stock_securite,
                "regle_lot": a.regle_lot,
                "param_lot": a.param_lot,
                "cout_unitaire": a.cout_unitaire,
                "cout_commande": a.cout_commande,
                "allocation_max_semaine": a.allocation_max_semaine,
            }
            for a in donnees.articles.values()
        ]
    )
    df_nom = pd.DataFrame(
        [
            {
                "parent": lien.parent,
                "composant": lien.composant,
                "quantite": lien.quantite,
            }
            for lien in donnees.nomenclature
        ]
    )
    lignes_pdp = [
        {"article": art, "semaine": sem, "quantite": qte}
        for art, sems in donnees.pdp.items()
        for sem, qte in sorted(sems.items())
    ]
    df_pdp = pd.DataFrame(lignes_pdp, columns=["article", "semaine", "quantite"])

    lignes_rec = [
        {"article": art, "semaine": sem, "quantite": qte}
        for art, sems in donnees.receptions.items()
        for sem, qte in sorted(sems.items())
    ]
    df_rec = pd.DataFrame(lignes_rec, columns=["article", "semaine", "quantite"])
    return df_art, df_nom, df_pdp, df_rec


def _charger_source_sidebar() -> Tuple[Optional[DonneesMRP], str]:
    """Gère la barre latérale de sélection/upload des données CSV (F1)."""
    st.sidebar.header("📂 Source de données")
    options = [
        "ÉCOCYCLE (cas de référence)",
        "Exercice du cours (produit P)",
        "Importer 4 fichiers CSV (jeu caché)",
    ]
    if "donnees_editees" in st.session_state:
        options.append("Données éditées en session (B5)")

    mode = st.sidebar.radio("Choisir un jeu de données :", options)

    try:
        if mode == "ÉCOCYCLE (cas de référence)":
            return charger_dossier(DOSSIER_ECOCYCLE), "ÉCOCYCLE"
        if mode == "Exercice du cours (produit P)":
            return charger_dossier(DOSSIER_COURS), "Exercice du cours"
        if mode == "Données éditées en session (B5)":
            return st.session_state["donnees_editees"], "Édition en session"

        st.sidebar.info(
            "Encodage UTF-8, séparateur `;`. `receptions.csv` est facultatif."
        )
        up_art = st.sidebar.file_uploader("articles.csv *", type=["csv"], key="up_art")
        up_nom = st.sidebar.file_uploader("nomenclature.csv *", type=["csv"], key="up_nom")
        up_pdp = st.sidebar.file_uploader("pdp.csv *", type=["csv"], key="up_pdp")
        up_rec = st.sidebar.file_uploader(
            "receptions.csv (optionnel)", type=["csv"], key="up_rec"
        )

        if not (up_art and up_nom and up_pdp):
            st.info(
                "Chargez au minimum `articles.csv`, `nomenclature.csv` et `pdp.csv` "
                "dans la barre latérale pour lancer le calcul MRP."
            )
            return None, "Import CSV"

        donnees = valider_et_charger_depuis_textes(
            articles_csv=up_art.getvalue(),
            nomenclature_csv=up_nom.getvalue(),
            pdp_csv=up_pdp.getvalue(),
            receptions_csv=up_rec.getvalue() if up_rec is not None else None,
        )
        return donnees, "Jeu importé"

    except MRPValidationError as exc:
        st.error(f"❌ Erreur de validation bloquante : {exc}")
        return None, "Erreur"
    except Exception as exc:  # Garde-fou final pour éviter tout plantage
        st.error(f"❌ Erreur inattendue lors du chargement : {exc}")
        return None, "Erreur"


def _afficher_vue_ensemble(resultat: ResultatMRP, nom_jeu: str) -> None:
    """Onglet 1 : Indicateurs clés et synthèse des niveaux LLC."""
    st.subheader(f"Synthèse du plan MRP — {nom_jeu}")

    nb_ordres = len(resultat.ordres_suggeres)
    nb_of = sum(1 for o in resultat.ordres_suggeres if o.type_ordre == "OF")
    nb_oa = sum(1 for o in resultat.ordres_suggeres if o.type_ordre == "OA")
    nb_retards = sum(1 for o in resultat.ordres_suggeres if o.statut == "EN RETARD")
    nb_critiques = sum(1 for a in resultat.alertes if a.severite == "CRITIQUE")

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Horizon", f"{resultat.horizon} sem.")
    c2.metric("Articles", len(resultat.tableaux))
    c3.metric("Ordres suggérés", nb_ordres, f"{nb_of} OF / {nb_oa} OA")
    c4.metric("Ordres en retard", nb_retards)
    c5.metric("Alertes critiques", nb_critiques, f"{len(resultat.alertes)} au total")

    st.markdown("### Ordre de calcul par code de plus bas niveau (LLC)")
    lignes_llc = []
    for code in resultat.ordre_calcul:
        tab = resultat.tableaux[code]
        art = tab.article
        lignes_llc.append(
            {
                "Niveau LLC": tab.niveau,
                "Code": art.code,
                "Désignation": art.designation,
                "Type": art.type,
                "Au PDP": "Oui" if tab.est_au_pdp else "Non",
                "Règle": art.regle_lot if art.regle_lot == "LFL" else f"{art.regle_lot} ({art.param_lot})",
                "Délai (sem.)": art.delai_semaines,
                "SI": art.stock_initial,
                "SS": art.stock_securite,
                "Alloc. max/sem": art.allocation_max_semaine if art.allocation_max_semaine > 0 else None,
                "Retard cumulé": tab.retard,
            }
        )
    st.dataframe(pd.DataFrame(lignes_llc), width="stretch", hide_index=True)


def _afficher_tableaux_mrp(resultat: ResultatMRP) -> None:
    """Onglet 2 : Tableau MRP détaillé d'un article + graphique de stock (F8, B4)."""
    options = [
        f"[Niv. {resultat.tableaux[c].niveau}] {c} — {resultat.tableaux[c].article.designation}"
        for c in resultat.ordre_calcul
    ]
    choix = st.selectbox("Sélectionner un article :", options, key="sel_tab_mrp")
    code = resultat.ordre_calcul[options.index(choix)]
    tab = resultat.tableaux[code]
    art = tab.article

    m1, m2, m3, m4, m5, m6 = st.columns(6)
    m1.metric("Niveau LLC", tab.niveau)
    m2.metric("Type", art.type)
    m3.metric("Délai", f"{art.delai_semaines} sem.")
    m4.metric("Stock initial", art.stock_initial)
    m5.metric("Stock sécurité", art.stock_securite)
    m6.metric("Retard", tab.retard)

    if tab.est_au_pdp:
        st.caption(
            "Article présent au PDP : `Réceptions planifiées = max(0, PDP − Réceptions programmées)` "
            "(pas de calcul de besoin net standard)."
        )

    df_tab = pd.DataFrame(tableau_article_en_lignes(tab)).map(
        lambda v: None if v == "" else v
    )
    st.dataframe(df_tab, width="stretch", hide_index=True)

    # Graphique B4 : Stock projeté vs Stock de sécurité + Réceptions planifiées
    st.markdown("#### Évolution du stock projeté et des réceptions planifiées")
    df_chart = pd.DataFrame(
        {
            "Semaine": [f"S{s}" for s in range(1, resultat.horizon + 1)],
            "Ordre": list(range(1, resultat.horizon + 1)),
            "Stock projeté": tab.stock_projete,
            "Stock de sécurité": [art.stock_securite] * resultat.horizon,
            "Réceptions planifiées": tab.receptions_planifiees,
        }
    )

    barres_ord = (
        alt.Chart(df_chart)
        .mark_bar(opacity=0.35, color="#4C78A8")
        .encode(
            x=alt.X("Semaine:N", sort=df_chart["Semaine"].tolist()),
            y=alt.Y("Réceptions planifiées:Q", title="Quantité"),
            tooltip=["Semaine", "Réceptions planifiées", "Stock projeté"],
        )
    )
    ligne_stock = (
        alt.Chart(df_chart)
        .mark_line(point=True, strokeWidth=2.5, color="#1B365D")
        .encode(
            x=alt.X("Semaine:N", sort=df_chart["Semaine"].tolist()),
            y="Stock projeté:Q",
            tooltip=["Semaine", "Stock projeté", "Stock de sécurité"],
        )
    )
    ligne_ss = (
        alt.Chart(df_chart)
        .mark_line(strokeDash=[6, 4], color="#D62728")
        .encode(
            x=alt.X("Semaine:N", sort=df_chart["Semaine"].tolist()),
            y="Stock de sécurité:Q",
        )
    )
    st.altair_chart(
        (barres_ord + ligne_stock + ligne_ss).properties(height=320),
        width="stretch",
    )


def _afficher_ordres_et_gantt(resultat: ResultatMRP) -> None:
    """Onglet 3 : Liste filtrable des ordres suggérés + Gantt (F6, B4)."""
    st.subheader(f"Ordres suggérés MRP ({len(resultat.ordres_suggeres)} ordres)")
    if not resultat.ordres_suggeres:
        st.info("Aucun ordre suggéré sur cet horizon.")
        return

    df_ord = pd.DataFrame(
        [
            {
                "Article": o.article,
                "Désignation": o.designation,
                "Type": o.type_ordre,
                "Quantité": o.quantite,
                "Sem. lancement": o.semaine_lancement,
                "Sem. besoin": o.semaine_besoin,
                "Statut": o.statut,
            }
            for o in resultat.ordres_suggeres
        ]
    )

    f1, f2, f3 = st.columns(3)
    types_sel = f1.multiselect(
        "Type d'ordre", ["OF", "OA"], default=["OF", "OA"]
    )
    statuts_sel = f2.multiselect(
        "Statut",
        ["EN RETARD", "À LANCER", "PLANIFIÉ"],
        default=["EN RETARD", "À LANCER", "PLANIFIÉ"],
    )
    articles_dispo = sorted(df_ord["Article"].unique().tolist())
    arts_sel = f3.multiselect("Articles", articles_dispo, default=articles_dispo)

    df_filtre = df_ord[
        df_ord["Type"].isin(types_sel)
        & df_ord["Statut"].isin(statuts_sel)
        & df_ord["Article"].isin(arts_sel)
    ]
    st.dataframe(df_filtre, width="stretch", hide_index=True)

    # Diagramme de Gantt B4
    if not df_filtre.empty:
        st.markdown("#### Diagramme de Gantt des ordres (lancement → besoin)")
        df_gantt = df_filtre.copy()
        df_gantt["Debut"] = df_gantt["Sem. lancement"]
        df_gantt["Fin"] = df_gantt["Sem. besoin"]
        df_gantt["Etiquette"] = (
            df_gantt["Article"]
            + " ("
            + df_gantt["Type"]
            + " #"
            + df_gantt["Sem. besoin"].astype(str)
            + ")"
        )
        chart_gantt = (
            alt.Chart(df_gantt)
            .mark_bar(cornerRadius=3)
            .encode(
                x=alt.X(
                    "Debut:Q",
                    title="Semaine",
                    scale=alt.Scale(domain=[min(0, int(df_gantt["Debut"].min())), resultat.horizon + 0.5]),
                ),
                x2="Fin:Q",
                y=alt.Y("Etiquette:N", sort=None, title="Ordre"),
                color=alt.Color(
                    "Statut:N",
                    scale=alt.Scale(
                        domain=["EN RETARD", "À LANCER", "PLANIFIÉ"],
                        range=["#D62728", "#FF7F0E", "#2CA02C"],
                    ),
                ),
                tooltip=["Article", "Type", "Quantité", "Sem. lancement", "Sem. besoin", "Statut"],
            )
            .properties(height=max(260, min(680, len(df_gantt) * 20)))
        )
        st.altair_chart(chart_gantt, width="stretch")


def _afficher_alertes_et_pegging(resultat: ResultatMRP) -> None:
    """Onglet 4 : Alertes métier (F7) et traçabilité amont / pegging (B1)."""
    col_g, col_d = st.columns([1, 1])

    with col_g:
        st.subheader(f"Alertes détectées ({len(resultat.alertes)})")
        if not resultat.alertes:
            st.success("Aucune alerte détectée.")
        else:
            df_al = pd.DataFrame(
                [
                    {
                        "Article": a.article,
                        "Type": a.type_alerte,
                        "Semaine": f"S{a.semaine}" if a.semaine is not None else "Retard",
                        "Sévérité": a.severite,
                        "Message": a.message,
                    }
                    for a in resultat.alertes
                ]
            )
            st.dataframe(df_al, width="stretch", hide_index=True)

    with col_d:
        st.subheader("Traçabilité des besoins — Pegging (B1)")
        composants = [
            c for c in resultat.ordre_calcul if not resultat.tableaux[c].est_au_pdp
        ]
        if not composants:
            st.info("Aucun composant hors PDP à tracer.")
        else:
            comp_sel = st.selectbox(
                "Composant à analyser :", composants, key="sel_pegging"
            )
            lignes_peg = calculer_pegging(resultat, comp_sel)
            if not lignes_peg:
                st.info(f"Aucun besoin brut généré pour {comp_sel}.")
            else:
                df_peg = pd.DataFrame(lignes_peg)
                st.dataframe(df_peg, width="stretch", hide_index=True)


def _afficher_simulation_et_couts(resultat: ResultatMRP) -> None:
    """Onglet 5 : Simulation paramétrique (B2) et Coûts / Wilson (B3)."""
    st.subheader("Simulation paramétrique (B2)")
    if resultat.donnees is None:
        return

    articles_sim = [
        c for c in resultat.ordre_calcul if not resultat.tableaux[c].est_au_pdp
    ]
    if articles_sim:
        c1, c2, c3, c4, c5 = st.columns(5)
        art_code = c1.selectbox("Article à simuler", articles_sim, key="sim_art")
        art_ref = resultat.donnees.articles[art_code]

        new_delai = c2.number_input(
            "Délai (sem.)", min_value=0, max_value=20, value=int(art_ref.delai_semaines)
        )
        regles = ["LFL", "MIN", "MULT", "POQ"]
        new_regle = c3.selectbox(
            "Règle de lot", regles, index=regles.index(art_ref.regle_lot)
        )
        default_param = max(1, int(art_ref.param_lot)) if new_regle != "LFL" else 0
        new_param = c4.number_input(
            "Paramètre lot",
            min_value=0 if new_regle == "LFL" else 1,
            value=default_param,
        )
        new_ss = c5.number_input(
            "Stock sécurité", min_value=0, value=int(art_ref.stock_securite)
        )

        res_sim = simuler_variante(
            resultat.donnees,
            art_code,
            delai_semaines=int(new_delai),
            regle_lot=new_regle,
            param_lot=int(new_param),
            stock_securite=int(new_ss),
        )

        k1, k2, k3 = st.columns(3)
        delta_ord = len(res_sim.ordres_suggeres) - len(resultat.ordres_suggeres)
        delta_al = len(res_sim.alertes) - len(resultat.alertes)
        ret_ref = sum(t.retard for t in resultat.tableaux.values())
        ret_sim = sum(t.retard for t in res_sim.tableaux.values())
        k1.metric("Ordres suggérés (sim.)", len(res_sim.ordres_suggeres), delta_ord)
        k2.metric("Alertes (sim.)", len(res_sim.alertes), delta_al)
        k3.metric("Retard total (sim.)", ret_sim, ret_sim - ret_ref)

        with st.expander(f"Comparer les lancements planifiés de {art_code}"):
            sem_cols = [f"S{s}" for s in range(1, resultat.horizon + 1)]
            df_comp = pd.DataFrame(
                [
                    {"Scénario": "Référence", **dict(zip(sem_cols, resultat.tableaux[art_code].lancements_planifies))},
                    {"Scénario": "Simulation", **dict(zip(sem_cols, res_sim.tableaux[art_code].lancements_planifies))},
                ]
            )
            st.dataframe(df_comp, width="stretch", hide_index=True)

    st.divider()
    st.subheader("Analyse des coûts & Quantité économique de Wilson (B3)")
    taux_pct = st.slider(
        "Taux de possession annuel (%)", min_value=5, max_value=50, value=20, step=1
    )
    df_couts = pd.DataFrame(calculer_couts_et_wilson(resultat, taux_pct / 100.0))
    st.dataframe(df_couts, width="stretch", hide_index=True)

    if articles_sim:
        art_cmp = st.selectbox(
            "Comparer les 4 règles de lotissement sur un article :",
            articles_sim,
            key="cmp_regle_art",
        )
        df_cmp_regles = pd.DataFrame(
            comparer_regles_article(
                resultat.donnees,
                art_cmp,
                taux_possession_annuel=taux_pct / 100.0,
            )
        )
        st.dataframe(df_cmp_regles, width="stretch", hide_index=True)


def _construire_arborescence_texte(donnees: DonneesMRP, niveaux: Dict[str, int]) -> str:
    """Construit une représentation arborescente lisible de la nomenclature (B4)."""
    enfants: Dict[str, List[Tuple[str, float]]] = {c: [] for c in donnees.articles}
    a_parent = set()
    for lien in donnees.nomenclature:
        enfants[lien.parent].append((lien.composant, lien.quantite))
        a_parent.add(lien.composant)

    racines = sorted(c for c in donnees.articles if c not in a_parent)
    lignes: List[str] = []

    def _visiter(code: str, prefixe: str, est_dernier: bool, qte: Optional[float]) -> None:
        art = donnees.articles[code]
        marqueur = "└── " if est_dernier else "├── "
        coeff = f" (×{qte})" if qte is not None else ""
        info = f"{code}{coeff} — {art.designation} [{art.type}, LLC={niveaux[code]}, délai={art.delai_semaines}s]"
        lignes.append((prefixe + marqueur + info) if qte is not None else info)
        nouveau_prefixe = (prefixe + ("    " if est_dernier else "│   ")) if qte is not None else ""
        fils = sorted(enfants[code], key=lambda x: x[0])
        for i, (comp, q) in enumerate(fils):
            _visiter(comp, nouveau_prefixe, i == len(fils) - 1, q)

    for r in racines:
        _visiter(r, "", True, None)
        lignes.append("")
    return "\n".join(lignes)


def _afficher_nomenclature_et_charge(resultat: ResultatMRP) -> None:
    """Onglet 6 : Arborescence de nomenclature (B4) et Charge des postes OF (B6)."""
    if resultat.donnees is None:
        return

    col_arb, col_chg = st.columns([1, 1])

    with col_arb:
        st.subheader("Arborescence de la nomenclature (B4)")
        st.code(
            _construire_arborescence_texte(resultat.donnees, resultat.niveaux),
            language="text",
        )

    with col_chg:
        st.subheader("Charge hebdomadaire des postes OF (B6)")
        articles_of = [
            c
            for c in resultat.ordre_calcul
            if resultat.tableaux[c].article.type in ("PF", "FAB")
        ]
        if not articles_of:
            st.info("Aucun article PF/FAB pour le calcul de charge.")
            return

        capacite = st.number_input(
            "Capacité atelier hebdomadaire (heures/semaine)",
            min_value=10.0,
            value=800.0,
            step=50.0,
        )
        temps_saisis: Dict[str, float] = {}
        cols_t = st.columns(min(3, len(articles_of)))
        for idx, code in enumerate(articles_of):
            defaut_h = 1.0 if resultat.tableaux[code].article.type == "PF" else 0.5
            temps_saisis[code] = cols_t[idx % len(cols_t)].number_input(
                f"Temps {code} (h/u)",
                min_value=0.0,
                value=defaut_h,
                step=0.1,
                key=f"tps_{code}",
            )

        lignes_charge = calculer_charge_postes(resultat, temps_saisis, capacite)
        df_charge = pd.DataFrame(lignes_charge)

        chart_chg = (
            alt.Chart(df_charge)
            .mark_bar()
            .encode(
                x=alt.X("semaine:N", sort=df_charge["semaine"].tolist(), title="Semaine"),
                y=alt.Y("charge_heures:Q", title="Charge (heures)"),
                color=alt.condition(
                    alt.datum.surcharge,
                    alt.value("#D62728"),
                    alt.value("#2CA02C"),
                ),
                tooltip=["semaine", "charge_heures", "capacite_heures", "taux_utilisation_pct", "detail"],
            )
            + alt.Chart(df_charge)
            .mark_rule(color="#1B365D", strokeDash=[5, 4], strokeWidth=2)
            .encode(y="capacite_heures:Q")
        )
        st.altair_chart(chart_chg.properties(height=280), width="stretch")
        st.dataframe(
            df_charge[["semaine", "charge_heures", "capacite_heures", "taux_utilisation_pct", "detail"]],
            width="stretch",
            hide_index=True,
        )


def _afficher_edition_et_export(resultat: ResultatMRP) -> None:
    """Onglet 7 : Édition contrôlée des données (B5) et exports CSV / Excel (F8)."""
    st.subheader("Export des résultats (F8)")
    c1, c2, c3, c4 = st.columns(4)
    c1.download_button(
        "📥 Excel multi-feuilles (.xlsx)",
        data=exporter_excel_multisheets(resultat),
        file_name="resultat_mrp_ecocycle.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width="stretch",
    )
    c2.download_button(
        "📥 Tableaux MRP (.csv)",
        data=exporter_tableaux_mrp_csv(resultat),
        file_name="tableaux_mrp.csv",
        mime="text/csv",
        width="stretch",
    )
    c3.download_button(
        "📥 Ordres suggérés (.csv)",
        data=exporter_ordres_csv(resultat),
        file_name="ordres_suggeres.csv",
        mime="text/csv",
        width="stretch",
    )
    c4.download_button(
        "📥 Alertes (.csv)",
        data=exporter_alertes_csv(resultat),
        file_name="alertes_mrp.csv",
        mime="text/csv",
        width="stretch",
    )

    st.divider()
    st.subheader("Édition interactive des données avec contrôles bloquants (B5)")
    if resultat.donnees is None:
        return

    df_art, df_nom, df_pdp, df_rec = _donnees_vers_dataframes(resultat.donnees)

    tab_e1, tab_e2, tab_e3, tab_e4 = st.tabs(
        ["articles.csv", "nomenclature.csv", "pdp.csv", "receptions.csv"]
    )
    with tab_e1:
        ed_art = st.data_editor(df_art, num_rows="dynamic", width="stretch", key="ed_art")
    with tab_e2:
        ed_nom = st.data_editor(df_nom, num_rows="dynamic", width="stretch", key="ed_nom")
    with tab_e3:
        ed_pdp = st.data_editor(df_pdp, num_rows="dynamic", width="stretch", key="ed_pdp")
    with tab_e4:
        ed_rec = st.data_editor(df_rec, num_rows="dynamic", width="stretch", key="ed_rec")

    col_b1, col_b2 = st.columns([1, 3])
    if col_b1.button("✅ Valider et recalculer", type="primary"):
        try:
            rec_csv = _df_vers_csv_semicolon(ed_rec) if not ed_rec.empty else None
            nouvelles_donnees = valider_et_charger_depuis_textes(
                articles_csv=_df_vers_csv_semicolon(ed_art),
                nomenclature_csv=_df_vers_csv_semicolon(ed_nom),
                pdp_csv=_df_vers_csv_semicolon(ed_pdp),
                receptions_csv=rec_csv,
            )
            st.session_state["donnees_editees"] = nouvelles_donnees
            st.success(
                "Données validées ! Sélectionnez « Données éditées en session (B5) » "
                "dans la barre latérale (ou rechargez) pour explorer ce plan."
            )
        except MRPValidationError as exc:
            st.error(f"❌ Contrôle bloquant : {exc}")

    if "donnees_editees" in st.session_state and col_b2.button("🗑️ Réinitialiser l'édition"):
        del st.session_state["donnees_editees"]
        st.rerun()


def main() -> None:
    """Point d'entrée principal de l'application Streamlit."""
    st.title("🚲 Prototype Mini-MRP — Cas ÉCOCYCLE")
    st.caption(
        "Planification des besoins en composants (Material Requirements Planning) "
        "— moteur normatif séparé de l'interface."
    )

    donnees, nom_jeu = _charger_source_sidebar()
    if donnees is None:
        return

    resultat = executer_mrp(donnees)

    onglets = st.tabs(
        [
            "📊 Vue d'ensemble",
            "📋 Tableaux MRP (F8)",
            "📦 Ordres & Gantt (F6/B4)",
            "🚨 Alertes & Pegging (F7/B1)",
            "🎛️ Simulation & Coûts (B2/B3)",
            "🌳 Nomenclature & Charge (B4/B6)",
            "✏️ Édition & Export (B5/F8)",
        ]
    )

    with onglets[0]:
        _afficher_vue_ensemble(resultat, nom_jeu)
    with onglets[1]:
        _afficher_tableaux_mrp(resultat)
    with onglets[2]:
        _afficher_ordres_et_gantt(resultat)
    with onglets[3]:
        _afficher_alertes_et_pegging(resultat)
    with onglets[4]:
        _afficher_simulation_et_couts(resultat)
    with onglets[5]:
        _afficher_nomenclature_et_charge(resultat)
    with onglets[6]:
        _afficher_edition_et_export(resultat)


if __name__ == "__main__":
    main()
