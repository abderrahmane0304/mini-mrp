"""Logiciel de bureau natif Windows — Mini-MRP ÉCOCYCLE.

Interface graphique autonome (CustomTkinter + Treeview + Matplotlib) reposant
strictement sur le moteur métier `src/` sans serveur web ni navigateur.
"""

from __future__ import annotations

import csv
import io
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
import tkinter as tk
from typing import Any, Callable, Dict, List, Optional, Tuple

import customtkinter as ctk
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure

from src.exporter import (
    exporter_alertes_csv,
    exporter_excel_multisheets,
    exporter_ordres_csv,
    exporter_tableaux_mrp_csv,
    tableau_article_en_lignes,
)
from src.controle import est_jeu_ecocycle, valeurs_controle_ecocycle
from src.models import DonneesMRP, MRPValidationError, ResultatMRP, TableauArticleMRP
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

ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")


def _configurer_style_treeview(mode_sombre: bool) -> None:
    """Adapte le style des tableaux ttk.Treeview au thème actif."""
    style = ttk.Style()
    style.theme_use("clam")
    if mode_sombre:
        bg = "#1E222A"
        fg = "#F1F3F5"
        head_bg = "#1B365D"
        sel_bg = "#2E5A88"
        row_alt = "#252A34"
    else:
        bg = "#FFFFFF"
        fg = "#1A1D21"
        head_bg = "#1B365D"
        sel_bg = "#3B7DDD"
        row_alt = "#F4F7FA"

    style.configure(
        "MRP.Treeview",
        background=bg,
        foreground=fg,
        fieldbackground=bg,
        rowheight=26,
        font=("Segoe UI", 10),
        borderwidth=0,
    )
    style.configure(
        "MRP.Treeview.Heading",
        background=head_bg,
        foreground="#FFFFFF",
        font=("Segoe UI", 10, "bold"),
        relief="flat",
        padding=(6, 5),
    )
    style.map(
        "MRP.Treeview",
        background=[("selected", sel_bg)],
        foreground=[("selected", "#FFFFFF")],
    )
    style._mrp_row_alt = row_alt  # type: ignore[attr-defined]


def _creer_treeview_avec_scroll(
    parent: tk.Misc,
    colonnes: List[str],
    largeurs: Optional[Dict[str, int]] = None,
    ancrages: Optional[Dict[str, str]] = None,
) -> ttk.Treeview:
    """Crée un Treeview scrollable horizontalement et verticalement."""
    conteneur = ctk.CTkFrame(parent, fg_color="transparent")
    conteneur.pack(fill="both", expand=True, padx=4, pady=4)

    tree = ttk.Treeview(
        conteneur,
        columns=colonnes,
        show="headings",
        style="MRP.Treeview",
    )
    vsb = ttk.Scrollbar(conteneur, orient="vertical", command=tree.yview)
    hsb = ttk.Scrollbar(conteneur, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")
    hsb.grid(row=1, column=0, sticky="ew")
    conteneur.grid_rowconfigure(0, weight=1)
    conteneur.grid_columnconfigure(0, weight=1)

    for col in colonnes:
        tree.heading(col, text=col)
        larg = (largeurs or {}).get(col, 100)
        anc = (ancrages or {}).get(col, "center")
        tree.column(col, width=larg, minwidth=60, anchor=anc)  # type: ignore[arg-type]

    return tree


def _remplir_treeview(
    tree: ttk.Treeview,
    lignes: List[List[Any]],
    tag_fn: Optional[Callable[[List[Any], int], str]] = None,
) -> None:
    """Vide et remplit un Treeview avec coloration optionnelle des lignes."""
    for item in tree.get_children():
        tree.delete(item)

    mode_sombre = ctk.get_appearance_mode() == "Dark"
    tree.tag_configure("alt", background="#252A34" if mode_sombre else "#F4F7FA")
    tree.tag_configure("retard", background="#5C1E1E" if mode_sombre else "#FDE2E1")
    tree.tag_configure("s1", background="#5A4512" if mode_sombre else "#FFF4CC")
    tree.tag_configure("ok", background="#1B4332" if mode_sombre else "#E6F4EA")
    tree.tag_configure("highlight", background="#223854" if mode_sombre else "#E8F0FE")

    for idx, row in enumerate(lignes):
        if tag_fn is not None:
            tag = tag_fn(row, idx)
        else:
            tag = "alt" if idx % 2 == 1 else ""
        tags = (tag,) if tag else ()
        tree.insert("", "end", values=row, tags=tags)


def _fmt(valeur: Any) -> str:
    """Formate un nombre : séparateur de milliers (espace), décimales si besoin."""
    if isinstance(valeur, bool) or not isinstance(valeur, (int, float)):
        return "" if valeur is None else str(valeur)
    if isinstance(valeur, float) and not valeur.is_integer():
        return f"{valeur:,.2f}".replace(",", " ").replace(".", ",")
    return f"{int(valeur):,}".replace(",", " ")


# Couleurs de la grille MRP : (clair, sombre)
_COULEURS_GRILLE = {
    "entete_bg": ("#1B365D", "#1B365D"),
    "entete_fg": ("#FFFFFF", "#FFFFFF"),
    "fond": ("#FFFFFF", "#1E222A"),
    "fond_alt": ("#F4F7FA", "#252A34"),
    "texte": ("#1A1D21", "#F1F3F5"),
    "zero": ("#B8C0CC", "#5B6472"),
    "rouge_bg": ("#FDE2E1", "#5C1E1E"),
    "rouge_fg": ("#B91C1C", "#FCA5A5"),
    "bleu_fg": ("#1D4ED8", "#93C5FD"),
    "vert_fg": ("#15803D", "#86EFAC"),
    "orange_bg": ("#FFEDD5", "#5A3412"),
    "orange_fg": ("#C2410C", "#FDBA74"),
    "focus_bg": ("#FEF3C7", "#5A4512"),
}


def _couleur(cle: str) -> str:
    clair, sombre = _COULEURS_GRILLE[cle]
    return sombre if ctk.get_appearance_mode() == "Dark" else clair


def _grille_mrp(parent: tk.Misc, tab: TableauArticleMRP, semaine_focus: Optional[int] = None) -> None:
    """Affiche le tableau MRP d'un article avec une couleur par cellule.

    - stock projeté < stock de sécurité : fond rouge
    - réception planifiée : bleu gras (orange si allocation fournisseur dépassée)
    - lancement planifié : vert gras
    - retard > 0 : rouge
    - semaine_focus : colonne surlignée (ouverture depuis une alerte)
    """
    art = tab.article
    conteneur = ctk.CTkFrame(parent, fg_color="transparent")
    conteneur.pack(fill="x", padx=4, pady=4)
    canvas = tk.Canvas(conteneur, highlightthickness=0, bg=_couleur("fond"), height=10)
    hsb = ttk.Scrollbar(conteneur, orient="horizontal", command=canvas.xview)
    canvas.configure(xscrollcommand=hsb.set)
    canvas.pack(fill="x", expand=True)
    hsb.pack(fill="x")
    grille = tk.Frame(canvas, bg=_couleur("fond"))
    canvas.create_window((0, 0), window=grille, anchor="nw")

    police = ("Segoe UI", 10)
    police_gras = ("Segoe UI", 10, "bold")

    def cellule(r: int, c: int, texte: str, bg: str, fg: str, gras: bool = False,
                ancre: str = "e", largeur: int = 6) -> None:
        tk.Label(
            grille, text=texte, bg=bg, fg=fg, font=police_gras if gras else police,
            anchor=ancre, width=largeur, padx=4, pady=4,
        ).grid(row=r, column=c, sticky="nsew", padx=(0, 1), pady=(0, 1))

    # En-tête
    entetes = ["Indicateur", "S0", *[f"S{s}" for s in range(1, tab.horizon + 1)], "Retard"]
    for c, txt in enumerate(entetes):
        focus = semaine_focus is not None and c == semaine_focus + 1
        cellule(0, c, txt, "#F59E0B" if focus else _couleur("entete_bg"), _couleur("entete_fg"),
                gras=True, ancre="w" if c == 0 else "center", largeur=19 if c == 0 else 6)

    lignes = [("Besoins bruts" + (" (PDP)" if tab.est_au_pdp else ""), "besoins_bruts"),
              ("Réceptions programmées", "receptions_programmees")]
    if not tab.est_au_pdp:
        lignes += [("Besoins nets", "besoins_nets"), ("Stock projeté", "stock_projete")]
    lignes += [("Réceptions planifiées", "receptions_planifiees"),
               ("Lancements planifiés", "lancements_planifies")]

    for r, (libelle, attr) in enumerate(lignes, start=1):
        fond = _couleur("fond_alt") if r % 2 == 0 else _couleur("fond")
        cellule(r, 0, libelle, fond, _couleur("texte"), gras=True, ancre="w", largeur=19)
        s0 = _fmt(art.stock_initial) if attr == "stock_projete" else ""
        cellule(r, 1, s0, fond, _couleur("texte"))
        for i, v in enumerate(getattr(tab, attr)):
            bg, fg, gras = fond, _couleur("texte"), False
            if v == 0 and attr != "stock_projete":
                fg = _couleur("zero")
            if attr == "stock_projete" and v < art.stock_securite:
                bg, fg, gras = _couleur("rouge_bg"), _couleur("rouge_fg"), True
            if attr == "receptions_planifiees" and v > 0:
                if 0 < art.allocation_max_semaine < v:
                    bg, fg, gras = _couleur("orange_bg"), _couleur("orange_fg"), True
                else:
                    fg, gras = _couleur("bleu_fg"), True
            if attr == "lancements_planifies" and v > 0:
                fg, gras = _couleur("vert_fg"), True
            if semaine_focus == i + 1 and bg == fond:
                bg = _couleur("focus_bg")
            cellule(r, i + 2, _fmt(v), bg, fg, gras)
        retard = ""
        bg_r, fg_r = fond, _couleur("texte")
        if attr == "lancements_planifies":
            retard = _fmt(tab.retard)
            if tab.retard > 0:
                bg_r, fg_r = _couleur("rouge_bg"), _couleur("rouge_fg")
        cellule(r, len(entetes) - 1, retard, bg_r, fg_r, gras=tab.retard > 0, ancre="center")

    grille.update_idletasks()
    canvas.configure(height=grille.winfo_reqheight(), scrollregion=canvas.bbox("all"))


class MiniMRPApp(ctk.CTk):
    """Fenêtre principale du logiciel de bureau Mini-MRP ÉCOCYCLE."""

    def __init__(self) -> None:
        super().__init__()
        self.title("ÉCOCYCLE — Logiciel Mini-MRP")
        self.geometry("1380x860")
        self.minsize(1100, 700)

        self.donnees: Optional[DonneesMRP] = None
        self.resultat: Optional[ResultatMRP] = None
        self.nom_jeu: str = "Aucun"
        self.vue_active: str = "overview"
        # (article, semaine) à afficher en priorité dans la vue Tableaux MRP
        self.focus_tableau: Optional[Tuple[str, Optional[int]]] = None

        _configurer_style_treeview(mode_sombre=False)
        self._construire_interface()

        # Charger automatiquement le cas de référence ÉCOCYCLE à l'ouverture
        self.charger_depuis_dossier(DOSSIER_ECOCYCLE, "ÉCOCYCLE (Référence)")

    # ------------------------------------------------------------------
    # Structure générale (Sidebar + Zone principale)
    # ------------------------------------------------------------------

    def _construire_interface(self) -> None:
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # Barre latérale
        self.sidebar = ctk.CTkFrame(self, width=255, corner_radius=0)
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_propagate(False)

        ctk.CTkLabel(
            self.sidebar,
            text="🚲 Mini-MRP ÉCOCYCLE",
            font=ctk.CTkFont(size=19, weight="bold"),
        ).pack(padx=16, pady=(18, 2), anchor="w")

        ctk.CTkLabel(
            self.sidebar,
            text="Logiciel de planification MRP",
            font=ctk.CTkFont(size=12),
            text_color=("gray40", "gray70"),
        ).pack(padx=16, pady=(0, 12), anchor="w")

        # Section Données
        cadre_src = ctk.CTkFrame(self.sidebar)
        cadre_src.pack(fill="x", padx=12, pady=(0, 10))

        ctk.CTkLabel(
            cadre_src,
            text="SOURCES DE DONNÉES",
            font=ctk.CTkFont(size=11, weight="bold"),
        ).pack(padx=10, pady=(8, 4), anchor="w")

        ctk.CTkButton(
            cadre_src,
            text="📊 Cas ÉCOCYCLE (Référence)",
            command=lambda: self.charger_depuis_dossier(
                DOSSIER_ECOCYCLE, "ÉCOCYCLE (Référence)"
            ),
            anchor="w",
            height=32,
        ).pack(fill="x", padx=8, pady=3)

        ctk.CTkButton(
            cadre_src,
            text="📘 Exercice du cours (P)",
            command=lambda: self.charger_depuis_dossier(
                DOSSIER_COURS, "Exercice du cours (P)"
            ),
            anchor="w",
            height=32,
            fg_color="#3B5998",
        ).pack(fill="x", padx=8, pady=3)

        ctk.CTkButton(
            cadre_src,
            text="📁 Ouvrir un dossier CSV...",
            command=self._dialogue_ouvrir_dossier,
            anchor="w",
            height=32,
            fg_color="#2E7D32",
        ).pack(fill="x", padx=8, pady=3)

        ctk.CTkButton(
            cadre_src,
            text="📄 Sélectionner 4 fichiers CSV...",
            command=self._dialogue_ouvrir_fichiers,
            anchor="w",
            height=32,
            fg_color="#455A64",
        ).pack(fill="x", padx=8, pady=(3, 8))

        self.lbl_jeu = ctk.CTkLabel(
            self.sidebar,
            text="Jeu actif : —",
            font=ctk.CTkFont(size=12, weight="bold"),
            wraplength=220,
            justify="left",
        )
        self.lbl_jeu.pack(padx=14, pady=(0, 10), anchor="w")

        # Section Navigation
        ctk.CTkLabel(
            self.sidebar,
            text="MODULES MRP",
            font=ctk.CTkFont(size=11, weight="bold"),
        ).pack(padx=16, pady=(4, 4), anchor="w")

        self.boutons_nav: Dict[str, ctk.CTkButton] = {}
        menus = [
            ("control", "0. Contrôle annexe ✔"),
            ("overview", "1. Vue d'ensemble & LLC"),
            ("tables", "2. Tableaux MRP & Stock"),
            ("orders", "3. Ordres suggérés & Gantt"),
            ("alerts", "4. Alertes & Pegging"),
            ("sim", "5. Simulation & Wilson"),
            ("bom", "6. Nomenclature & Charge"),
            ("edit_export", "7. Édition & Exports"),
        ]
        for cle, libelle in menus:
            btn = ctk.CTkButton(
                self.sidebar,
                text=libelle,
                anchor="w",
                height=34,
                fg_color="transparent",
                text_color=("gray15", "gray90"),
                hover_color=("gray85", "gray25"),
                command=lambda k=cle: self._changer_vue(k),
            )
            btn.pack(fill="x", padx=10, pady=2)
            self.boutons_nav[cle] = btn

        # Pied de barre latérale
        spacer = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        spacer.pack(fill="both", expand=True)

        ctk.CTkButton(
            self.sidebar,
            text="📥 Export rapide Excel (.xlsx)",
            command=self._exporter_excel_dialogue,
            fg_color="#1B365D",
            height=36,
        ).pack(fill="x", padx=12, pady=(4, 6))

        self.btn_theme = ctk.CTkButton(
            self.sidebar,
            text="🌙 Basculer Mode Sombre",
            command=self._basculer_theme,
            fg_color=("gray80", "gray30"),
            text_color=("gray10", "gray95"),
            height=30,
        )
        self.btn_theme.pack(fill="x", padx=12, pady=(0, 14))

        # Zone principale
        self.zone_principale = ctk.CTkFrame(self, corner_radius=0, fg_color="transparent")
        self.zone_principale.grid(row=0, column=1, sticky="nsew", padx=12, pady=10)
        self.zone_principale.grid_rowconfigure(1, weight=1)
        self.zone_principale.grid_columnconfigure(0, weight=1)

        # Bandeau d'état / erreur
        self.cadre_banniere = ctk.CTkFrame(self.zone_principale, height=38)
        self.cadre_banniere.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.lbl_banniere = ctk.CTkLabel(
            self.cadre_banniere,
            text="Prêt.",
            font=ctk.CTkFont(size=13, weight="bold"),
        )
        self.lbl_banniere.pack(side="left", padx=12, pady=6)

        self.conteneur_vue = ctk.CTkFrame(self.zone_principale)
        self.conteneur_vue.grid(row=1, column=0, sticky="nsew")

    # ------------------------------------------------------------------
    # Chargement & Gestion des erreurs F1
    # ------------------------------------------------------------------

    def _afficher_banniere(self, message: str, erreur: bool = False) -> None:
        if erreur:
            self.cadre_banniere.configure(fg_color=("#FDE2E1", "#5C1E1E"))
            self.lbl_banniere.configure(
                text=f"❌ {message}", text_color=("#9B1C1C", "#FCA5A5")
            )
        else:
            self.cadre_banniere.configure(fg_color=("#E8F0FE", "#1E293B"))
            self.lbl_banniere.configure(
                text=f"✅ {message}", text_color=("#1B365D", "#E2E8F0")
            )

    def charger_depuis_dossier(self, dossier: Path, libelle: str) -> None:
        """Charge et exécute le calcul MRP sur un dossier CSV avec contrôle F1."""
        try:
            donnees = charger_dossier(dossier)
            self._appliquer_donnees(donnees, libelle)
        except MRPValidationError as exc:
            self._afficher_banniere(f"Erreur de validation : {exc}", erreur=True)
            messagebox.showerror("Contrôle bloquant (F1)", str(exc))
        except Exception as exc:
            self._afficher_banniere(f"Erreur inattendue : {exc}", erreur=True)
            messagebox.showerror("Erreur", str(exc))

    def _dialogue_ouvrir_dossier(self) -> None:
        chemin = filedialog.askdirectory(
            title="Choisir un dossier contenant articles.csv, nomenclature.csv, pdp.csv"
        )
        if chemin:
            dossier = Path(chemin)
            self.charger_depuis_dossier(dossier, f"Dossier : {dossier.name}")

    def _dialogue_ouvrir_fichiers(self) -> None:
        p_art = filedialog.askopenfilename(
            title="1/4 — Sélectionner articles.csv", filetypes=[("CSV", "*.csv")]
        )
        if not p_art:
            return
        p_nom = filedialog.askopenfilename(
            title="2/4 — Sélectionner nomenclature.csv", filetypes=[("CSV", "*.csv")]
        )
        if not p_nom:
            return
        p_pdp = filedialog.askopenfilename(
            title="3/4 — Sélectionner pdp.csv", filetypes=[("CSV", "*.csv")]
        )
        if not p_pdp:
            return
        p_rec = filedialog.askopenfilename(
            title="4/4 — Sélectionner receptions.csv (Annuler si absent)",
            filetypes=[("CSV", "*.csv")],
        )
        try:
            donnees = valider_et_charger_depuis_textes(
                articles_csv=Path(p_art).read_bytes(),
                nomenclature_csv=Path(p_nom).read_bytes(),
                pdp_csv=Path(p_pdp).read_bytes(),
                receptions_csv=Path(p_rec).read_bytes() if p_rec else None,
            )
            self._appliquer_donnees(donnees, f"Import CSV ({Path(p_art).parent.name})")
        except MRPValidationError as exc:
            self._afficher_banniere(f"Erreur de validation : {exc}", erreur=True)
            messagebox.showerror("Contrôle bloquant (F1)", str(exc))
        except Exception as exc:
            self._afficher_banniere(f"Erreur inattendue : {exc}", erreur=True)
            messagebox.showerror("Erreur", str(exc))

    def _appliquer_donnees(self, donnees: DonneesMRP, libelle: str) -> None:
        self.donnees = donnees
        self.resultat = executer_mrp(donnees)
        self.nom_jeu = libelle
        self.lbl_jeu.configure(text=f"Jeu actif : {libelle}")
        res = self.resultat
        self._afficher_banniere(
            f"{libelle} chargé — Horizon {res.horizon} sem. | "
            f"{len(res.tableaux)} articles | {len(res.ordres_suggeres)} ordres suggérés "
            f"+ {len(res.ordres_produits_finis)} OF produits finis | "
            f"{len(res.alertes)} alerte(s)"
            + (f" | ⚠ {len(res.avertissements)} avertissement(s)" if res.avertissements else "")
        )
        self._changer_vue(self.vue_active)

    def _basculer_theme(self) -> None:
        actuel = ctk.get_appearance_mode()
        nouveau = "Dark" if actuel == "Light" else "Light"
        ctk.set_appearance_mode(nouveau)
        _configurer_style_treeview(mode_sombre=(nouveau == "Dark"))
        self.btn_theme.configure(
            text="☀️ Basculer Mode Clair" if nouveau == "Dark" else "🌙 Basculer Mode Sombre"
        )
        self._changer_vue(self.vue_active)

    def _changer_vue(self, cle: str) -> None:
        self.vue_active = cle
        for k, btn in self.boutons_nav.items():
            if k == cle:
                btn.configure(fg_color=("#D6E4FF", "#1E3A5F"))
            else:
                btn.configure(fg_color="transparent")

        for widget in self.conteneur_vue.winfo_children():
            widget.destroy()

        if self.resultat is None:
            ctk.CTkLabel(
                self.conteneur_vue,
                text="Veuillez charger un jeu de données valide dans le menu de gauche.",
                font=ctk.CTkFont(size=15),
            ).pack(expand=True)
            return

        dispatch = {
            "control": self._vue_controle,
            "overview": self._vue_overview,
            "tables": self._vue_tableaux_mrp,
            "orders": self._vue_ordres_gantt,
            "alerts": self._vue_alertes_pegging,
            "sim": self._vue_simulation_couts,
            "bom": self._vue_nomenclature_charge,
            "edit_export": self._vue_edition_export,
        }
        dispatch[cle]()

    # ------------------------------------------------------------------
    # Vue 0 : Contrôle des valeurs de l'annexe (ÉCOCYCLE)
    # ------------------------------------------------------------------

    def _vue_controle(self) -> None:
        assert self.resultat is not None
        res = self.resultat

        ctk.CTkLabel(
            self.conteneur_vue,
            text="Valeurs de contrôle — Annexe du cahier des charges",
            font=ctk.CTkFont(size=18, weight="bold"),
        ).pack(anchor="w", padx=14, pady=(12, 4))

        if not est_jeu_ecocycle(res):
            ctk.CTkLabel(
                self.conteneur_vue,
                text=(
                    "Les valeurs de contrôle de l'annexe concernent le cas ÉCOCYCLE.\n"
                    f"Le jeu actif ({self.nom_jeu}) ne contient pas ces articles : "
                    "consultez les vues 2 à 4 pour ses résultats."
                ),
                font=ctk.CTkFont(size=14),
                justify="left",
            ).pack(anchor="w", padx=14, pady=10)
            return

        lignes_ctrl = valeurs_controle_ecocycle(res)
        nb_ok = sum(1 for l in lignes_ctrl if l["conforme"])
        tout_ok = nb_ok == len(lignes_ctrl)

        bandeau = ctk.CTkFrame(
            self.conteneur_vue,
            fg_color=("#E6F4EA", "#1B4332") if tout_ok else ("#FDE2E1", "#5C1E1E"),
        )
        bandeau.pack(fill="x", padx=12, pady=(4, 8))
        ctk.CTkLabel(
            bandeau,
            text=(f"✅ {nb_ok} / {len(lignes_ctrl)} contrôles conformes"
                  if tout_ok else f"❌ {nb_ok} / {len(lignes_ctrl)} contrôles conformes"),
            font=ctk.CTkFont(size=16, weight="bold"),
            text_color=("#166534", "#BBF7D0") if tout_ok else ("#B91C1C", "#FCA5A5"),
        ).pack(anchor="w", padx=14, pady=10)

        cadre = ctk.CTkFrame(self.conteneur_vue, height=330)
        cadre.pack(fill="x", padx=12, pady=4)
        cadre.pack_propagate(False)
        cols = ["Contrôle", "Attendu", "Calculé", "Résultat"]
        tree = _creer_treeview_avec_scroll(
            cadre,
            cols,
            {"Contrôle": 380, "Attendu": 170, "Calculé": 170, "Résultat": 130},
            {"Contrôle": "w", "Attendu": "e", "Calculé": "e"},
        )
        _remplir_treeview(
            tree,
            [
                [l["controle"], l["attendu"], l["calcule"], "✔ Conforme" if l["conforme"] else "✘ Écart"]
                for l in lignes_ctrl
            ],
            tag_fn=lambda r, i: "ok" if r[3].startswith("✔") else "retard",
        )

        ctk.CTkLabel(
            self.conteneur_vue,
            text=(
                "Les valeurs « Calculé » sont lues directement dans le résultat du moteur "
                "(src/controle.py) : aucune valeur n'est saisie à la main."
            ),
            font=ctk.CTkFont(size=12),
            text_color=("gray40", "gray70"),
        ).pack(anchor="w", padx=14, pady=(6, 0))

    # ------------------------------------------------------------------
    # Vue 1 : Vue d'ensemble & LLC
    # ------------------------------------------------------------------

    def _vue_overview(self) -> None:
        assert self.resultat is not None
        res = self.resultat

        titre = ctk.CTkLabel(
            self.conteneur_vue,
            text=f"Synthèse du plan MRP — {self.nom_jeu}",
            font=ctk.CTkFont(size=18, weight="bold"),
        )
        titre.pack(anchor="w", padx=14, pady=(12, 8))

        cadre_kpi = ctk.CTkFrame(self.conteneur_vue, fg_color="transparent")
        cadre_kpi.pack(fill="x", padx=10, pady=4)
        for i in range(5):
            cadre_kpi.grid_columnconfigure(i, weight=1)

        nb_of = sum(1 for o in res.ordres_suggeres if o.type_ordre == "OF")
        nb_oa = sum(1 for o in res.ordres_suggeres if o.type_ordre == "OA")
        nb_retards = sum(1 for o in res.ordres_suggeres if o.statut == "EN RETARD")
        nb_crit = sum(1 for a in res.alertes if a.severite == "CRITIQUE")

        kpis = [
            ("Horizon", f"{res.horizon} sem.", "Planification"),
            ("Articles", str(len(res.tableaux)), f"{max(res.niveaux.values()) + 1} niveaux LLC"),
            ("Ordres suggérés", str(len(res.ordres_suggeres)), f"{nb_of} OF / {nb_oa} OA"),
            ("Ordres en retard", str(nb_retards), "Lancement < S1"),
            ("Alertes critiques", str(nb_crit), f"{len(res.alertes)} au total"),
        ]
        for idx, (lbl, val, sub) in enumerate(kpis):
            carte = ctk.CTkFrame(cadre_kpi)
            carte.grid(row=0, column=idx, sticky="ew", padx=5, pady=4)
            ctk.CTkLabel(carte, text=lbl, font=ctk.CTkFont(size=12)).pack(
                padx=12, pady=(10, 0), anchor="w"
            )
            ctk.CTkLabel(
                carte, text=val, font=ctk.CTkFont(size=22, weight="bold")
            ).pack(padx=12, pady=2, anchor="w")
            ctk.CTkLabel(
                carte,
                text=sub,
                font=ctk.CTkFont(size=11),
                text_color=("gray45", "gray65"),
            ).pack(padx=12, pady=(0, 10), anchor="w")

        for avert in res.avertissements:
            ctk.CTkLabel(
                self.conteneur_vue,
                text=f"⚠ {avert}",
                font=ctk.CTkFont(size=12, weight="bold"),
                text_color=("#B45309", "#FBBF24"),
                wraplength=1000,
                justify="left",
            ).pack(anchor="w", padx=14, pady=(4, 0))

        ctk.CTkLabel(
            self.conteneur_vue,
            text="Ordre de calcul par code de plus bas niveau (LLC)",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).pack(anchor="w", padx=14, pady=(12, 4))

        cols = [
            "LLC",
            "Code",
            "Désignation",
            "Type",
            "Au PDP",
            "Règle",
            "Délai",
            "SI",
            "SS",
            "Alloc. max",
            "Retard",
        ]
        largeurs = {
            "LLC": 55,
            "Code": 85,
            "Désignation": 240,
            "Type": 70,
            "Au PDP": 70,
            "Règle": 105,
            "Délai": 65,
            "SI": 80,
            "SS": 80,
            "Alloc. max": 90,
            "Retard": 80,
        }
        ancrages = {"Désignation": "w"}
        tree = _creer_treeview_avec_scroll(self.conteneur_vue, cols, largeurs, ancrages)

        lignes: List[List[Any]] = []
        for code in res.ordre_calcul:
            tab = res.tableaux[code]
            art = tab.article
            regle = (
                art.regle_lot
                if art.regle_lot == "LFL"
                else f"{art.regle_lot} ({art.param_lot})"
            )
            lignes.append(
                [
                    tab.niveau,
                    art.code,
                    art.designation,
                    art.type,
                    "Oui" if tab.est_au_pdp else "Non",
                    regle,
                    art.delai_semaines,
                    art.stock_initial,
                    art.stock_securite,
                    art.allocation_max_semaine if art.allocation_max_semaine > 0 else "—",
                    tab.retard,
                ]
            )
        _remplir_treeview(
            tree,
            lignes,
            tag_fn=lambda r, i: "retard" if float(r[-1]) > 0 else ("alt" if i % 2 else ""),
        )

    # ------------------------------------------------------------------
    # Vue 2 : Tableaux MRP & Stock (F8, B4)
    # ------------------------------------------------------------------

    def _vue_tableaux_mrp(self) -> None:
        assert self.resultat is not None
        res = self.resultat

        barre = ctk.CTkFrame(self.conteneur_vue)
        barre.pack(fill="x", padx=12, pady=(10, 6))

        ctk.CTkLabel(
            barre,
            text="Article :",
            font=ctk.CTkFont(size=13, weight="bold"),
        ).pack(side="left", padx=(10, 6), pady=8)

        options = [
            f"[Niv. {res.tableaux[c].niveau}] {c} — {res.tableaux[c].article.designation}"
            for c in res.ordre_calcul
        ]
        # Ouverture depuis une alerte : article et semaine à mettre en évidence
        semaine_focus: Optional[int] = None
        choix_initial = options[0]
        if self.focus_tableau is not None and self.focus_tableau[0] in res.ordre_calcul:
            code_focus, semaine_focus = self.focus_tableau
            choix_initial = options[res.ordre_calcul.index(code_focus)]
        self.focus_tableau = None
        var_choix = ctk.StringVar(value=choix_initial)

        lbl_info = ctk.CTkLabel(barre, text="", font=ctk.CTkFont(size=12))

        cadre_table = ctk.CTkFrame(self.conteneur_vue)
        cadre_table.pack(fill="x", padx=12, pady=4)

        legende = ctk.CTkFrame(self.conteneur_vue, fg_color="transparent")
        legende.pack(fill="x", padx=16, pady=(0, 2))
        for couleur, texte in [
            ("#DC2626", "stock projeté < stock de sécurité"),
            ("#1D4ED8", "réception planifiée"),
            ("#15803D", "lancement planifié"),
            ("#EA580C", "allocation fournisseur dépassée"),
            ("#F59E0B", "semaine de l'alerte ouverte"),
        ]:
            ctk.CTkLabel(legende, text="■", text_color=couleur,
                         font=ctk.CTkFont(size=15)).pack(side="left", padx=(0, 3))
            ctk.CTkLabel(legende, text=texte, font=ctk.CTkFont(size=11)).pack(side="left", padx=(0, 14))

        cadre_graphe = ctk.CTkFrame(self.conteneur_vue)
        cadre_graphe.pack(fill="both", expand=True, padx=12, pady=(4, 10))

        semaines = [f"S{s}" for s in range(1, res.horizon + 1)]

        def _rafraichir(_val: Optional[str] = None, focus: Optional[int] = None) -> None:
            idx = options.index(var_choix.get())
            code = res.ordre_calcul[idx]
            tab = res.tableaux[code]
            art = tab.article

            regle = art.regle_lot if art.regle_lot == "LFL" else f"{art.regle_lot} {_fmt(art.param_lot)}"
            infos = [
                f"Type {art.type}",
                f"Délai {art.delai_semaines} sem.",
                f"SI {_fmt(art.stock_initial)}",
                f"SS {_fmt(art.stock_securite)}",
                f"Règle {regle}",
            ]
            if art.allocation_max_semaine > 0:
                infos.append(f"Alloc. max {_fmt(art.allocation_max_semaine)}/sem.")
            infos.append(f"Retard {_fmt(tab.retard)}")
            lbl_info.configure(
                text="  |  ".join(infos),
                text_color=("#B91C1C", "#FCA5A5") if tab.retard > 0 else ("gray10", "gray90"),
            )

            for w in cadre_table.winfo_children():
                w.destroy()
            _grille_mrp(cadre_table, tab, focus)

            for w in cadre_graphe.winfo_children():
                w.destroy()

            fig = Figure(figsize=(8.5, 3.1), dpi=100)
            ax = fig.add_subplot(111)
            xs = list(range(1, res.horizon + 1))
            ax.bar(
                xs,
                tab.receptions_planifiees,
                width=0.45,
                alpha=0.35,
                color="#4C78A8",
                label="Réceptions planifiées",
            )
            ax.plot(
                xs,
                tab.stock_projete,
                marker="o",
                linewidth=2.2,
                color="#1B365D",
                label="Stock projeté",
            )
            ax.axhline(
                art.stock_securite,
                linestyle="--",
                color="#D62728",
                linewidth=1.5,
                label=f"Stock de sécurité ({_fmt(art.stock_securite)})",
            )
            if focus is not None:
                ax.axvspan(focus - 0.5, focus + 0.5, color="#F59E0B", alpha=0.2)
            ax.set_xticks(xs)
            ax.set_xticklabels(semaines)
            ax.set_title(f"{art.code} — Stock projeté et réceptions planifiées")
            ax.set_ylabel("Quantité")
            ax.yaxis.set_major_formatter(lambda v, _p: _fmt(int(v)))
            ax.grid(axis="y", linestyle=":", alpha=0.6)
            ax.legend(loc="upper right", fontsize=8)
            fig.tight_layout()

            canvas = FigureCanvasTkAgg(fig, master=cadre_graphe)
            canvas.draw()
            canvas.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

        combo = ctk.CTkComboBox(
            barre,
            values=options,
            variable=var_choix,
            width=360,
            command=_rafraichir,
        )
        combo.pack(side="left", padx=4, pady=8)
        lbl_info.pack(side="left", padx=14)
        _rafraichir(focus=semaine_focus)

    def ouvrir_tableau(self, code: str, semaine: Optional[int] = None) -> None:
        """Ouvre la vue Tableaux MRP sur un article (et une semaine mise en évidence)."""
        self.focus_tableau = (code, semaine)
        self._changer_vue("tables")

    # ------------------------------------------------------------------
    # Vue 3 : Ordres suggérés & Gantt (F6, B4)
    # ------------------------------------------------------------------

    def _vue_ordres_gantt(self) -> None:
        assert self.resultat is not None
        res = self.resultat

        libelle_comp = f"Ordres suggérés ({len(res.ordres_suggeres)})"
        libelle_pf = f"OF produits finis — PDP ({len(res.ordres_produits_finis)})"

        barre = ctk.CTkFrame(self.conteneur_vue)
        barre.pack(fill="x", padx=12, pady=(10, 6))

        var_source = ctk.StringVar(value=libelle_comp)
        var_type = ctk.StringVar(value="Tous")
        var_statut = ctk.StringVar(value="Tous")
        var_art = ctk.StringVar(value="Tous")

        lbl_note = ctk.CTkLabel(
            self.conteneur_vue,
            text="",
            font=ctk.CTkFont(size=11),
            text_color=("gray35", "gray70"),
        )
        lbl_note.pack(anchor="w", padx=16)

        cadre_table = ctk.CTkFrame(self.conteneur_vue, height=260)
        cadre_table.pack(fill="x", padx=12, pady=4)
        cadre_table.pack_propagate(False)

        cols = [
            "Article",
            "Désignation",
            "Type",
            "Quantité",
            "Sem. lancement",
            "Sem. besoin",
            "Statut",
        ]
        largeurs = {
            "Article": 90,
            "Désignation": 250,
            "Type": 70,
            "Quantité": 110,
            "Sem. lancement": 120,
            "Sem. besoin": 110,
            "Statut": 120,
        }
        tree = _creer_treeview_avec_scroll(
            cadre_table,
            cols,
            largeurs,
            {"Désignation": "w", "Quantité": "e", "Sem. lancement": "e", "Sem. besoin": "e"},
        )

        cadre_legende = ctk.CTkFrame(self.conteneur_vue, fg_color="transparent")
        cadre_legende.pack(fill="x", padx=16, pady=(6, 0))
        for couleur, texte in [
            ("#DC2626", "EN RETARD (lancement avant S1, zone rose)"),
            ("#F59E0B", "À LANCER en S1"),
            ("#22C55E", "PLANIFIÉ"),
            ("#8B5CF6", "OF produit fini (PDP)"),
        ]:
            ctk.CTkLabel(cadre_legende, text="■", text_color=couleur,
                         font=ctk.CTkFont(size=16)).pack(side="left", padx=(0, 3))
            ctk.CTkLabel(cadre_legende, text=texte, font=ctk.CTkFont(size=11)).pack(side="left", padx=(0, 14))
        ctk.CTkLabel(cadre_legende, text="│ ligne rouge = début de l'horizon (S1)",
                     font=ctk.CTkFont(size=11), text_color=("gray35", "gray70")).pack(side="left")

        cadre_gantt = ctk.CTkScrollableFrame(self.conteneur_vue)
        cadre_gantt.pack(fill="both", expand=True, padx=12, pady=(4, 10))

        couleurs = {
            "EN RETARD": "#DC2626",
            "À LANCER": "#F59E0B",
            "PLANIFIÉ": "#22C55E",
            "PF": "#8B5CF6",
        }

        def _filtrer(_val: Optional[str] = None) -> None:
            produits_finis = var_source.get() == libelle_pf
            source = res.ordres_produits_finis if produits_finis else res.ordres_suggeres
            lbl_note.configure(
                text=(
                    "OF des produits finis (articles au PDP) : affichés à part, hors du décompte "
                    "des ordres suggérés."
                    if produits_finis
                    else "Ordres d'achat (OA) et de fabrication (OF) des composants — décompte officiel."
                )
            )
            ordres_filtres = [
                o
                for o in source
                if (var_type.get() == "Tous" or o.type_ordre == var_type.get())
                and (var_statut.get() == "Tous" or o.statut == var_statut.get())
                and (var_art.get() == "Tous" or o.article == var_art.get())
            ]
            lignes = [
                [
                    o.article,
                    o.designation,
                    o.type_ordre,
                    _fmt(o.quantite),
                    f"S{o.semaine_lancement}",
                    f"S{o.semaine_besoin}",
                    o.statut,
                ]
                for o in ordres_filtres
            ]

            def _tag(r: List[Any], i: int) -> str:
                if r[6] == "EN RETARD":
                    return "retard"
                if r[6] == "À LANCER":
                    return "s1"
                return "alt" if i % 2 else ""

            _remplir_treeview(tree, lignes, tag_fn=_tag)

            for w in cadre_gantt.winfo_children():
                w.destroy()
            if not ordres_filtres:
                ctk.CTkLabel(cadre_gantt, text="Aucun ordre pour ce filtre.").pack(pady=20)
                return

            n = len(ordres_filtres)
            hauteur = max(2.6, 0.26 * n + 1.3)
            fig = Figure(figsize=(9.5, hauteur), dpi=100)
            ax = fig.add_subplot(111)
            for idx, o in enumerate(reversed(ordres_filtres)):
                couleur = couleurs["PF"] if produits_finis and o.statut != "EN RETARD" else couleurs.get(o.statut, "#4C78A8")
                duree = max(0.35, o.semaine_besoin - o.semaine_lancement)
                ax.barh(idx, duree, left=o.semaine_lancement, height=0.6, color=couleur)
            ax.set_yticks(range(n))
            ax.set_yticklabels(
                [
                    f"{o.article} ({o.type_ordre} S{o.semaine_besoin}) · {_fmt(o.quantite)}"
                    for o in reversed(ordres_filtres)
                ],
                fontsize=8,
            )
            debut = min(1, min(o.semaine_lancement for o in ordres_filtres))
            ax.set_xlim(debut - 0.2, res.horizon + 0.2)
            ax.set_xticks(range(debut, res.horizon + 1))
            ax.set_xticklabels([f"S{s}" for s in range(debut, res.horizon + 1)], fontsize=8)
            if debut < 1:
                ax.axvspan(debut - 0.2, 1, color="#FDE2E1", alpha=0.6, zorder=0)
            ax.axvline(1, color="#DC2626", linewidth=1.6)
            ax.set_xlabel("Semaine (barre = du lancement à la réception)")
            ax.set_title(f"Diagramme de Gantt — {n} ordre(s)", pad=8)
            ax.grid(axis="x", linestyle=":", alpha=0.6)

            ax.set_ylim(-0.6, n - 0.4)
            ax.tick_params(axis="x", labeltop=True)
            fig.tight_layout()

            canvas = FigureCanvasTkAgg(fig, master=cadre_gantt)
            canvas.draw()
            canvas.get_tk_widget().configure(height=int(hauteur * 100))
            canvas.get_tk_widget().pack(fill="x", expand=True, padx=4, pady=4)

        def _changer_source(_val: Optional[str] = None) -> None:
            source = res.ordres_produits_finis if var_source.get() == libelle_pf else res.ordres_suggeres
            articles = ["Tous", *sorted({o.article for o in source})]
            combo_art.configure(values=articles)
            var_art.set("Tous")
            _filtrer()

        ctk.CTkSegmentedButton(
            barre,
            values=[libelle_comp, libelle_pf],
            variable=var_source,
            command=_changer_source,
        ).pack(side="left", padx=10, pady=8)

        ctk.CTkLabel(barre, text="Type :").pack(side="left", padx=(10, 4))
        ctk.CTkOptionMenu(
            barre, values=["Tous", "OF", "OA"], variable=var_type, command=_filtrer, width=80
        ).pack(side="left", padx=4)

        ctk.CTkLabel(barre, text="Statut :").pack(side="left", padx=(10, 4))
        ctk.CTkOptionMenu(
            barre,
            values=["Tous", "EN RETARD", "À LANCER", "PLANIFIÉ"],
            variable=var_statut,
            command=_filtrer,
            width=120,
        ).pack(side="left", padx=4)

        ctk.CTkLabel(barre, text="Article :").pack(side="left", padx=(10, 4))
        combo_art = ctk.CTkComboBox(
            barre,
            values=["Tous", *sorted({o.article for o in res.ordres_suggeres})],
            variable=var_art,
            command=_filtrer,
            width=110,
        )
        combo_art.pack(side="left", padx=4)

        _filtrer()

    # ------------------------------------------------------------------
    # Vue 4 : Alertes & Pegging (F7, B1)
    # ------------------------------------------------------------------

    def _vue_alertes_pegging(self) -> None:
        assert self.resultat is not None
        res = self.resultat

        # Panneau haut : Alertes
        cadre_al = ctk.CTkFrame(self.conteneur_vue, height=250)
        cadre_al.pack(fill="x", padx=12, pady=(10, 6))
        cadre_al.pack_propagate(False)

        ctk.CTkLabel(
            cadre_al,
            text=f"Alertes métier détectées ({len(res.alertes)})",
            font=ctk.CTkFont(size=15, weight="bold"),
        ).pack(anchor="w", padx=10, pady=(8, 0))
        ctk.CTkLabel(
            cadre_al,
            text="Double-cliquez sur une alerte pour ouvrir le tableau MRP de l'article à la semaine concernée.",
            font=ctk.CTkFont(size=11),
            text_color=("gray35", "gray70"),
        ).pack(anchor="w", padx=10, pady=(0, 4))

        cols_al = ["Article", "Type", "Semaine", "Sévérité", "Message"]
        tree_al = _creer_treeview_avec_scroll(
            cadre_al,
            cols_al,
            {"Article": 85, "Type": 130, "Semaine": 80, "Sévérité": 110, "Message": 520},
            {"Message": "w"},
        )
        lignes_al = [
            [
                a.article,
                a.type_alerte,
                f"S{a.semaine}" if a.semaine is not None else "Retard",
                a.severite,
                a.message,
            ]
            for a in res.alertes
        ]
        _remplir_treeview(
            tree_al,
            lignes_al,
            tag_fn=lambda r, i: "retard" if r[3] == "CRITIQUE" else "s1",
        )

        def _ouvrir_alerte(_event: Any = None) -> None:
            selection = tree_al.selection()
            if not selection:
                return
            alerte = res.alertes[tree_al.index(selection[0])]
            self.ouvrir_tableau(alerte.article, alerte.semaine)

        tree_al.bind("<Double-1>", _ouvrir_alerte)
        tree_al.bind("<Return>", _ouvrir_alerte)

        # Panneau bas : Pegging (B1)
        cadre_peg = ctk.CTkFrame(self.conteneur_vue)
        cadre_peg.pack(fill="both", expand=True, padx=12, pady=(4, 10))

        barre_peg = ctk.CTkFrame(cadre_peg, fg_color="transparent")
        barre_peg.pack(fill="x", padx=10, pady=(8, 2))

        ctk.CTkLabel(
            barre_peg,
            text="Traçabilité des besoins — Pegging (B1) | Composant :",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).pack(side="left", padx=(0, 10))

        composants = [c for c in res.ordre_calcul if not res.tableaux[c].est_au_pdp]
        cols_peg = ["Composant", "Semaine", "Parent", "Lancement parent", "Coeff.", "Besoin généré"]
        tree_peg = _creer_treeview_avec_scroll(cadre_peg, cols_peg)

        if composants:
            var_comp = ctk.StringVar(value=composants[0])

            def _maj_pegging(_val: Optional[str] = None) -> None:
                lignes_p = calculer_pegging(res, var_comp.get())
                rows = [
                    [
                        p["composant"],
                        f"S{p['semaine']}",
                        p["parent"],
                        p["lancement_parent"],
                        p["coefficient"],
                        p["besoin_genere"],
                    ]
                    for p in lignes_p
                ]
                _remplir_treeview(tree_peg, rows)

            ctk.CTkComboBox(
                barre_peg, values=composants, variable=var_comp, command=_maj_pegging, width=160
            ).pack(side="left")
            _maj_pegging()

    # ------------------------------------------------------------------
    # Vue 5 : Simulation paramétrique & Coûts / Wilson (B2, B3)
    # ------------------------------------------------------------------

    def _vue_simulation_couts(self) -> None:
        assert self.resultat is not None and self.donnees is not None
        res = self.resultat
        donnees = self.donnees

        articles_sim = [c for c in res.ordre_calcul if not res.tableaux[c].est_au_pdp]

        # Section B2 : Simulation
        cadre_sim = ctk.CTkFrame(self.conteneur_vue)
        cadre_sim.pack(fill="x", padx=12, pady=(10, 6))

        ctk.CTkLabel(
            cadre_sim,
            text="Simulation paramétrique comparative (B2)",
            font=ctk.CTkFont(size=15, weight="bold"),
        ).pack(anchor="w", padx=12, pady=(8, 4))

        ligne_ctrl = ctk.CTkFrame(cadre_sim, fg_color="transparent")
        ligne_ctrl.pack(fill="x", padx=12, pady=4)

        lbl_delta = ctk.CTkLabel(
            cadre_sim,
            text="Modifiez un paramètre ci-dessus puis cliquez sur Simuler.",
            font=ctk.CTkFont(size=12, weight="bold"),
        )
        lbl_delta.pack(anchor="w", padx=12, pady=(4, 8))

        if articles_sim:
            var_art = ctk.StringVar(value=articles_sim[0])
            var_delai = ctk.StringVar(value=str(donnees.articles[articles_sim[0]].delai_semaines))
            var_regle = ctk.StringVar(value=donnees.articles[articles_sim[0]].regle_lot)
            var_param = ctk.StringVar(value=str(donnees.articles[articles_sim[0]].param_lot))
            var_ss = ctk.StringVar(value=str(donnees.articles[articles_sim[0]].stock_securite))

            def _charger_defauts_art(_val: Optional[str] = None) -> None:
                a = donnees.articles[var_art.get()]
                var_delai.set(str(a.delai_semaines))
                var_regle.set(a.regle_lot)
                var_param.set(str(a.param_lot))
                var_ss.set(str(a.stock_securite))

            def _lancer_simulation() -> None:
                try:
                    code = var_art.get()
                    d = int(var_delai.get())
                    r = var_regle.get()
                    p = int(float(var_param.get())) if r == "POQ" else float(var_param.get())
                    ss = float(var_ss.get())
                    if d < 0 or ss < 0 or (r != "LFL" and p <= 0):
                        raise ValueError("Paramètres numériques invalides.")
                    res_sim = simuler_variante(
                        donnees,
                        code,
                        delai_semaines=d,
                        regle_lot=r,
                        param_lot=int(p) if p.is_integer() else p,  # type: ignore[union-attr]
                        stock_securite=int(ss) if ss.is_integer() else ss,
                    )
                    d_ord = len(res_sim.ordres_suggeres) - len(res.ordres_suggeres)
                    d_al = len(res_sim.alertes) - len(res.alertes)
                    ret_ref = sum(t.retard for t in res.tableaux.values())
                    ret_sim = sum(t.retard for t in res_sim.tableaux.values())
                    lbl_delta.configure(
                        text=(
                            f"Résultat simulation ({code}) : "
                            f"Ordres = {len(res_sim.ordres_suggeres)} ({d_ord:+d}) | "
                            f"Alertes = {len(res_sim.alertes)} ({d_al:+d}) | "
                            f"Retard total = {ret_sim} ({ret_sim - ret_ref:+})"
                        )
                    )
                except Exception as exc:
                    messagebox.showerror("Paramètres de simulation invalides", str(exc))

            ctk.CTkLabel(ligne_ctrl, text="Article :").pack(side="left", padx=(0, 4))
            ctk.CTkComboBox(
                ligne_ctrl, values=articles_sim, variable=var_art, command=_charger_defauts_art, width=110
            ).pack(side="left", padx=(0, 10))

            ctk.CTkLabel(ligne_ctrl, text="Délai :").pack(side="left", padx=(0, 4))
            ctk.CTkEntry(ligne_ctrl, textvariable=var_delai, width=55).pack(side="left", padx=(0, 10))

            ctk.CTkLabel(ligne_ctrl, text="Règle :").pack(side="left", padx=(0, 4))
            ctk.CTkOptionMenu(
                ligne_ctrl, values=["LFL", "MIN", "MULT", "POQ"], variable=var_regle, width=85
            ).pack(side="left", padx=(0, 10))

            ctk.CTkLabel(ligne_ctrl, text="Param. :").pack(side="left", padx=(0, 4))
            ctk.CTkEntry(ligne_ctrl, textvariable=var_param, width=65).pack(side="left", padx=(0, 10))

            ctk.CTkLabel(ligne_ctrl, text="SS :").pack(side="left", padx=(0, 4))
            ctk.CTkEntry(ligne_ctrl, textvariable=var_ss, width=65).pack(side="left", padx=(0, 12))

            ctk.CTkButton(
                ligne_ctrl, text="▶ Simuler", command=_lancer_simulation, width=100
            ).pack(side="left")

        # Section B3 : Coûts & Wilson
        cadre_cout = ctk.CTkFrame(self.conteneur_vue)
        cadre_cout.pack(fill="both", expand=True, padx=12, pady=(4, 10))

        barre_c = ctk.CTkFrame(cadre_cout, fg_color="transparent")
        barre_c.pack(fill="x", padx=12, pady=(8, 4))

        ctk.CTkLabel(
            barre_c,
            text="Coûts de passation / possession & Quantité économique de Wilson (B3)",
            font=ctk.CTkFont(size=15, weight="bold"),
        ).pack(side="left")

        var_taux = ctk.IntVar(value=20)
        lbl_taux = ctk.CTkLabel(barre_c, text="Taux possession : 20 %")
        lbl_taux.pack(side="right", padx=8)

        cols_c = [
            "Code",
            "Règle",
            "Ordres",
            "Demande",
            "Stock moy.",
            "Passation",
            "Possession",
            "Total",
            "Wilson QEC",
        ]
        tree_c = _creer_treeview_avec_scroll(cadre_cout, cols_c)

        def _maj_couts(_val: Optional[float] = None) -> None:
            t = var_taux.get()
            lbl_taux.configure(text=f"Taux possession : {t} %")
            lignes = calculer_couts_et_wilson(res, t / 100.0)
            rows = [
                [
                    c["code"],
                    c["regle_lot"],
                    c["nb_ordres"],
                    c["demande_horizon"],
                    c["stock_moyen"],
                    c["cout_passation"],
                    c["cout_possession"],
                    c["cout_total"],
                    c["wilson_qec"],
                ]
                for c in lignes
            ]
            _remplir_treeview(tree_c, rows)

        slider = ctk.CTkSlider(
            barre_c, from_=5, to=50, number_of_steps=45, variable=var_taux, command=_maj_couts, width=180
        )
        slider.pack(side="right", padx=8)
        _maj_couts()

    # ------------------------------------------------------------------
    # Vue 6 : Nomenclature & Charge des postes (B4, B6)
    # ------------------------------------------------------------------

    def _vue_nomenclature_charge(self) -> None:
        assert self.resultat is not None and self.donnees is not None
        res = self.resultat
        donnees = self.donnees

        self.conteneur_vue.grid_columnconfigure(0, weight=1)
        self.conteneur_vue.grid_columnconfigure(1, weight=1)
        self.conteneur_vue.grid_rowconfigure(0, weight=1)

        # Gauche : Arborescence
        cadre_g = ctk.CTkFrame(self.conteneur_vue)
        cadre_g.grid(row=0, column=0, sticky="nsew", padx=(10, 5), pady=10)

        ctk.CTkLabel(
            cadre_g,
            text="Arborescence de la nomenclature (B4)",
            font=ctk.CTkFont(size=15, weight="bold"),
        ).pack(anchor="w", padx=12, pady=(10, 6))

        txt_arb = ctk.CTkTextbox(cadre_g, font=("Consolas", 11))
        txt_arb.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        txt_arb.insert("1.0", self._texte_arborescence(donnees, res.niveaux))
        txt_arb.configure(state="disabled")

        # Droite : Charge des postes (B6)
        cadre_d = ctk.CTkFrame(self.conteneur_vue)
        cadre_d.grid(row=0, column=1, sticky="nsew", padx=(5, 10), pady=10)

        ctk.CTkLabel(
            cadre_d,
            text="Charge hebdomadaire des postes OF (B6)",
            font=ctk.CTkFont(size=15, weight="bold"),
        ).pack(anchor="w", padx=12, pady=(10, 6))

        articles_of = [
            c for c in res.ordre_calcul if res.tableaux[c].article.type in ("PF", "FAB")
        ]
        ctrl_chg = ctk.CTkFrame(cadre_d, fg_color="transparent")
        ctrl_chg.pack(fill="x", padx=10, pady=4)

        var_cap = ctk.StringVar(value="800")
        ctk.CTkLabel(ctrl_chg, text="Capacité (h/sem) :").pack(side="left", padx=(0, 4))
        ctk.CTkEntry(ctrl_chg, textvariable=var_cap, width=70).pack(side="left", padx=(0, 10))

        vars_tps: Dict[str, ctk.StringVar] = {}
        cadre_tps = ctk.CTkFrame(cadre_d, fg_color="transparent")
        cadre_tps.pack(fill="x", padx=10, pady=2)
        for code in articles_of:
            defaut = "1.0" if res.tableaux[code].article.type == "PF" else "0.5"
            v = ctk.StringVar(value=defaut)
            vars_tps[code] = v
            ctk.CTkLabel(cadre_tps, text=f"{code} (h):").pack(side="left", padx=(0, 3))
            ctk.CTkEntry(cadre_tps, textvariable=v, width=48).pack(side="left", padx=(0, 8))

        cadre_fig = ctk.CTkFrame(cadre_d)
        cadre_fig.pack(fill="both", expand=True, padx=10, pady=6)

        def _maj_charge() -> None:
            try:
                cap = float(var_cap.get())
                tps = {c: float(v.get()) for c, v in vars_tps.items()}
                lignes = calculer_charge_postes(res, tps, cap)
            except ValueError:
                messagebox.showerror("Erreur", "Temps et capacité doivent être numériques.")
                return

            for w in cadre_fig.winfo_children():
                w.destroy()

            fig = Figure(figsize=(5.5, 3.6), dpi=100)
            ax = fig.add_subplot(111)
            sems = [r["semaine"] for r in lignes]
            charges = [r["charge_heures"] for r in lignes]
            couleurs = ["#D62728" if r["surcharge"] else "#2CA02C" for r in lignes]
            ax.bar(sems, charges, color=couleurs, alpha=0.85)
            ax.axhline(cap, color="#1B365D", linestyle="--", linewidth=1.6, label=f"Capacité ({cap} h)")
            ax.set_title("Charge hebdomadaire OF vs Capacité")
            ax.set_ylabel("Heures")
            ax.tick_params(axis="x", labelsize=8)
            ax.legend(fontsize=8)
            ax.grid(axis="y", linestyle=":", alpha=0.6)
            fig.tight_layout()

            canvas = FigureCanvasTkAgg(fig, master=cadre_fig)
            canvas.draw()
            canvas.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)

        ctk.CTkButton(ctrl_chg, text="Calculer charge", command=_maj_charge, width=120).pack(
            side="left"
        )
        _maj_charge()

    def _texte_arborescence(self, donnees: DonneesMRP, niveaux: Dict[str, int]) -> str:
        enfants: Dict[str, List[Tuple[str, float]]] = {c: [] for c in donnees.articles}
        a_parent = set()
        for lien in donnees.nomenclature:
            enfants[lien.parent].append((lien.composant, lien.quantite))
            a_parent.add(lien.composant)
        racines = sorted(c for c in donnees.articles if c not in a_parent)
        lignes: List[str] = []

        def _visiter(code: str, pref: str, dernier: bool, qte: Optional[float]) -> None:
            art = donnees.articles[code]
            marq = "└── " if dernier else "├── "
            coeff = f" (×{qte})" if qte is not None else ""
            info = f"{code}{coeff} — {art.designation} [{art.type}, LLC={niveaux[code]}, délai={art.delai_semaines}s]"
            lignes.append((pref + marq + info) if qte is not None else info)
            npref = (pref + ("    " if dernier else "│   ")) if qte is not None else ""
            fils = sorted(enfants[code], key=lambda x: x[0])
            for i, (comp, q) in enumerate(fils):
                _visiter(comp, npref, i == len(fils) - 1, q)

        for r in racines:
            _visiter(r, "", True, None)
            lignes.append("")
        return "\n".join(lignes)

    # ------------------------------------------------------------------
    # Vue 7 : Édition contrôlée (B5) & Exports (F8)
    # ------------------------------------------------------------------

    def _vue_edition_export(self) -> None:
        assert self.resultat is not None and self.donnees is not None
        res = self.resultat
        donnees = self.donnees

        # Bloc Exports F8
        cadre_exp = ctk.CTkFrame(self.conteneur_vue)
        cadre_exp.pack(fill="x", padx=12, pady=(10, 8))

        ctk.CTkLabel(
            cadre_exp,
            text="Exports des résultats (F8)",
            font=ctk.CTkFont(size=15, weight="bold"),
        ).pack(anchor="w", padx=12, pady=(8, 6))

        ligne_btn = ctk.CTkFrame(cadre_exp, fg_color="transparent")
        ligne_btn.pack(fill="x", padx=12, pady=(0, 10))

        ctk.CTkButton(
            ligne_btn,
            text="📥 Excel multi-feuilles (.xlsx)",
            command=self._exporter_excel_dialogue,
            fg_color="#1B365D",
        ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            ligne_btn,
            text="📥 Tableaux MRP (.csv)",
            command=lambda: self._exporter_csv_dialogue(
                exporter_tableaux_mrp_csv(res), "tableaux_mrp.csv"
            ),
        ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            ligne_btn,
            text="📥 Ordres suggérés (.csv)",
            command=lambda: self._exporter_csv_dialogue(
                exporter_ordres_csv(res), "ordres_suggeres.csv"
            ),
        ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            ligne_btn,
            text="📥 Alertes (.csv)",
            command=lambda: self._exporter_csv_dialogue(
                exporter_alertes_csv(res), "alertes_mrp.csv"
            ),
        ).pack(side="left")

        # Bloc Édition contrôlée B5
        cadre_ed = ctk.CTkFrame(self.conteneur_vue)
        cadre_ed.pack(fill="both", expand=True, padx=12, pady=(4, 10))

        ctk.CTkLabel(
            cadre_ed,
            text="Édition contrôlée d'un article (B5 — revalidation complète F1)",
            font=ctk.CTkFont(size=15, weight="bold"),
        ).pack(anchor="w", padx=12, pady=(10, 6))

        codes = list(donnees.articles.keys())
        var_code = ctk.StringVar(value=codes[0])
        champs: Dict[str, ctk.StringVar] = {
            "designation": ctk.StringVar(),
            "type": ctk.StringVar(),
            "delai_semaines": ctk.StringVar(),
            "stock_initial": ctk.StringVar(),
            "stock_securite": ctk.StringVar(),
            "regle_lot": ctk.StringVar(),
            "param_lot": ctk.StringVar(),
            "cout_unitaire": ctk.StringVar(),
            "cout_commande": ctk.StringVar(),
            "allocation_max_semaine": ctk.StringVar(),
        }

        def _remplir_champs(_val: Optional[str] = None) -> None:
            a = donnees.articles[var_code.get()]
            champs["designation"].set(a.designation)
            champs["type"].set(a.type)
            champs["delai_semaines"].set(str(a.delai_semaines))
            champs["stock_initial"].set(str(a.stock_initial))
            champs["stock_securite"].set(str(a.stock_securite))
            champs["regle_lot"].set(a.regle_lot)
            champs["param_lot"].set(str(a.param_lot))
            champs["cout_unitaire"].set(str(a.cout_unitaire))
            champs["cout_commande"].set(str(a.cout_commande))
            champs["allocation_max_semaine"].set(str(a.allocation_max_semaine))

        grille = ctk.CTkFrame(cadre_ed, fg_color="transparent")
        grille.pack(fill="x", padx=12, pady=6)

        ctk.CTkLabel(grille, text="Article :").grid(row=0, column=0, sticky="w", padx=6, pady=6)
        ctk.CTkComboBox(
            grille, values=codes, variable=var_code, command=_remplir_champs, width=150
        ).grid(row=0, column=1, sticky="w", padx=6, pady=6)

        config_champs = [
            ("Désignation", "designation", 0, 2, 240),
            ("Type (PF/FAB/ACHAT)", "type", 1, 0, 110),
            ("Délai (sem.)", "delai_semaines", 1, 2, 90),
            ("Stock initial", "stock_initial", 2, 0, 110),
            ("Stock sécurité", "stock_securite", 2, 2, 110),
            ("Règle (LFL/MIN/MULT/POQ)", "regle_lot", 3, 0, 110),
            ("Param. lot", "param_lot", 3, 2, 110),
            ("Coût unitaire", "cout_unitaire", 4, 0, 110),
            ("Coût commande", "cout_commande", 4, 2, 110),
            ("Allocation max/sem", "allocation_max_semaine", 5, 0, 110),
        ]
        for lbl, cle, r, c, w in config_champs:
            ctk.CTkLabel(grille, text=f"{lbl} :").grid(row=r, column=c, sticky="w", padx=6, pady=5)
            ctk.CTkEntry(grille, textvariable=champs[cle], width=w).grid(
                row=r, column=c + 1, sticky="w", padx=6, pady=5
            )

        _remplir_champs()

        def _valider_et_appliquer() -> None:
            try:
                art_csv = self._serialiser_articles_modifies(
                    donnees, var_code.get(), {k: v.get() for k, v in champs.items()}
                )
                nom_csv = self._serialiser_nomenclature(donnees)
                pdp_csv = self._serialiser_calendrier(donnees.pdp)
                rec_csv = (
                    self._serialiser_calendrier(donnees.receptions)
                    if donnees.receptions
                    else None
                )
                nouvelles = valider_et_charger_depuis_textes(
                    articles_csv=art_csv,
                    nomenclature_csv=nom_csv,
                    pdp_csv=pdp_csv,
                    receptions_csv=rec_csv,
                )
                self._appliquer_donnees(nouvelles, f"{self.nom_jeu} (édité)")
                messagebox.showinfo("Succès", "Modification validée et plan MRP recalculé.")
            except MRPValidationError as exc:
                self._afficher_banniere(f"Contrôle bloquant : {exc}", erreur=True)
                messagebox.showerror("Contrôle bloquant (F1)", str(exc))

        ctk.CTkButton(
            cadre_ed,
            text="✅ Valider via contrôle F1 et recalculer",
            command=_valider_et_appliquer,
            fg_color="#2E7D32",
            height=36,
        ).pack(anchor="w", padx=18, pady=12)

    @staticmethod
    def _serialiser_articles_modifies(
        donnees: DonneesMRP, code_cible: str, maj: Dict[str, str]
    ) -> str:
        tampon = io.StringIO()
        writer = csv.writer(tampon, delimiter=";", lineterminator="\n")
        writer.writerow(
            [
                "code",
                "designation",
                "type",
                "delai_semaines",
                "stock_initial",
                "stock_securite",
                "regle_lot",
                "param_lot",
                "cout_unitaire",
                "cout_commande",
                "allocation_max_semaine",
            ]
        )
        for code, a in donnees.articles.items():
            if code == code_cible:
                writer.writerow(
                    [
                        code,
                        maj["designation"],
                        maj["type"],
                        maj["delai_semaines"],
                        maj["stock_initial"],
                        maj["stock_securite"],
                        maj["regle_lot"],
                        maj["param_lot"],
                        maj["cout_unitaire"],
                        maj["cout_commande"],
                        maj["allocation_max_semaine"],
                    ]
                )
            else:
                writer.writerow(
                    [
                        a.code,
                        a.designation,
                        a.type,
                        a.delai_semaines,
                        a.stock_initial,
                        a.stock_securite,
                        a.regle_lot,
                        a.param_lot,
                        a.cout_unitaire,
                        a.cout_commande,
                        a.allocation_max_semaine,
                    ]
                )
        return tampon.getvalue()

    @staticmethod
    def _serialiser_nomenclature(donnees: DonneesMRP) -> str:
        tampon = io.StringIO()
        writer = csv.writer(tampon, delimiter=";", lineterminator="\n")
        writer.writerow(["parent", "composant", "quantite"])
        for lien in donnees.nomenclature:
            writer.writerow([lien.parent, lien.composant, lien.quantite])
        return tampon.getvalue()

    @staticmethod
    def _serialiser_calendrier(cal: Dict[str, Dict[int, Any]]) -> str:
        tampon = io.StringIO()
        writer = csv.writer(tampon, delimiter=";", lineterminator="\n")
        writer.writerow(["article", "semaine", "quantite"])
        for art, sems in cal.items():
            for sem, qte in sorted(sems.items()):
                writer.writerow([art, sem, qte])
        return tampon.getvalue()

    # ------------------------------------------------------------------
    # Dialogues d'export
    # ------------------------------------------------------------------

    def _exporter_excel_dialogue(self) -> None:
        if self.resultat is None:
            return
        chemin = filedialog.asksaveasfilename(
            title="Enregistrer le classeur Excel MRP",
            defaultextension=".xlsx",
            initialfile="resultat_mrp_ecocycle.xlsx",
            filetypes=[("Classeur Excel", "*.xlsx")],
        )
        if chemin:
            Path(chemin).write_bytes(exporter_excel_multisheets(self.resultat))
            messagebox.showinfo("Export terminé", f"Fichier enregistré :\n{chemin}")

    def _exporter_csv_dialogue(self, contenu: bytes, nom_defaut: str) -> None:
        chemin = filedialog.asksaveasfilename(
            title="Enregistrer le fichier CSV",
            defaultextension=".csv",
            initialfile=nom_defaut,
            filetypes=[("CSV UTF-8", "*.csv")],
        )
        if chemin:
            Path(chemin).write_bytes(contenu)
            messagebox.showinfo("Export terminé", f"Fichier enregistré :\n{chemin}")


def main() -> None:
    """Point d'entrée du logiciel de bureau Mini-MRP."""
    app = MiniMRPApp()
    app.mainloop()


if __name__ == "__main__":
    main()
