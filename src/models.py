"""Modèles de données et exceptions métier du moteur mini-MRP ÉCOCYCLE.

Ce module définit exclusivement des structures de données typées (dataclasses)
sans aucune dépendance à l'interface graphique.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Optional, Union

Nombre = Union[int, float]

TYPES_ARTICLE_VALIDES = ("PF", "FAB", "ACHAT")
REGLES_LOT_VALIDES = ("LFL", "MIN", "MULT", "POQ")


class MRPValidationError(Exception):
    """Exception bloquante levée lors du contrôle des données d'entrée (F1).

    Chaque erreur indique systématiquement le nom du fichier concerné
    ainsi que le numéro de ligne (1 = en-tête, >= 2 = données, ou None si structure globale).
    """

    def __init__(
        self,
        fichier: str,
        ligne: Optional[int],
        message: str,
    ) -> None:
        self.fichier = fichier
        self.ligne = ligne
        self.detail = message
        if ligne is not None:
            texte = f"[{fichier} - ligne {ligne}] {message}"
        else:
            texte = f"[{fichier}] {message}"
        super().__init__(texte)


@dataclass(frozen=True)
class Article:
    """Représente un article du référentiel (produit fini, fabriqué ou acheté)."""

    code: str
    designation: str
    type: str  # "PF", "FAB" ou "ACHAT"
    delai_semaines: int
    stock_initial: Nombre
    stock_securite: Nombre
    regle_lot: str  # "LFL", "MIN", "MULT" ou "POQ"
    param_lot: Nombre
    cout_unitaire: float
    cout_commande: float
    allocation_max_semaine: Nombre


@dataclass(frozen=True)
class LienNomenclature:
    """Représente un lien père-composant dans la nomenclature multi-niveaux."""

    parent: str
    composant: str
    quantite: Nombre
    ligne_source: int = 0


@dataclass
class DonneesMRP:
    """Jeu de données validé prêt pour l'exécution du moteur MRP."""

    articles: Dict[str, Article]
    nomenclature: List[LienNomenclature]
    pdp: Dict[str, Dict[int, Nombre]]
    receptions: Dict[str, Dict[int, Nombre]]
    horizon: int


@dataclass
class TableauArticleMRP:
    """Tableau MRP hebdomadaire calculé pour un article sur les semaines 1..H."""

    article: Article
    niveau: int
    horizon: int
    est_au_pdp: bool
    besoins_bruts: List[Nombre]
    receptions_programmees: List[Nombre]
    stock_avant_ordre: List[Nombre]
    stock_projete: List[Nombre]
    besoins_nets: List[Nombre]
    receptions_planifiees: List[Nombre]
    lancements_planifies: List[Nombre]
    retard: Nombre = 0

    def pour_semaine(self, semaine: int, attribut: str) -> Nombre:
        """Retourne la valeur d'une ligne du tableau pour une semaine (1..H)."""
        if not 1 <= semaine <= self.horizon:
            raise IndexError(f"Semaine {semaine} hors horizon [1, {self.horizon}]")
        serie: List[Nombre] = getattr(self, attribut)
        return serie[semaine - 1]


@dataclass(frozen=True)
class OrdreSuggere:
    """Ordre de fabrication (OF) ou d'achat (OA) généré par le calcul MRP (F6)."""

    article: str
    designation: str
    type_ordre: str  # "OF" ou "OA"
    quantite: Nombre
    semaine_lancement: int
    semaine_besoin: int
    statut: str  # "EN RETARD", "À LANCER", "PLANIFIÉ"


@dataclass(frozen=True)
class Alerte:
    """Alerte métier détectée lors du calcul MRP (F7)."""

    article: str
    type_alerte: str  # "RETARD", "ALLOCATION", "STOCK_SECURITE"
    semaine: Optional[int]
    severite: str  # "CRITIQUE", "AVERTISSEMENT"
    message: str
    valeur: Nombre
    seuil: Nombre


@dataclass
class ResultatMRP:
    """Résultat complet d'une exécution MRP, prêt pour l'affichage et l'export."""

    horizon: int
    niveaux: Dict[str, int]
    ordre_calcul: List[str]
    tableaux: Dict[str, TableauArticleMRP]
    ordres_suggeres: List[OrdreSuggere]
    alertes: List[Alerte]
    donnees: Optional[DonneesMRP] = field(default=None, repr=False)
    # OF des produits finis (articles au PDP) : affichés à part, hors du décompte
    # des ordres suggérés (68 sur ÉCOCYCLE = ordres des composants uniquement).
    ordres_produits_finis: List[OrdreSuggere] = field(default_factory=list)
    # Avertissements non bloquants (ex. article au PDP qui est aussi composant).
    avertissements: List[str] = field(default_factory=list)
