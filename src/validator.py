"""Validation et chargement des fichiers CSV d'entrée du mini-MRP (F1).

Ce module lit les 4 fichiers CSV encodés en UTF-8 (séparateur ';') et effectue
tous les contrôles bloquants en levant `MRPValidationError` avec le nom du
fichier et le numéro de ligne exact en cas d'anomalie.
"""

from __future__ import annotations

import csv
import io
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple, Union

from .models import (
    Article,
    DonneesMRP,
    LienNomenclature,
    MRPValidationError,
    Nombre,
    REGLES_LOT_VALIDES,
    TYPES_ARTICLE_VALIDES,
)

COLONNES_ARTICLES = (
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
)
COLONNES_NOMENCLATURE = ("parent", "composant", "quantite")
COLONNES_PDP = ("article", "semaine", "quantite")
COLONNES_RECEPTIONS = ("article", "semaine", "quantite")


def _decoder_contenu(source: Union[bytes, str], fichier: str) -> str:
    """Décode un contenu texte ou binaire en UTF-8 (avec ou sans BOM)."""
    if isinstance(source, str):
        return source.lstrip("\ufeff")
    try:
        return source.decode("utf-8-sig")
    except UnicodeDecodeError:
        # Tolérance : un CSV réenregistré par Excel sous Windows est souvent en
        # cp1252 (ANSI). On le relit dans cet encodage plutôt que de bloquer.
        try:
            return source.decode("cp1252")
        except UnicodeDecodeError as exc:
            raise MRPValidationError(
                fichier,
                None,
                f"Encodage invalide : le fichier doit être encodé en UTF-8 ({exc}).",
            ) from exc


def _lire_lignes_csv(
    texte: str,
    fichier: str,
    colonnes_attendues: Tuple[str, ...],
) -> Iterable[Tuple[int, Dict[str, str]]]:
    """Lit un CSV séparé par ';' et valide la présence de toutes les colonnes."""
    if not texte.strip():
        raise MRPValidationError(fichier, 1, "Le fichier est vide ou ne contient pas d'en-tête.")

    flux = io.StringIO(texte)
    lecteur = csv.reader(flux, delimiter=";")

    try:
        entete_brute = next(lecteur)
    except StopIteration as exc:
        raise MRPValidationError(fichier, 1, "Ligne d'en-tête manquante.") from exc

    entete = [col.strip() for col in entete_brute]
    manquantes = [col for col in colonnes_attendues if col not in entete]
    if manquantes:
        raise MRPValidationError(
            fichier,
            1,
            f"Colonnes obligatoires manquantes : {', '.join(manquantes)} "
            f"(séparateur attendu : ';').",
        )

    for num_ligne, valeurs in enumerate(lecteur, start=2):
        # Ignorer les lignes totalement vides en fin de fichier
        if not valeurs or all(not cell.strip() for cell in valeurs):
            continue
        if len(valeurs) != len(entete):
            raise MRPValidationError(
                fichier,
                num_ligne,
                f"Nombre de colonnes incorrect ({len(valeurs)} au lieu de {len(entete)}).",
            )
        yield num_ligne, {
            col: val.strip() for col, val in zip(entete, valeurs)
        }


def _parser_entier(
    valeur_str: str,
    champ: str,
    fichier: str,
    ligne: int,
    minimum: Optional[int] = None,
) -> int:
    """Convertit une chaîne en entier avec contrôle de borne inférieure."""
    if valeur_str == "":
        raise MRPValidationError(fichier, ligne, f"Valeur manquante pour '{champ}'.")
    try:
        # Refuse les flottants écrits avec point ou virgule pour les champs entiers
        # "2" et "2.0" sont acceptés ; "2.5" est refusé
        valeur_float = float(valeur_str.replace(",", "."))
        if not valeur_float.is_integer():
            raise ValueError
        valeur = int(valeur_float)
    except ValueError as exc:
        raise MRPValidationError(
            fichier,
            ligne,
            f"Valeur entière attendue pour '{champ}', reçu '{valeur_str}'.",
        ) from exc

    if minimum is not None and valeur < minimum:
        raise MRPValidationError(
            fichier,
            ligne,
            f"Valeur invalide pour '{champ}' ({valeur}) : doit être >= {minimum}.",
        )
    return valeur


def _parser_nombre(
    valeur_str: str,
    champ: str,
    fichier: str,
    ligne: int,
    minimum: Optional[float] = None,
    strictement_positif: bool = False,
) -> Nombre:
    """Convertit une chaîne en nombre (int si exact, sinon float) avec contrôles."""
    if valeur_str == "":
        raise MRPValidationError(fichier, ligne, f"Valeur manquante pour '{champ}'.")
    try:
        normalise = valeur_str.replace(",", ".")
        val = float(normalise)
    except ValueError as exc:
        raise MRPValidationError(
            fichier,
            ligne,
            f"Valeur numérique attendue pour '{champ}', reçu '{valeur_str}'.",
        ) from exc

    if val != val or val in (float("inf"), float("-inf")):
        raise MRPValidationError(
            fichier,
            ligne,
            f"Valeur numérique non finie pour '{champ}' : '{valeur_str}'.",
        )

    if strictement_positif and val <= 0:
        raise MRPValidationError(
            fichier,
            ligne,
            f"Valeur invalide pour '{champ}' ({valeur_str}) : doit être > 0.",
        )
    if minimum is not None and val < minimum:
        raise MRPValidationError(
            fichier,
            ligne,
            f"Valeur invalide pour '{champ}' ({valeur_str}) : doit être >= {minimum}.",
        )

    if val.is_integer():
        return int(val)
    return val


def _parser_articles(texte: str, fichier: str = "articles.csv") -> Dict[str, Article]:
    """Parse et valide le fichier articles.csv."""
    articles: Dict[str, Article] = {}
    for num_ligne, row in _lire_lignes_csv(texte, fichier, COLONNES_ARTICLES):
        code = row["code"]
        if not code:
            raise MRPValidationError(fichier, num_ligne, "Le code article est vide.")
        if code in articles:
            raise MRPValidationError(
                fichier, num_ligne, f"Code article en double : '{code}'."
            )

        designation = row["designation"]
        if not designation:
            raise MRPValidationError(
                fichier, num_ligne, f"Désignation manquante pour l'article '{code}'."
            )

        type_art = row["type"].upper()
        if type_art not in TYPES_ARTICLE_VALIDES:
            raise MRPValidationError(
                fichier,
                num_ligne,
                f"Type d'article inconnu '{row['type']}' pour '{code}'. "
                f"Valeurs autorisées : {', '.join(TYPES_ARTICLE_VALIDES)}.",
            )

        delai = _parser_entier(
            row["delai_semaines"], "delai_semaines", fichier, num_ligne, minimum=0
        )
        stock_initial = _parser_nombre(
            row["stock_initial"], "stock_initial", fichier, num_ligne, minimum=0
        )
        stock_securite = _parser_nombre(
            row["stock_securite"], "stock_securite", fichier, num_ligne, minimum=0
        )

        regle_lot = row["regle_lot"].upper()
        if regle_lot not in REGLES_LOT_VALIDES:
            raise MRPValidationError(
                fichier,
                num_ligne,
                f"Règle de lot inconnue '{row['regle_lot']}' pour '{code}'. "
                f"Valeurs autorisées : {', '.join(REGLES_LOT_VALIDES)}.",
            )

        if regle_lot == "LFL":
            param_lot: Nombre = (
                0
                if row["param_lot"] == ""
                else _parser_nombre(
                    row["param_lot"], "param_lot", fichier, num_ligne, minimum=0
                )
            )
        elif regle_lot == "POQ":
            if row["param_lot"] == "":
                raise MRPValidationError(
                    fichier,
                    num_ligne,
                    f"Paramètre de lot manquant pour '{code}' (règle POQ).",
                )
            param_lot = _parser_entier(
                row["param_lot"], "param_lot", fichier, num_ligne, minimum=1
            )
        else:  # MIN ou MULT
            if row["param_lot"] == "":
                raise MRPValidationError(
                    fichier,
                    num_ligne,
                    f"Paramètre de lot manquant pour '{code}' (règle {regle_lot}).",
                )
            param_lot = _parser_nombre(
                row["param_lot"],
                "param_lot",
                fichier,
                num_ligne,
                strictement_positif=True,
            )

        cout_unitaire = float(
            _parser_nombre(
                row["cout_unitaire"] or "0", "cout_unitaire", fichier, num_ligne, minimum=0
            )
        )
        cout_commande = float(
            _parser_nombre(
                row["cout_commande"] or "0", "cout_commande", fichier, num_ligne, minimum=0
            )
        )
        # Coûts et allocation vides = 0 (non utilisés par le calcul MRP de base)
        allocation_max = _parser_nombre(
            row["allocation_max_semaine"] or "0",
            "allocation_max_semaine",
            fichier,
            num_ligne,
            minimum=0,
        )

        articles[code] = Article(
            code=code,
            designation=designation,
            type=type_art,
            delai_semaines=delai,
            stock_initial=stock_initial,
            stock_securite=stock_securite,
            regle_lot=regle_lot,
            param_lot=param_lot,
            cout_unitaire=cout_unitaire,
            cout_commande=cout_commande,
            allocation_max_semaine=allocation_max,
        )

    if not articles:
        raise MRPValidationError(fichier, None, "Aucun article trouvé dans articles.csv.")
    return articles


def _verifier_absence_cycle(
    articles: Dict[str, Article],
    liens: List[LienNomenclature],
    fichier: str = "nomenclature.csv",
) -> None:
    """Détecte tout cycle dans la nomenclature par parcours en profondeur (DFS)."""
    adj: Dict[str, List[Tuple[str, int]]] = {code: [] for code in articles}
    for lien in liens:
        adj[lien.parent].append((lien.composant, lien.ligne_source))

    etat: Dict[str, int] = {code: 0 for code in articles}  # 0=non vu, 1=en cours, 2=clos
    pile: List[str] = []

    def dfs(noeud: str) -> None:
        etat[noeud] = 1
        pile.append(noeud)
        for voisin, ligne in adj[noeud]:
            if etat[voisin] == 1:
                idx = pile.index(voisin)
                cycle = " -> ".join(pile[idx:] + [voisin])
                raise MRPValidationError(
                    fichier,
                    ligne,
                    f"Cycle détecté dans la nomenclature : {cycle}.",
                )
            if etat[voisin] == 0:
                dfs(voisin)
        pile.pop()
        etat[noeud] = 2

    for code in articles:
        if etat[code] == 0:
            dfs(code)


def _parser_nomenclature(
    texte: str,
    articles: Dict[str, Article],
    fichier: str = "nomenclature.csv",
) -> List[LienNomenclature]:
    """Parse, valide les références et vérifie l'acyclicité de nomenclature.csv."""
    liens: List[LienNomenclature] = []
    for num_ligne, row in _lire_lignes_csv(texte, fichier, COLONNES_NOMENCLATURE):
        parent = row["parent"]
        composant = row["composant"]
        if parent not in articles:
            raise MRPValidationError(
                fichier,
                num_ligne,
                f"Article parent inconnu '{parent}' (absent de articles.csv).",
            )
        if composant not in articles:
            raise MRPValidationError(
                fichier,
                num_ligne,
                f"Article composant inconnu '{composant}' (absent de articles.csv).",
            )
        if parent == composant:
            raise MRPValidationError(
                fichier,
                num_ligne,
                f"Cycle direct détecté : '{parent}' ne peut pas être son propre composant.",
            )
        quantite = _parser_nombre(
            row["quantite"],
            "quantite",
            fichier,
            num_ligne,
            strictement_positif=True,
        )
        liens.append(
            LienNomenclature(
                parent=parent,
                composant=composant,
                quantite=quantite,
                ligne_source=num_ligne,
            )
        )

    _verifier_absence_cycle(articles, liens, fichier)
    return liens


def _parser_calendrier(
    texte: str,
    articles: Dict[str, Article],
    fichier: str,
    obligatoire: bool,
) -> Tuple[Dict[str, Dict[int, Nombre]], int]:
    """Parse pdp.csv ou receptions.csv et retourne la table + semaine maximale."""
    donnees: Dict[str, Dict[int, Nombre]] = {}
    max_semaine = 0

    for num_ligne, row in _lire_lignes_csv(
        texte, fichier, COLONNES_PDP if obligatoire else COLONNES_RECEPTIONS
    ):
        code = row["article"]
        if code not in articles:
            raise MRPValidationError(
                fichier,
                num_ligne,
                f"Article inconnu '{code}' (absent de articles.csv).",
            )
        semaine = _parser_entier(
            row["semaine"], "semaine", fichier, num_ligne, minimum=1
        )
        quantite = _parser_nombre(
            row["quantite"], "quantite", fichier, num_ligne, minimum=0
        )

        if code not in donnees:
            donnees[code] = {}
        donnees[code][semaine] = donnees[code].get(semaine, 0) + quantite
        if semaine > max_semaine:
            max_semaine = semaine

    if obligatoire and max_semaine == 0:
        raise MRPValidationError(
            fichier,
            None,
            "Le fichier pdp.csv ne contient aucune ligne de demande valide.",
        )

    return donnees, max_semaine


def valider_et_charger_depuis_textes(
    articles_csv: Union[bytes, str],
    nomenclature_csv: Union[bytes, str],
    pdp_csv: Union[bytes, str],
    receptions_csv: Optional[Union[bytes, str]] = None,
) -> DonneesMRP:
    """Valide et charge un jeu complet de données MRP depuis des contenus bruts.

    Utilisé à la fois pour les fichiers uploadés (Streamlit), les tests unitaires
    et le chargement depuis un dossier local.
    """
    txt_articles = _decoder_contenu(articles_csv, "articles.csv")
    txt_nomenclature = _decoder_contenu(nomenclature_csv, "nomenclature.csv")
    txt_pdp = _decoder_contenu(pdp_csv, "pdp.csv")

    articles = _parser_articles(txt_articles, "articles.csv")
    nomenclature = _parser_nomenclature(txt_nomenclature, articles, "nomenclature.csv")
    pdp, horizon = _parser_calendrier(txt_pdp, articles, "pdp.csv", obligatoire=True)

    receptions: Dict[str, Dict[int, Nombre]] = {}
    if receptions_csv is not None:
        txt_receptions = _decoder_contenu(receptions_csv, "receptions.csv")
        if txt_receptions.strip():
            receptions, _ = _parser_calendrier(
                txt_receptions, articles, "receptions.csv", obligatoire=False
            )

    return DonneesMRP(
        articles=articles,
        nomenclature=nomenclature,
        pdp=pdp,
        receptions=receptions,
        horizon=horizon,
    )


def charger_dossier(chemin_dossier: Union[str, Path]) -> DonneesMRP:
    """Charge et valide les fichiers CSV d'un dossier (receptions.csv facultatif)."""
    dossier = Path(chemin_dossier)
    if not dossier.exists() or not dossier.is_dir():
        raise MRPValidationError(
            str(dossier), None, f"Dossier introuvable : '{dossier}'."
        )

    def _lire_fichier(nom: str, obligatoire: bool) -> Optional[bytes]:
        chemin = dossier / nom
        if not chemin.exists():
            if obligatoire:
                raise MRPValidationError(
                    nom, None, f"Fichier obligatoire introuvable dans '{dossier}'."
                )
            return None
        return chemin.read_bytes()

    raw_articles = _lire_fichier("articles.csv", obligatoire=True)
    raw_nomenclature = _lire_fichier("nomenclature.csv", obligatoire=True)
    raw_pdp = _lire_fichier("pdp.csv", obligatoire=True)
    raw_receptions = _lire_fichier("receptions.csv", obligatoire=False)

    assert raw_articles is not None
    assert raw_nomenclature is not None
    assert raw_pdp is not None

    return valider_et_charger_depuis_textes(
        articles_csv=raw_articles,
        nomenclature_csv=raw_nomenclature,
        pdp_csv=raw_pdp,
        receptions_csv=raw_receptions,
    )
