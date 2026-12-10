# Prototype Mini-MRP — Cas ÉCOCYCLE

Application modulaire de planification des besoins en composants (**Material Requirements Planning**) réalisée dans le cadre du projet Supply Chain Management (ESITH), conforme aux spécifications normatives du cahier des charges **ÉCOCYCLE**.

## Architecture du projet

```text
.
├── data/
│   ├── exercice_cours/      # Jeu d'essai pédagogique (produit P, 4 articles, 8 semaines)
│   └── ecocycle/            # Cas de référence ÉCOCYCLE (12 articles, 3 niveaux, 12 semaines)
├── src/
│   ├── __init__.py
│   ├── models.py            # Dataclasses typées et exception MRPValidationError
│   ├── validator.py         # F1 : lecture CSV UTF-8 (;) et contrôles bloquants (fichier + ligne)
│   ├── mrp_engine.py        # F2 à F7 : LLC, moteur MRP, lotissement, retards, alertes, B1-B3/B6
│   ├── controle.py          # Comparaison automatique aux valeurs de contrôle de l'annexe
│   └── exporter.py          # F8 : export CSV et Excel (.xlsx) multi-feuilles
├── tests/
│   ├── test_ecocycle.py     # Valeurs de contrôle ÉCOCYCLE, exercice du cours, F1, exports
│   └── test_complet.py      # Jeu inédit de bout en bout, cas limites, B1-B6, logiciel bureau
├── desktop_app.py           # Logiciel bureau natif Windows (CustomTkinter + Matplotlib)
├── Lancer_Mini_MRP.bat      # Lanceur Windows en un clic (sans console)
├── Lancer_Mini_MRP.pyw      # Lanceur Python GUI Windows
├── app.py                   # Interface web Streamlit alternative (F8 + B1 à B6)
├── requirements.txt
└── README.md
```

## Installation et lancement (en moins de 5 commandes)

Prérequis : **Python 3.10 ou plus récent** (python.org ; sous Windows, cocher « Add python.exe to PATH »).
Aucune clé d'API ni service en ligne n'est nécessaire : tout le calcul est local.
Les commandes sont à lancer **dans le dossier qui contient `requirements.txt`**.

**Option 1 — Logiciel de bureau Windows (recommandé, sans navigateur) :**

Double-cliquez sur `Lancer_Mini_MRP.bat` (ou `Lancer_Mini_MRP.pyw`), ou lancez en terminal :

```bash
pip install -r requirements.txt
python desktop_app.py
```

**Option 2 — Interface web Streamlit (alternative) :**

```bash
python -m venv .venv
.venv\Scripts\activate          # Sous Linux/macOS : source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

Pour exécuter la suite de tests automatisés :

```bash
python -m pytest -v
```

Les deux tests du logiciel bureau sont automatiquement ignorés (« skipped ») sur une machine sans affichage graphique ; tous les tests du moteur s'exécutent partout.

## Fonctionnalités couvertes

- **F1 — Import & contrôles bloquants** : encodage UTF-8, séparateur `;`, gestion de l'absence de `receptions.csv`, détection des articles inconnus, valeurs non numériques/négatives, règles/paramètres invalides et cycles dans la nomenclature (parcours DFS), avec indication systématique du fichier et de la ligne.
- **F2 — Codes de plus bas niveau (LLC)** : calcul topologique du plus long chemin depuis les racines (niveau 0) et exécution par niveau croissant.
- **F3 & F4 — Calcul MRP & lotissement** : branche PDP (`max(0, PDP - réceptions programmées)`) et branche composants (`besoins bruts`, `stock avant ordre`, `besoin net`, règles `LFL`, `MIN`, `MULT`, `POQ`, `stock projeté`).
- **F5 — Décalage des délais** : positionnement des lancements (`s - délai`) et cumul des lancements `< S1` dans le compteur `retard`.
- **F6 & F7 — Ordres suggérés & Alertes** : génération des `OF`/`OA` (`EN RETARD`, `À LANCER`, `PLANIFIÉ`) et détection des alertes (`RETARD`, `ALLOCATION`, `STOCK_SECURITE`). Les ordres suggérés comptent les composants (68 sur ÉCOCYCLE) ; les OF des produits finis au PDP sont listés à part (22 sur ÉCOCYCLE).
- **Contrôle annexe** : écran qui compare automatiquement les résultats aux valeurs de contrôle de l'annexe (9 / 9 conformes sur ÉCOCYCLE).
- **Tolérances de lecture** : coûts et allocation vides lus comme 0, entiers écrits « 2.0 » acceptés, fichiers réenregistrés par Excel (cp1252) relus. Un article au PDP qui est aussi composant déclenche un avertissement non bloquant (traité comme produit fini, conformément à la section 4).
- **F8 — Restitution & Exports** : inspection interactive par article et téléchargement CSV / Excel multi-feuilles.
- **Modules B1 à B6** : traçabilité amont (*pegging*), simulateur paramétrique comparatif, coûts de passation/possession et quantité économique de Wilson, graphiques stock/Gantt/arborescence, édition interactive contrôlée et charge hebdomadaire des postes OF.

## Déclaration d'utilisation de l'IA (section 7 du cahier des charges)

- **Outils utilisés** :
  - Antigravity / Gemini : structuration modulaire, implémentation initiale de l'interface Streamlit et des tests automatisés.
  - Claude (Anthropic) : revue du projet face au cahier des charges, recalcul indépendant des résultats ÉCOCYCLE, écran « Contrôle annexe » (`src/controle.py`), coloration du tableau MRP, Gantt et liste des OF produits finis, ouverture d'un tableau depuis une alerte, tolérances de lecture CSV et tests associés.
- **Vérification** : l'ensemble des règles de calcul a été vérifié contre les valeurs de contrôle normatives de l'annexe ÉCOCYCLE et le corrigé de l'exercice du cours via `pytest`.
