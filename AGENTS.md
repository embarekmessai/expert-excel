# AGENTS.md — expert-excel

## Aperçu du projet

Projet Python en cours de démarrage autour de l'automatisation de l'expertise automobile (sinistres) : extraction de données depuis des PV au format PDF et alimentation d'un fichier Excel récapitulatif. Le projet semble évoluer vers une API web (FastAPI), mais l'application web n'est pour l'instant qu'un squelette.

État actuel du code :

- `excel_manager.py` — le cœur fonctionnel du projet. Script CLI (docstring mentionnant un ancien nom `auto_pv_excel.py`) qui :
  - extrait le texte d'un PV PDF avec **PyPDF2** (`extract_text_from_pdf`) ;
  - en parse les champs clés par expressions régulières : assuré, tiers, n° de sinistre (10 chiffres commençant par `260`), date d'accident (JJ/MM/AAAA), montant des dommages en dinars (`parse_pv_pdf`) ;
  - demande interactivement les champs manquants (`ask_missing`), sauf en mode `--auto` ;
  - ajoute une ligne dans le classeur Excel avec **openpyxl** et met à jour la ligne « Total » (formule `SUM` sur la colonne L) ainsi que la mention « Arrêtons à la somme de … » en lettres françaises (`nombre_en_lettres`, conversion simplifiée des entiers en français) ;
  - crée une sauvegarde horodatée `*_backup_YYYYMMDD_HHMMSS.xlsx` avant chaque écriture.
- `main.py` — squelette FastAPI généré par défaut (routes `/` et `/items/{item_id}`), non relié à `excel_manager.py` pour l'instant.
- `parser.py` — fichier **vide** (placeholder, probablement destiné à accueillir la logique de parsing actuellement dans `excel_manager.py`).
- `requirements.txt` — **vide**. Les dépendances réelles sont : `PyPDF2`, `openpyxl`, `fastapi` (+ `uvicorn` pour servir l'API).
- `env.example` — **vide** (aucune variable d'environnement n'est utilisée actuellement).
- `.gitignore` — **vide**.
- `storage/app/` — répertoire vide, probablement prévu pour stocker les fichiers PDF/Excel traités.

## Stack technique

- Python 3.10+ (utilisation du type union `str | None` dans `main.py`) ; l'interpréteur local est Python 3.14 (`__pycache__/main.cpython-314.pyc`).
- Bibliothèques : PyPDF2 (extraction PDF), openpyxl (manipulation Excel), FastAPI (API web, squelette).
- Pas de framework de test, pas de linter/formateur configuré, pas de CI, pas de `pyproject.toml` — aucun fichier de configuration de build n'existe.

## Commandes

```bash
# Installer les dépendances (requirements.txt est vide, installer à la main)
pip install PyPDF2 openpyxl fastapi uvicorn

# Traiter un PV PDF et l'ajouter au fichier Excel récapitulatif
python excel_manager.py --pdf "PV_NOM.pdf" --excel "RECAP.xlsx"
# Options : --montant 19176.50  (forcer le montant)
#           --auto              (mode non-interactif, échoue si champs manquants)

# Lancer l'API FastAPI (squelette)
uvicorn main:app --reload
```

Il n'existe **aucun test** ni suite de tests. Toute vérification se fait en exécutant le script sur un vrai PV/PDF + classeur.

## Conventions de code

- Langue du projet : **français** — docstrings, commentaires, messages CLI, chaînes métier. Écrire tout nouveau commentaire/docstring en français.
- Constantes de configuration regroupées en tête de module (`HAIR_TTC_FORFAIT = 400`, `HEADER_ROW = 7`, `AGENCES_TIERS`).
- Fonctions courtes avec docstring française ; imports `try/except` avec message d'installation pour les dépendances optionnelles du script CLI.
- Le parsing repose sur des regex sensibles au format exact du PDF (ex. « Montant vétusté: », bloc « Agence Tiers: ») : toute modification du format des PV impose d'ajuster `parse_pv_pdf`.
- Structure Excel attendue : en-têtes à la ligne 7, colonnes N°(A) / ASSURE(B) / TIERS(C) / SINISTRE(D) / D-ACCIDENT(E) / M-DOMMAGE(F) / HAIR TTC(L), ligne « Total » détectée par la valeur `Total` en colonne B.

## Sécurité

- Avant toute modification d'un classeur, `add_to_excel` crée systématiquement une copie de sauvegarde horodatée — ne pas supprimer ce mécanisme.
- Ne pas committer de PDF de PV ni de fichiers Excel réels (données personnelles d'assurés) ; le répertoire `storage/` est destiné à ces fichiers et devrait être ignoré par git (le `.gitignore` est actuellement vide — à compléter).
- Aucun secret ni variable d'environnement n'est utilisé à ce jour.

## Points d'attention pour les agents

- `parser.py`, `requirements.txt`, `env.example` et `.gitignore` sont vides : ce sont des placeholders, pas des oublis à « réparer » sans instruction.
- `main.py` (FastAPI) et `excel_manager.py` (CLI) sont deux entrées indépendantes et non intégrées entre elles.
