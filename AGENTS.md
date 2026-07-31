# AGENTS.md — expert-excel

## Aperçu du projet

Projet Python d'automatisation de l'expertise automobile (sinistres) : extraction de données depuis des PV au format PDF et alimentation d'un fichier Excel récapitulatif, désormais exposé via une **API FastAPI** avec stockage SQLite.

État actuel du code :

- `main.py` — **l'API FastAPI** (point d'entrée principal) :
  - `POST /pv` — upload d'un ou plusieurs PV PDF (`multipart/form-data`, champ `files`) avec validation (extension `.pdf`, taille ≤ 20 Mo, en-tête `%PDF`, champs parsés complets) → parsing → écriture Excel mensuel → insertion SQLite → **suppression des PDF temporaires** dans tous les cas (`finally`) ;
  - `GET /sinistres` — liste les sinistres enregistrés en base ;
  - base SQLite `storage/app/expert_excel.db` (table `sinistres`, créée au démarrage) ;
  - fichiers Excel mensuels `storage/app/recap/RECAP_YYYY_MM.xlsx`, créés à la demande par copie du modèle `storage/app/RECAP HONORAIRE JUILLET 20226.xlsx` ;
  - PDF temporaires dans `storage/app/pv/`, supprimés après traitement.
- `excel_manager.py` — bibliothèque métier **et** script CLI autonome. L'API importe `parse_pv_pdf`, `add_to_excel` et la constante `HAIR_TTC_FORFAIT` :
  - extraction du texte d'un PV PDF avec **PyPDF2** (`extract_text_from_pdf`) ;
  - parsing par regex : assuré, tiers, n° de sinistre (10 chiffres `260…`), date d'accident (JJ/MM/AAAA), montant en dinars (`parse_pv_pdf`) ;
  - ajout d'une ligne dans le classeur avec **openpyxl**, mise à jour de la ligne « Total » (formule `SUM` colonne L) et de la mention « Arrêtons à la somme de … » en lettres françaises (`nombre_en_lettres`) ;
  - sauvegarde horodatée `*_backup_YYYYMMDD_HHMMSS.xlsx` avant chaque écriture ;
  - usage CLI interactif conservé (`ask_missing`, `--auto`, `--montant`).
- `parser.py` — fichier **vide** (placeholder).
- `requirements.txt` — dépendances : `fastapi`, `uvicorn`, `openpyxl`, `PyPDF2`, `python-multipart`.
- `env.example` — **vide** (aucune variable d'environnement utilisée).
- `.gitignore` — ignore `.venv/`, `__pycache__/`, `storage/` et `*.db`.
- `storage/app/` — données de l'application : modèle Excel, PDF temporaires (`pv/`), Excel mensuels (`recap/`), base SQLite. **Ignoré par git.**

## Stack technique

- Python 3.10+ (interpréteur local : Python 3.14). Un venv `.venv/` existe à la racine.
- Bibliothèques : FastAPI + uvicorn (API), python-multipart (uploads), PyPDF2 (extraction PDF), openpyxl (Excel), sqlite3 (stdlib, stockage).
- Pas de framework de test, pas de linter/formateur configuré, pas de CI, pas de `pyproject.toml`.

## Commandes

```bash
# Installer les dépendances
pip install -r requirements.txt   # ou utiliser le venv : .venv/bin/pip install -r requirements.txt

# Lancer l'API
uvicorn main:app --reload          # docs interactives : http://127.0.0.1:8000/docs

# Traiter un ou plusieurs PV via l'API
curl -F "files=@PV_NOM.pdf" http://127.0.0.1:8000/pv

# Usage CLI historique (inchangé)
python excel_manager.py --pdf "PV_NOM.pdf" --excel "RECAP.xlsx" [--montant 19176.50] [--auto]
```

Il n'existe **aucun test** automatisé. Vérification manuelle : `fastapi.testclient` (nécessite `httpx`/`httpx2`) ou curl contre l'API lancée.

## Conventions de code

- Langue du projet : **français** — docstrings, commentaires, messages CLI/API, chaînes métier. Écrire tout nouveau commentaire/docstring en français.
- Constantes de configuration regroupées en tête de module (`HAIR_TTC_FORFAIT`, `HEADER_ROW`, `PV_DIR`, `RECAP_DIR`, `DB_PATH`, `TEMPLATE_XLSX`).
- Fonctions courtes avec docstring française.
- Le parsing repose sur des regex sensibles au format exact du PDF : toute modification du format des PV impose d'ajuster `parse_pv_pdf`.
- Structure Excel attendue : en-têtes à la ligne 7, colonnes N°(A) / ASSURE(B) / TIERS(C) / SINISTRE(D) / D-ACCIDENT(E) / M-DOMMAGE(F) / HAIR TTC(L), ligne « Total » détectée par la valeur `Total` en colonne B.
- L'API valide **tous** les PDF avant toute écriture : en cas d'erreur (422), rien n'est écrit ni en Excel ni en base.

## Sécurité

- Avant toute modification d'un classeur, `add_to_excel` crée systématiquement une copie de sauvegarde horodatée — ne pas supprimer ce mécanisme.
- Ne pas committer de PDF de PV ni de fichiers Excel réels (données personnelles d'assurés) ; `storage/` est ignoré par git.
- Aucun secret ni variable d'environnement n'est utilisé à ce jour.

## Points d'attention pour les agents

- `parser.py` et `env.example` sont vides : ce sont des placeholders, pas des oublis à « réparer » sans instruction.
- `main.py` (API) et `excel_manager.py` (CLI) partagent la même logique métier mais restent deux entrées indépendantes ; toute évolution du parsing/écriture Excel se fait dans `excel_manager.py` et bénéficie aux deux.
- Le nom du fichier modèle contient une coquille (« 20226 ») : c'est le nom réel du fichier, ne pas le « corriger » sans renommer le fichier lui-même.
