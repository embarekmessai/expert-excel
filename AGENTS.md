# AGENTS.md — expert-excel

## Aperçu du projet

Projet Python d'automatisation de l'expertise automobile (sinistres) : extraction de données depuis des PV au format PDF et alimentation d'un fichier Excel récapitulatif, exposé via une **API FastAPI** avec stockage SQLite. Un frontend React (hors dépôt) consomme l'API — d'où le middleware CORS ouvert à `*`.

## Organisation du code

- `main.py` — **l'API FastAPI** (point d'entrée principal). Endpoints :
  - `POST /pvs` — upload d'un ou plusieurs PV PDF (`multipart/form-data`, champ `files`) : validation → parsing → écriture dans l'Excel mensuel → insertion SQLite → suppression des PDF temporaires (`finally`). Réponse `201` avec `{"traites": N, "resultats": [...]}`.
  - `GET /pvs` — liste les PV lus dans l'Excel courant (`RECAP_HONORAIRE.xlsx`).
  - `GET /sinistres` — liste les sinistres enregistrés en base SQLite.
  - `GET /stats` — statistiques de l'Excel courant (`total_lines`, `total_hair_ttc`, `last_row`).
  - `POST /parse` — parse un PDF et retourne les données extraites (aperçu, **sans** écriture Excel).
  - `POST /add` — upload PDF + parsing + ajout à l'Excel, champs manquants fournissables via `Form`.
  - `POST /add-manual` — ajout d'un PV sans PDF (formulaire uniquement).
  - `GET /download` — télécharge l'Excel courant ; `POST /upload-excel` — remplace l'Excel courant (avec backup horodaté).
  - `GET /logs?lines=N` — retourne les N dernières lignes du fichier de log ; `DELETE /logs` — purge le log courant (debug).
- `logger_config.py` — **logging applicatif** : logger unique `expert_excel` (console + fichier rotatif `storage/app/logs/app.log`, 5 × 1 Mo), `get_logger()`, `read_logs()`, `clear_logs()`. Niveau DEBUG via la variable d'environnement `EXPERT_EXCEL_DEBUG=1`. `main.py` ajoute un middleware traçant chaque requête (méthode, chemin, statut, durée ; WARNING si statut ≥ 400) et un handler global qui logue les exceptions non gérées avec leur pile complète.
- `parser.py` — **parsing des PV PDF** : extraction du texte avec **PyPDF2** (`extract_text_from_pdf`) et parsing par regex (`parse_pv_pdf`) : montant « vétusté » en dinars, bloc « Agence Tiers: » (dates, n° de sinistre à 10 chiffres `260…`, assuré, tiers). Retourne un dict avec les champs + `raw_text` (2000 premiers caractères, pour debug).
- `excel_manager.py` — **bibliothèque Excel** (plus de CLI) :
  - `add_pv_to_excel(data, excel_path)` — ajoute une ligne dans le classeur, met à jour la ligne « Total » (formule `SUM` colonne L) et la mention « Arrêtons à la somme de … » en lettres françaises (`nombre_en_lettres`). Retourne un dict `{row_number, line_number, total_amount, total_text}`.
  - `get_excel_stats`, `get_all_pvs` — lecture du classeur.
- `helpers.py` — constantes et utilitaires partagés : `HAIR_TTC_FORFAIT = 400`, `HEADER_ROW = 7`, `get_monthly_excel()` (crée `RECAP_YYYY_MM.xlsx` depuis le modèle si absent), `save_and_validate_pdf()` (extension `.pdf`, taille ≤ 20 Mo, en-tête `%PDF`), `validate_parsed_data()` (champs manquants + formats sinistre/date).
- `requirements.txt` — dépendances : `fastapi`, `uvicorn`, `openpyxl`, `PyPDF2`, `python-multipart`.
- `env.example` — **vide** (aucune variable d'environnement utilisée).
- `README.md` — une seule ligne, sans valeur documentaire.
- `storage/app/` — données de l'application (**ignoré par git**) : `RECAP_HONORAIRE.xlsx` (Excel courant), `RECAP HONORAIRE JUILLET 20226.xlsx` (modèle original), `pv/` (PDF temporaires), `recap/` (Excel mensuels, créé au démarrage), `expert_excel.db` (SQLite).

## Stack technique

- Python 3.10+ (interpréteur local : Python 3.14). Un venv `.venv/` existe à la racine.
- Bibliothèques : FastAPI + uvicorn (API), python-multipart (uploads), PyPDF2 (extraction PDF), openpyxl (Excel), sqlite3 (stdlib, stockage), pydantic (modèles de réponse).
- Pas de framework de test, pas de linter/formateur configuré, pas de CI, pas de `pyproject.toml`.

## Commandes

```bash
# Installer les dépendances
pip install -r requirements.txt   # ou utiliser le venv : .venv/bin/pip install -r requirements.txt

# Lancer l'API avec uv (instruction générale)
uv run uvicorn main:app --reload   # docs interactives : http://127.0.0.1:8000/docs

# Traiter un ou plusieurs PV via l'API
curl -F "files=@PV_NOM.pdf" http://127.0.0.1:8000/pvs
```

Il n'existe **aucun test** automatisé. Vérification manuelle : `fastapi.testclient` (nécessite `httpx`) ou curl contre l'API lancée.

## Conventions de code

- Langue du projet : **français** — docstrings, commentaires, messages CLI/API, chaînes métier. Écrire tout nouveau commentaire/docstring en français.
- Constantes de configuration regroupées en tête de module (`HAIR_TTC_FORFAIT`, `HEADER_ROW` dans `helpers.py` ; `PV_DIR`, `RECAP_DIR`, `DB_PATH`, `EXCEL_PATH`, `MAX_PDF_SIZE` dans `main.py` et `helpers.py`).
- Fonctions courtes avec docstring française.
- Le parsing repose sur des regex sensibles au format exact du PDF : toute modification du format des PV impose d'ajuster `parse_pv_pdf` dans `parser.py`.
- Structure Excel attendue : en-têtes à la ligne 7 (`HEADER_ROW`), colonnes N°(A) / ASSURE(B) / TIERS(C) / SINISTRE(D) / D-ACCIDENT(E) / M-DOMMAGE(F) / HAIR TTC(L), ligne « Total » détectée par la valeur `Total` en colonne B.
- `POST /pvs` poursuit le traitement même si des champs extraits sont manquants (valeurs `None` en Excel et en base, warning dans les logs) ; seuls les PDF illisibles provoquent une 422 avant toute écriture.

## Sécurité

- Ne pas committer de PDF de PV ni de fichiers Excel réels (données personnelles d'assurés) ; `storage/`, `*.db` et `*.xlsx` sont ignorés par git.
- CORS ouvert à toutes les origines (`*`) : acceptable en local, à restreindre avant tout déploiement.
- Aucun secret ni variable d'environnement n'est utilisé à ce jour.

## Points d'attention pour les agents

- **Incohérences connues du code actuel** (à connaître avant de modifier, ne pas « réparer » sans instruction) :
  - `helpers.py` définit `TEMPLATE_XLSX = STORAGE_DIR / "RECAP HONORAIRE JUILLET 20226.xlsx"` (corrigé : pointait avant vers un `template.xlsx` inexistant, ce qui faisait échouer `get_monthly_excel()` en 500).
  - `add_pv_to_excel` s'arrête désormais à la ligne « Total » pour calculer la dernière ligne de données (corrigé : les nouvelles lignes étaient ajoutées **sous** le bloc Total/Arrêtons, provoquant des erreurs `MergedCell`).
  - Les `session.add(...)` de `main.py` sont suivis de `session.commit()` (corrigé : rien n'était jamais persisté en SQLite).
  - `main.py` définit un `lifespan` (création des dossiers + `init_db()`) mais **ne le passe pas à `FastAPI(...)`** : il n'est jamais exécuté. La table SQLite n'est créée que si la base existe déjà.
  - `POST /pvs` est **défini deux fois** dans `main.py` (la seconde définition écrase la première ; les deux corps sont identiques).
  - `/pvs` écrit dans l'Excel **mensuel** (`recap/RECAP_YYYY_MM.xlsx`) tandis que `/add`, `/stats`, `/pvs` (GET), `/download` utilisent l'Excel **courant** (`RECAP_HONORAIRE.xlsx`) : deux flux de fichiers distincts coexistent.
  - `add_pv_to_excel` ne crée **plus** de sauvegarde horodatée avant écriture (seul `POST /upload-excel` fait un backup). Si vous touchez à l'écriture Excel, envisagez de réintroduire ce mécanisme.
  - Le nom du fichier modèle contient une coquille (« 20226 ») : c'est le nom réel du fichier, ne pas le « corriger » sans renommer le fichier lui-même.
  - `helpers.py` importe `uuid` et `re` utilisés, mais aussi des imports redondants avec `main.py` (chemins `PV_DIR`/`RECAP_DIR` dupliqués dans les deux modules).
- `env.example` est vide : c'est un placeholder, pas un oubli à « réparer » sans instruction.
