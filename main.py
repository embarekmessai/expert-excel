# -*- coding: utf-8 -*-
"""
API FastAPI — expert-excel.

Expose le traitement des PV PDF en API :
- upload d'un ou plusieurs PDF avec validation ;
- parsing via excel_manager.parse_pv_pdf ;
- stockage des données en SQLite (storage/app/expert_excel.db) ;
- écriture dans un fichier Excel mensuel (storage/app/recap/RECAP_YYYY-MM.xlsx),
  créé à partir du modèle storage/app/RECAP HONORAIRE JUILLET 20226.xlsx ;
- les PDF sont stockés temporairement dans storage/app/pv puis supprimés
  à la fin du traitement.
"""

import re
import shutil
import sqlite3
import uuid
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import JSONResponse

from excel_manager import HAIR_TTC_FORFAIT, add_to_excel, parse_pv_pdf

# ───────────────────────────────────────────────────────────────
# CONFIGURATION
# ───────────────────────────────────────────────────────────────
BASE_DIR = Path(__file__).resolve().parent
STORAGE_DIR = BASE_DIR / "storage" / "app"
PV_DIR = STORAGE_DIR / "pv"                          # PDF temporaires
RECAP_DIR = STORAGE_DIR / "recap"                    # fichiers Excel mensuels
DB_PATH = STORAGE_DIR / "expert_excel.db"
TEMPLATE_XLSX = STORAGE_DIR / "RECAP_HONORAIRE.xlsx"
MAX_PDF_SIZE = 20 * 1024 * 1024                      # 20 Mo

app = FastAPI(
    title="PV Excel Automation API",
    description="API pour parser des PVs PDF et les ajouter automatiquement au fichier Excel récapitulatif.",
    version="1.0.0",
)


# ───────────────────────────────────────────────────────────────
# BASE DE DONNÉES SQLITE
# ───────────────────────────────────────────────────────────────
@contextmanager
def get_db():
    """Fournit une connexion SQLite avec commit/rollback automatiques."""
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def init_db():
    """Crée la table des sinistres si elle n'existe pas."""
    with get_db() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS sinistres (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                assure TEXT NOT NULL,
                tiers TEXT,
                sinistre TEXT NOT NULL,
                date_accident TEXT,
                montant_dommage REAL NOT NULL,
                hair_ttc REAL NOT NULL,
                excel_file TEXT NOT NULL,
                excel_row INTEGER NOT NULL,
                created_at TEXT NOT NULL
            )
        """)


@app.on_event("startup")
def startup():
    PV_DIR.mkdir(parents=True, exist_ok=True)
    RECAP_DIR.mkdir(parents=True, exist_ok=True)
    init_db()


# ───────────────────────────────────────────────────────────────
# HELPERS
# ───────────────────────────────────────────────────────────────
def get_monthly_excel() -> Path:
    """Retourne le fichier Excel du mois courant, créé depuis le modèle si absent."""
    excel_path = RECAP_DIR / f"RECAP_{datetime.now():%Y_%m}.xlsx"
    if not excel_path.exists():
        if not TEMPLATE_XLSX.exists():
            raise HTTPException(
                500,
                f"Modèle Excel introuvable : {TEMPLATE_XLSX.name}",
            )
        shutil.copy(TEMPLATE_XLSX, excel_path)
    return excel_path


async def save_and_validate_pdf(file: UploadFile) -> Path:
    """Valide un upload PDF et le sauvegarde dans storage/app/pv."""
    filename = file.filename or ""
    if not filename.lower().endswith(".pdf"):
        raise HTTPException(400, f"« {filename} » n'est pas un fichier PDF.")

    content = await file.read()
    if not content:
        raise HTTPException(400, f"« {filename} » est vide.")
    if len(content) > MAX_PDF_SIZE:
        raise HTTPException(413, f"« {filename} » dépasse la taille maximale (20 Mo).")
    if not content.startswith(b"%PDF"):
        raise HTTPException(400, f"« {filename} » n'est pas un PDF valide.")

    pdf_path = PV_DIR / f"{uuid.uuid4().hex}_{Path(filename).name}"
    pdf_path.write_bytes(content)
    return pdf_path


def validate_parsed_data(data: dict, filename: str) -> list[str]:
    """Retourne la liste des champs manquants après parsing."""
    missing = [k for k, v in data.items() if v is None or v == ""]
    if data.get("sinistre") and not re.fullmatch(r"260\d{7}", str(data["sinistre"])):
        missing.append("sinistre (format invalide, attendu 260XXXXXXX)")
    if data.get("date_accident") and not re.fullmatch(
        r"\d{2}/\d{2}/\d{4}", str(data["date_accident"])
    ):
        missing.append("date_accident (format invalide, attendu JJ/MM/AAAA)")
    return [f"{filename}: {m}" for m in dict.fromkeys(missing)]


# ───────────────────────────────────────────────────────────────
# ROUTES
# ───────────────────────────────────────────────────────────────
@app.get("/")
def read_root():
    return {"app": "expert-excel", "docs": "/docs"}


@app.get("/sinistres")
def list_sinistres():
    """Liste tous les sinistres enregistrés en base."""
    with get_db() as conn:
        rows = conn.execute(
            "SELECT * FROM sinistres ORDER BY id DESC"
        ).fetchall()
    return [dict(r) for r in rows]


@app.post("/pv", status_code=201)
async def process_pv(files: list[UploadFile] = File(...)):
    """
    Traite un ou plusieurs PV PDF :
    validation → parsing → écriture Excel mensuel → enregistrement SQLite,
    puis suppression des PDF temporaires.
    """
    if not files:
        raise HTTPException(400, "Aucun fichier fourni.")

    # 1. Validation et sauvegarde temporaire de tous les PDF
    pdf_paths = []
    try:
        for file in files:
            pdf_paths.append((file.filename, await save_and_validate_pdf(file)))

        # 2. Parsing de tous les PDF — on valide tout avant d'écrire quoi que ce soit
        parsed = []
        errors = []
        for filename, pdf_path in pdf_paths:
            try:
                data = parse_pv_pdf(str(pdf_path))
            except Exception as exc:
                errors.append(f"{filename}: échec de lecture du PDF ({exc})")
                continue
            missing = validate_parsed_data(data, filename)
            if missing:
                errors.extend(missing)
            else:
                parsed.append((filename, data))

        if errors:
            raise HTTPException(
                422,
                detail={"message": "Champs manquants ou invalides", "errors": errors},
            )

        # 3. Écriture Excel + SQLite
        results = []
        for filename, data in parsed:
            excel_path = get_monthly_excel()
            excel_row, total, _backup = add_to_excel(data, str(excel_path))
            with get_db() as conn:
                cursor = conn.execute(
                    """INSERT INTO sinistres
                       (assure, tiers, sinistre, date_accident, montant_dommage,
                        hair_ttc, excel_file, excel_row, created_at)
                       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                    (
                        data["assure"], data["tiers"], data["sinistre"],
                        data["date_accident"], data["montant_dommage"],
                        HAIR_TTC_FORFAIT, excel_path.name, excel_row,
                        datetime.now().isoformat(timespec="seconds"),
                    ),
                )
            results.append({
                "id": cursor.lastrowid,
                "fichier": filename,
                **data,
                "hair_ttc": HAIR_TTC_FORFAIT,
                "excel_file": excel_path.name,
                "excel_row": excel_row,
                "total_honoraires": total,
            })

        return JSONResponse(status_code=201, content={"traites": len(results), "resultats": results})
    finally:
        # 4. Suppression des PDF temporaires dans tous les cas
        for _filename, pdf_path in pdf_paths:
            pdf_path.unlink(missing_ok=True)
