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

import shutil
import sqlite3
from contextlib import asynccontextmanager, contextmanager
from datetime import datetime
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, File, UploadFile, Form, HTTPException
from fastapi.responses import JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel
from parser import parse_pv_pdf

# from excel_manager import HAIR_TTC_FORFAIT, add_to_excel, parse_pv_pdf
from excel_manager import add_pv_to_excel, get_excel_stats, get_all_pvs
from helpers import HAIR_TTC_FORFAIT, get_monthly_excel, save_and_validate_pdf, validate_parsed_data




# ───────────────────────────────────────────────────────────────
# CONFIGURATION
# ───────────────────────────────────────────────────────────────
BASE_DIR = Path(__file__).resolve().parent
STORAGE_DIR = BASE_DIR / "storage" / "app"
PV_DIR = STORAGE_DIR / "pv"     
RECAP_DIR = STORAGE_DIR / "recap"  
DB_PATH = STORAGE_DIR / "expert_excel.db"
EXCEL_PATH = STORAGE_DIR / "RECAP_HONORAIRE.xlsx"
MAX_PDF_SIZE = 20 * 1024 * 1024  

app = FastAPI(
    title="PV Excel Automation API",
    description="API pour parser des PVs PDF et les ajouter automatiquement au fichier Excel récapitulatif.",
    version="1.0.0",
)

# CORS pour le frontend React
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# ───────────────────────────────────────────────────────────────
# MODÈLES
# ───────────────────────────────────────────────────────────────
class PVData(BaseModel):
    assure: str
    tiers: Optional[str] = None
    sinistre: str
    date_accident: str
    montant_dommage: float


class PVResponse(BaseModel):
    success: bool
    message: str
    data: Optional[dict] = None
    errors: Optional[list] = None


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


@asynccontextmanager
async def lifespan(app: FastAPI):
    PV_DIR.mkdir(parents=True, exist_ok=True)
    RECAP_DIR.mkdir(parents=True, exist_ok=True)
    init_db()


# ───────────────────────────────────────────────────────────────
# ENDPOINTS
# ───────────────────────────────────────────────────────────────

@app.get("/")
async def root():
    return {"message": "PV Excel Automation API", "version": "1.0.0"}


@app.get("/stats")
async def stats():
    """Retourne les statistiques actuelles du fichier Excel."""
    if not EXCEL_PATH.exists():
        return {"error": "Fichier Excel non trouvé"}
    return get_excel_stats(str(EXCEL_PATH))


@app.get("/sinistres")
def list_sinistres():
    """Liste tous les sinistres enregistrés en base."""
    with get_db() as conn:
        rows = conn.execute(
            "SELECT * FROM sinistres ORDER BY id DESC"
        ).fetchall()
    return [dict(r) for r in rows]

@app.post("/pvs", status_code=201)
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
            excel_row, total, _backup = add_pv_to_excel(data, str(excel_path))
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



@app.get("/pvs")
async def list_pvs():
    """Liste tous les PVs présents dans le fichier Excel."""
    if not EXCEL_PATH.exists():
        return {"error": "Fichier Excel non trouvé"}
    return {"pvs": get_all_pvs(str(EXCEL_PATH))}



@app.post("/parse", response_model=PVResponse)
async def parse_pv(
    file: UploadFile = File(...),
):
    """
    Upload un PDF et retourne les données extraites (preview).
    Ne modifie PAS le Excel.
    """
    if not file.filename.lower().endswith('.pdf'):
        raise HTTPException(400, "Le fichier doit être un PDF")

    # Sauvegarder temporairement
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    temp_path = STORAGE_DIR / f"preview_{timestamp}_{file.filename}"

    with open(temp_path, "wb") as f:
        shutil.copyfileobj(file.file, f)

    try:
        data = parse_pv_pdf(str(temp_path))
        # Nettoyer
        temp_path.unlink()

        missing = [k for k, v in data.items() if v is None and k != 'raw_text']

        return PVResponse(
            success=len(missing) == 0,
            message="PV parsé avec succès" if not missing else f"Champs manquants: {', '.join(missing)}",
            data={
                "assure": data.get("assure"),
                "tiers": data.get("tiers"),
                "sinistre": data.get("sinistre"),
                "date_accident": data.get("date_accident"),
                "montant_dommage": data.get("montant_dommage"),
                "missing_fields": missing,
            }
        )
    except Exception as e:
        if temp_path.exists():
            temp_path.unlink()
        raise HTTPException(500, f"Erreur parsing: {str(e)}")


@app.post("/add", response_model=PVResponse)
async def add_pv(
    file: UploadFile = File(...),
    assure: Optional[str] = Form(None),
    tiers: Optional[str] = Form(None),
    sinistre: Optional[str] = Form(None),
    date_accident: Optional[str] = Form(None),
    montant_dommage: Optional[float] = Form(None),
):
    """
    Upload un PDF, parse les données, et les ajoute au fichier Excel.
    Les champs manquants peuvent être fournis manuellement via Form.
    """
    if not file.filename.lower().endswith('.pdf'):
        raise HTTPException(400, "Le fichier doit être un PDF")

    if not EXCEL_PATH.exists():
        raise HTTPException(404, "Fichier Excel récapitulatif non trouvé")

    # Sauvegarder le PDF
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    pdf_path = STORAGE_DIR / f"{timestamp}_{file.filename}"

    with open(pdf_path, "wb") as f:
        shutil.copyfileobj(file.file, f)

    try:
        # Parser
        parsed = parse_pv_pdf(str(pdf_path))

        # Fusionner avec les données manuelles
        data = {
            "assure": assure or parsed.get("assure"),
            "tiers": tiers or parsed.get("tiers"),
            "sinistre": sinistre or parsed.get("sinistre"),
            "date_accident": date_accident or parsed.get("date_accident"),
            "montant_dommage": montant_dommage if montant_dommage is not None else parsed.get("montant_dommage"),
        }

        # Vérifier champs obligatoires
        missing = [k for k, v in data.items() if v is None or v == ""]
        if missing:
            return PVResponse(
                success=False,
                message=f"Champs obligatoires manquants: {', '.join(missing)}",
                data={"parsed": parsed, "provided": data, "missing": missing},
                errors=missing,
            )

        # Ajouter au Excel
        result = add_pv_to_excel(data, str(EXCEL_PATH))

        return PVResponse(
            success=True,
            message=f"PV ajouté à la ligne {result['line_number']} (Excel ligne {result['row_number']})",
            data={
                "line_number": result["line_number"],
                "row_number": result["row_number"],
                "total_amount": result["total_amount"],
                "total_text": result["total_text"],
                "pv_data": data,
            }
        )

    except Exception as e:
        raise HTTPException(500, f"Erreur: {str(e)}")
    finally:
        # Garder le PDF dans uploads pour archive
        pass


@app.post("/add-manual", response_model=PVResponse)
async def add_manual(
    assure: str = Form(...),
    sinistre: str = Form(...),
    date_accident: str = Form(...),
    montant_dommage: float = Form(...),
    tiers: Optional[str] = Form(None),
):
    """
    Ajoute manuellement un PV sans fichier PDF.
    """
    if not EXCEL_PATH.exists():
        raise HTTPException(404, "Fichier Excel récapitulatif non trouvé")

    data = {
        "assure": assure.upper(),
        "tiers": tiers.upper() if tiers else None,
        "sinistre": sinistre,
        "date_accident": date_accident,
        "montant_dommage": montant_dommage,
    }

    try:
        result = add_pv_to_excel(data, str(EXCEL_PATH))
        return PVResponse(
            success=True,
            message=f"PV ajouté manuellement à la ligne {result['line_number']}",
            data={
                "line_number": result["line_number"],
                "row_number": result["row_number"],
                "total_amount": result["total_amount"],
                "pv_data": data,
            }
        )
    except Exception as e:
        raise HTTPException(500, f"Erreur: {str(e)}")


@app.get("/download")
async def download_excel():
    """Télécharge le fichier Excel récapitulatif."""
    if not EXCEL_PATH.exists():
        raise HTTPException(404, "Fichier Excel non trouvé")
    return FileResponse(
        str(EXCEL_PATH),
        filename="RECAP_HONORAIRE.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.post("/upload-excel")
async def upload_excel(file: UploadFile = File(...)):
    """Upload un nouveau fichier Excel récapitulatif."""
    if not file.filename.lower().endswith('.xlsx'):
        raise HTTPException(400, "Le fichier doit être un .xlsx")

    # Backup ancien
    if EXCEL_PATH.exists():
        backup = EXCEL_PATH.with_suffix(f".backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
        shutil.copy(EXCEL_PATH, backup)

    # Sauvegarder nouveau
    EXCEL_PATH.parent.mkdir(parents=True, exist_ok=True)
    with open(EXCEL_PATH, "wb") as f:
        shutil.copyfileobj(file.file, f)

    return {"success": True, "message": "Fichier Excel mis à jour"}

@app.post("/pvs", status_code=201)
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
            excel_row, total, _backup = add_pv_to_excel(data, str(excel_path))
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
