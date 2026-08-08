# -*- coding: utf-8 -*-
"""
API FastAPI — expert-excel.

Expose le traitement des PV PDF en API :
- upload d'un ou plusieurs PDF avec validation ;
- parsing via excel_manager.parse_pv_pdf ;
- stockage des données en SQLite (storage/app/expert_excel.db) ;
- écriture dans un fichier Excel mensuel (storage/app/recap/RECAP_YYYY-MM.xlsx),
  créé à partir du modèle storage/app/RECAP_HONORAIRE.xlsx ;
- les PDF sont stockés temporairement dans storage/app/pv puis supprimés
  à la fin du traitement.
"""

import shutil
import sqlite3
import time
from contextlib import asynccontextmanager, contextmanager
from datetime import datetime
from pathlib import Path
from typing import Optional, Annotated

from fastapi import Query, Request

from fastapi import FastAPI, File, UploadFile, Form, HTTPException, Depends
from fastapi.responses import JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel
from actions.SavePdf import SavePdf
from parser import parse_pv_pdf
from sqlmodel import Session, select
from database.database import get_session, create_db_and_tables

# from excel_manager import HAIR_TTC_FORFAIT, add_to_excel, parse_pv_pdf
from excel_manager import add_pv_to_excel, create_sinistres_excel, get_excel_stats, get_all_pvs
from helpers import HAIR_TTC_FORFAIT, get_monthly_excel, save_and_validate_pdf, validate_parsed_data
from logger_config import clear_logs, get_logger, read_logs
from models.sinistre import Sinistres
from models.excel_recap import ExcelRecaps

logger = get_logger()




# ───────────────────────────────────────────────────────────────
# CONFIGURATION
# ───────────────────────────────────────────────────────────────
BASE_DIR = Path(__file__).resolve().parent
STORAGE_DIR = BASE_DIR / "storage" / "app"
PV_DIR = STORAGE_DIR / "pv"     
RECAP_DIR = STORAGE_DIR / "recap"  
DB_PATH = BASE_DIR / "databsae" / "expert_excel.db"
EXCEL_PATH = STORAGE_DIR / "RECAP_HONORAIRE.xlsx"
MAX_PDF_SIZE = 20 * 1024 * 1024  

# ───────────────────────────────────────────────────────────────
# MODÈLES
# ───────────────────────────────────────────────────────────────
SessionDep = Annotated[Session, Depends(get_session)]

class PVResponse(BaseModel):
    success: bool
    message: str
    data: Optional[dict] = None
    errors: Optional[list] = None



app = FastAPI(
    # lifespan=lifespan,
    title="PV Excel Automation API",
    description="API pour parser des PVs PDF et les ajouter automatiquement au fichier Excel récapitulatif.",
    version="1.0.0",
)

@app.on_event("startup")
def on_startup():
    PV_DIR.mkdir(parents=True, exist_ok=True)
    RECAP_DIR.mkdir(parents=True, exist_ok=True)
    create_db_and_tables()
    logger.info("API démarrée, stockage prêt, base de données initialisée.")

# CORS pour le frontend React
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# ───────────────────────────────────────────────────────────────
# LOGGING / DEBUG
# ───────────────────────────────────────────────────────────────
@app.middleware("http")
async def log_requests(request: Request, call_next):
    """Trace chaque requête HTTP : méthode, chemin, statut, durée."""
    start = time.perf_counter()
    response = await call_next(request)
    duree_ms = (time.perf_counter() - start) * 1000
    log = logger.warning if response.status_code >= 400 else logger.info
    log(
        "%s %s → %s (%.1f ms)",
        request.method, request.url.path, response.status_code, duree_ms,
    )
    return response


@app.exception_handler(Exception)
async def log_unhandled_exception(request: Request, exc: Exception):
    """Trace toute exception non gérée avec sa pile complète."""
    logger.exception("Erreur non gérée sur %s %s : %s", request.method, request.url.path, exc)
    return JSONResponse(status_code=500, content={"detail": f"Erreur interne : {exc}"})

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
def read_sinistres(
    session: SessionDep,
    offset: int = 0,
    limit: Annotated[int, Query(le=100)] = 100,
) -> list[Sinistres]:
    """Liste tous les sinistres enregistrés en base."""
    sinistres = session.exec(select(Sinistres).offset(offset).limit(limit)).all()
    return sinistres

@app.post("/pvs", status_code=201)
async def create_sinistre(files: list[UploadFile], session: SessionDep):
    """
    Traite un ou plusieurs PV PDF :
    validation → parsing → écriture Excel mensuel → enregistrement SQLite,
    puis suppression des PDF temporaires.
    """
    if not files:
        raise HTTPException(400, "Aucun fichier fourni.")

    logger.info("POST /pvs : réception de %d fichier(s) : %s",
                len(files), [f.filename for f in files])

    # 1. Validation et sauvegarde temporaire de tous les PDF
    try:
        parsed, errors = await SavePdf(files)

        if errors:
            logger.warning("POST /pvs : validation échouée : %s", errors)
            raise HTTPException(
                422,
                detail={"message": "Champs manquants ou invalides", "errors": errors},
            )

        # 3. Écriture Excel + SQLite
        results = []
        for filename, data in parsed:
            excel_path = get_monthly_excel()
            result = add_pv_to_excel(data, str(excel_path))
            excel_row = result["row_number"]
            total = result["total_amount"]
            now = datetime.now().isoformat(timespec="seconds")

            # Check if excel exists 
            statement = select(ExcelRecaps).where(ExcelRecaps.title == f"RECAP_{datetime.now():%Y_%m}")
            excelfile = session.exec(statement).first()

            if not excelfile:
                # 3. INSERT — Nouvelle donnée
                excelfile = ExcelRecaps(
                    title=f"RECAP_{datetime.now():%Y_%m}",
                    path=str(excel_path.name),
                    raws=excel_row,
                    created_at=now,
                )
                session.add(excelfile)
                session.commit()
                session.refresh(excelfile)
                
            sessionSinistre = Sinistres(
                excel_recap_id=excelfile.id,
                assure=data["assure"],
                tiers=data["tiers"],
                sinistre=data["sinistre"],
                date_accident=data["date_accident"],
                montant_dommage=data["montant_dommage"],
                hair_ttc=HAIR_TTC_FORFAIT,
                pdf_file=filename,
                # excel_row=excel_row,
                created_at=now,
            )
            session.add(sessionSinistre)
            session.commit()
            session.refresh(sessionSinistre)

            logger.info(
                "PV enregistré : sinistre=%s assuré=%s fichier=%s ligne_excel=%s",
                data["sinistre"], data["assure"], excel_path.name, excel_row,
            )
            results.append({
                "id": sessionSinistre.id,
                "fichier": filename,
                **data,
                "hair_ttc": HAIR_TTC_FORFAIT,
                "excel_file": excelfile.title,
                "excel_row": excelfile.raws,
                "total_honoraires": total,
            })

        return JSONResponse(status_code=201, content={"traites": len(results), "resultats": results})
    except Exception as e:
        logger.exception("POST /pvs : erreur lors du traitement des PVs : %s", e)
        raise HTTPException(500, f"Erreur interne lors du traitement des PVs : {e}")
    # finally:
    #     # 4. Suppression des PDF temporaires dans tous les cas
    #     for _filename, pdf_path in pdf_paths:
    #         pdf_path.unlink(missing_ok=True)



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
        logger.exception("POST /add : erreur lors de l'ajout de « %s »", file.filename)
        raise HTTPException(500, f"Erreur: {str(e)}")
    finally:
        # Garder le PDF dans uploads pour archive
        pass

@app.post("/add-manual", response_model=PVResponse)
async def add_manual(
    assure: str,
    sinistre: str,
    date_accident: str,
    montant_dommage: float,
    tiers: Optional[str],
    session: SessionDep,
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
        sinistre_entry = Sinistres(
            assure=data["assure"],
            tiers=data["tiers"],
            sinistre=data["sinistre"],
            date_accident=data["date_accident"],
            montant_dommage=data["montant_dommage"],
            hair_ttc=HAIR_TTC_FORFAIT,
            excel_file=EXCEL_PATH.name,
            excel_row=result["row_number"],
            created_at=datetime.now().isoformat(timespec="seconds"),
        )
        session.add(sinistre_entry)
        session.commit()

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
        logger.exception("POST /add-manual : erreur pour sinistre=%s", sinistre)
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

@app.get("/download/excel")
async def download_monthly_excel(
    session: SessionDep,
    offset: int = 0,
    limit: Annotated[int, Query(le=100)] = 100,
) -> FileResponse :
    """Télécharge le fichier Excel mensuel de la Base de données."""
    sinistres = session.exec(select(Sinistres).offset(offset).limit(limit)).all()
    if not sinistres:
        raise HTTPException(404, "Aucun sinistre trouvé dans la base de données")
    
    excelfile = create_sinistres_excel(sinistres, datetime.now().month, datetime.now().year)

    return FileResponse(
        str(excelfile),
        filename=excelfile.name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    # Create a temporary Excel file with the sinistres data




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


@app.get("/logs")
async def get_logs(lines: int = 200):
    """Retourne les dernières lignes du fichier de log (debug)."""
    return {"logs": read_logs(max_lines=lines)}


@app.delete("/logs")
async def delete_logs():
    """Vide le fichier de log courant."""
    clear_logs()
    logger.info("Logs purgés via DELETE /logs")
    return {"success": True, "message": "Logs effacés"}

@app.post("/api/sinistres", status_code=201)
async def create_sinistres(files: list[UploadFile]):
    """
    Traite un ou plusieurs PV PDF :
    validation → parsing → return parsed data,
    puis suppression des PDF temporaires.
    """
    
    if not files:
        raise HTTPException(400, "Aucun fichier fourni.")

    logger.info("POST /api/sinistres : réception de %d fichier(s) : %s",
                len(files), [f.filename for f in files])

    # 1. Validation et sauvegarde temporaire de tous les PDF
    try:
        parsed, errors, pdf_paths = await SavePdf(files)

        if errors:
            logger.warning("POST /api/sinistres : validation échouée : %s", errors)
            raise HTTPException(
                422,
                detail={"message": "Champs manquants ou invalides", "errors": errors},
            )

        # Retourner les résultats parsés sans les enregistrer dans la base de données ni le fichier Excel
        results = []
        for filename, data in parsed:
            logger.info(
                "PV enregistré : sinistre=%s assuré=%s fichier=%s ligne_excel=%s",
                data["sinistre"], data["assure"], "#", "#",
            )
            results.append({
                "fichier": filename,
                **data
            })

        return JSONResponse(status_code=201, content={"traites": len(results), "resultats": results})
    except Exception as e:
        logger.exception("POST /api/sinistres : erreur lors du traitement des PVs : %s", e)
        raise HTTPException(500, f"Erreur interne lors du traitement des PVs : {e}")
    finally:
        # 4. Suppression des PDF temporaires dans tous les cas
        for _filename, pdf_path in pdf_paths:
            pdf_path.unlink(missing_ok=True)


# @app.post("/pvs", status_code=201)
# async def process_pv(
#     files: list[UploadFile],                   
#     session: SessionDep
# ):
#     """
#     Traite un ou plusieurs PV PDF :
#     validation → parsing → écriture Excel mensuel → enregistrement SQLite,
#     puis suppression des PDF temporaires.
#     """
#     if not files:
#         raise HTTPException(400, "Aucun fichier fourni.")

#     logger.info("POST /pvs : réception de %d fichier(s) : %s",
#                 len(files), [f.filename for f in files])

#     # 1. Validation et sauvegarde temporaire de tous les PDF
#     pdf_paths = []
#     try:
#         for file in files:
#             pdf_paths.append((file.filename, await save_and_validate_pdf(file)))

#         # 2. Parsing de tous les PDF — on valide tout avant d'écrire quoi que ce soit
#         parsed = []
#         errors = []
#         for filename, pdf_path in pdf_paths:
#             try:
#                 data = parse_pv_pdf(str(pdf_path))
#             except Exception as exc:
#                 errors.append(f"{filename}: échec de lecture du PDF ({exc})")
#                 continue
#             missing = validate_parsed_data(data, filename)
#             if missing:
#                 # Champs manquants : on continue quand même avec des valeurs nulles
#                 logger.warning("POST /pvs : champs manquants pour %s : %s",
#                                filename, missing)
#             parsed.append((filename, data))

#         if errors:
#             logger.warning("POST /pvs : validation échouée : %s", errors)
#             raise HTTPException(
#                 422,
#                 detail={"message": "Champs manquants ou invalides", "errors": errors},
#             )

#         # 3. Écriture Excel + SQLite
#         results = []
#         for filename, data in parsed:
#             excel_path = get_monthly_excel()
#             result = add_pv_to_excel(data, str(excel_path))
#             excel_row = result["row_number"]
#             total = result["total_amount"]

#             # Check if excel exists 
#             statement = select(ExcelRecaps).where(ExcelRecaps.title == f"RECAP_{datetime.now():%Y_%m}")
#             excelfile = session.exec(statement).first()

#             now = datetime.now().isoformat(timespec="seconds")
        
#             if not excelfile:
#                 # 3. INSERT — Nouvelle donnée
#                 excelfile = ExcelRecaps(
#                     title=f"RECAP_{datetime.now():%Y_%m}",
#                     path=str(excel_path),
#                     raws=excel_row,
#                     created_at=now,
#                 )
#                 session.add(excelfile)
#                 session.commit()
#                 session.refresh(excelfile)
#                 logger.info("New File added", excelfile)
                
#             sessionSinistre = Sinistres(
#                 excel_recap_id=excelfile.id,
#                 assure=data["assure"],
#                 tiers=data["tiers"],
#                 sinistre=data["sinistre"],
#                 date_accident=data["date_accident"],
#                 montant_dommage=data["montant_dommage"],
#                 hair_ttc=HAIR_TTC_FORFAIT,
#                 pdf_file=filename,
#                 # excel_row=excel_row,
#                 created_at=now,
#             )
#             session.add(sessionSinistre)
#             session.commit()
#             session.refresh(sessionSinistre)

#             logger.info(
#                 "PV enregistré : sinistre=%s assuré=%s fichier=%s ligne_excel=%s",
#                 data["sinistre"], data["assure"], excel_path.name, excel_row,
#             )
#             results.append({
#                 "id": sessionSinistre.id,
#                 "fichier": filename,
#                 **data,
#                 "hair_ttc": HAIR_TTC_FORFAIT,
#                 "excel_file": excel_path.name,
#                 "excel_row": excel_row,
#                 "total_honoraires": total,
#             })

#         return JSONResponse(status_code=201, content={"traites": len(results), "resultats": results})
#     except Exception as e:
#         logger.exception("POST /pvs : erreur lors du traitement des PVs : %s", e)
#         raise HTTPException(500, f"Erreur interne lors du traitement des PVs : {e}")
#     # finally:
#         # 4. Ajouter les PDF dans la base de donnée
#         # for _filename, pdf_path in pdf_paths:
#         #     pdf_path.unlink(missing_ok=True)
