
from pathlib import Path
from fastapi import HTTPException, UploadFile
import shutil
from datetime import datetime
import uuid
import re

BASE_DIR = Path(__file__).resolve().parent
STORAGE_DIR = BASE_DIR / "storage" / "app"
PV_DIR = STORAGE_DIR / "pv"     
RECAP_DIR = STORAGE_DIR / "recap"  

MAX_PDF_SIZE = 20 * 1024 * 1024  # 20 Mo
TEMPLATE_XLSX = STORAGE_DIR / "RECAP_HONORAIRE.xlsx"

HAIR_TTC_FORFAIT = 400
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

def get_excel_path_for_month(year: int, month: int) -> Path:
    """Retourne le fichier Excel du mois donné, créé depuis le modèle si absent."""
    excel_path = RECAP_DIR / f"RECAP_{year}_{month:02d}.xlsx"
    if not excel_path.exists():
        if not TEMPLATE_XLSX.exists():
            # Create new empty Excel file from template
            new_excel_path = RECAP_DIR / f"RECAP_{year}_{month:02d}.xlsx"
            shutil.copy(TEMPLATE_XLSX, new_excel_path)
            return new_excel_path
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

    pdf_path = PV_DIR / (file.filename or f"{uuid.uuid4().hex}_{Path(filename).name}")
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