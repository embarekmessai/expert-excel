

from helpers import save_and_validate_pdf, validate_parsed_data
from parser import parse_pv_pdf
from logger_config import clear_logs, get_logger, read_logs

logger = get_logger()

async def SavePdf(files : list):
    """Sauvegarde les fichiers PDF dans le dossier 'pv'."""
    pdf_paths = []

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
            # Champs manquants : on continue quand même avec des valeurs nulles
            logger.warning("POST /pvs : champs manquants pour %s : %s",
                            filename, missing)
        parsed.append((filename, data))

    return parsed, errors, pdf_paths