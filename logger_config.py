# -*- coding: utf-8 -*-
"""
Configuration du logging pour l'API expert-excel.

Un logger unique « expert_excel » écrit :
- dans la console (stdout) ;
- dans un fichier rotatif storage/app/logs/app.log (5 fichiers × 1 Mo).

Le niveau DEBUG peut être activé via la variable d'environnement EXPERT_EXCEL_DEBUG=1.
"""

import logging
import os
from logging.handlers import RotatingFileHandler
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
LOG_DIR = BASE_DIR / "storage" / "logs"
LOG_DIR.mkdir(parents=True, exist_ok=True)
LOG_FILE = LOG_DIR / "app.log"

LOG_FORMAT = "%(asctime)s | %(levelname)-8s | %(name)s | %(message)s"


def get_logger(name: str = "expert_excel") -> logging.Logger:
    """Retourne le logger de l'application, configuré une seule fois."""
    logger = logging.getLogger(name)
    if logger.handlers:
        return logger

    level = logging.DEBUG if os.environ.get("EXPERT_EXCEL_DEBUG") == "1" else logging.INFO
    logger.setLevel(level)
    logger.propagate = False

    formatter = logging.Formatter(LOG_FORMAT)

    console = logging.StreamHandler()
    console.setFormatter(formatter)
    logger.addHandler(console)

    LOG_DIR.mkdir(parents=True, exist_ok=True)
    file_handler = RotatingFileHandler(
        LOG_FILE, maxBytes=1_000_000, backupCount=5, encoding="utf-8"
    )
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    return logger


def read_logs(max_lines: int = 200) -> list[str]:
    """Retourne les dernières lignes du fichier de log (les plus récentes en dernier)."""
    if not LOG_FILE.exists():
        return []
    lines = LOG_FILE.read_text(encoding="utf-8", errors="replace").splitlines()
    return lines[-max_lines:]


def clear_logs() -> None:
    """Vide le fichier de log courant (les rotations existantes sont conservées)."""
    LOG_FILE.write_text("", encoding="utf-8")
