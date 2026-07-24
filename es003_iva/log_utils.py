"""Configuracion de logging del pipeline: toda la actividad (inicio/fin
de cada fase, archivos cargados, hojas escritas, y cualquier excepcion)
queda registrada en logs/es003_iva.log junto a config.yml (o junto al
.exe si esta congelado con PyInstaller), ademas de la consola -- para
poder diagnosticar una corrida fallida incluso si el .exe se compila sin
consola (-w) y no queda ningun rastro visible para el usuario.

Cada modulo obtiene su logger con logging.getLogger(__name__); como
todos viven dentro del paquete es003_iva, sus nombres ("es003_iva.main",
"es003_iva.reports.excel_writer", ...) son hijos del logger "es003_iva"
configurado aqui y heredan sus handlers automaticamente.
"""
from __future__ import annotations

import logging
from pathlib import Path

from .paths import app_dir

LOG_FORMAT = "%(asctime)s %(levelname)-8s %(name)s: %(message)s"
LOGGER_NAME = "es003_iva"

_configured = False


def log_file_path() -> Path:
    return app_dir() / "logs" / "es003_iva.log"


def configure_logging(level: int = logging.INFO) -> Path:
    """Agrega un FileHandler + StreamHandler al logger "es003_iva" la
    primera vez que se llama en el proceso; llamadas posteriores no
    duplican handlers (evita lineas repetidas si run() se invoca mas de
    una vez, p.ej. en tests)."""
    global _configured
    log_path = log_file_path()
    if _configured:
        return log_path

    log_path.parent.mkdir(parents=True, exist_ok=True)

    logger = logging.getLogger(LOGGER_NAME)
    logger.setLevel(level)

    formatter = logging.Formatter(LOG_FORMAT)

    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    console_handler = logging.StreamHandler()
    console_handler.setFormatter(formatter)
    logger.addHandler(console_handler)

    _configured = True
    return log_path
