"""E/S de archivos y rutas: validacion de archivos requeridos antes de
correr el pipeline (rol "io_utils.py" del estandar de migracion VBA ->
Python del equipo).

Equivalente a clsFilesVerify.cls. Replica exactamente la misma lista de
12 rutas que el original valida (incluyendo la omision deliberada de
data_21410100, que en el VBA quedo comentada y nunca se valido aqui; esos
archivos se verifican puntualmente dentro de cada loader, igual que hoy).
"""
from __future__ import annotations

import logging
from pathlib import Path

from .config import Settings
from .excel_io import join_path

logger = logging.getLogger(__name__)


class MissingFilesError(FileNotFoundError):
    """Falta uno o mas archivos de entrada requeridos (ver required_paths).
    Distinta de ConfigError (config.py): esto es sobre los DATOS de la
    corrida, no sobre config.yml/el libro macro. run.py la mapea al
    codigo de salida EXIT_MISSING_FILES."""


def required_paths(settings: Settings) -> list[Path]:
    return [
        join_path(settings.folder_templates, settings.file_template_calculo_iva),
        join_path(settings.folder_principal, settings.file_cuadre_ventas),
        join_path(settings.folder_libro_compras, settings.file_libro_compras),
        join_path(settings.folder_data, settings.file_balance_ac),
        join_path(settings.folder_data, settings.file_deudores),
        join_path(settings.folder_integraciones, settings.file_int_percepcion_iva),
        join_path(settings.folder_integraciones, settings.file_int_facturas_especiales),
        join_path(settings.folder_integraciones, settings.file_int_iva_credito_retenciones),
        join_path(settings.folder_integraciones, settings.file_int_iva_credito_fiscal),
        join_path(settings.folder_integraciones, settings.file_int_iva_servicios),
        join_path(settings.folder_integraciones, settings.file_int_iva_importaciones),
        join_path(settings.folder_integraciones, settings.file_int_iva_corriente),
    ]


def missing_paths(settings: Settings) -> list[Path]:
    return [path for path in required_paths(settings) if not path.is_file()]


def verificar_rutas(settings: Settings) -> None:
    """Lanza MissingFilesError con el detalle de todas las rutas faltantes
    si alguna no existe (equivalente a pathExists devolviendo False)."""
    missing = missing_paths(settings)
    if missing:
        detalle = "\n".join(f"  - {path}" for path in missing)
        logger.warning("Faltan %d archivo(s) requerido(s):\n%s", len(missing), detalle)
        raise MissingFilesError(
            f"Faltan {len(missing)} archivo(s) requerido(s) para continuar:\n{detalle}"
        )
