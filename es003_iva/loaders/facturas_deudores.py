"""Carga de Facturas Deudores (PA y PC) -> hoja destino "Fact" (intermedia,
se descarta del reporte final igual que en el VBA).

Equivalente a carga9_FacturasDeudores.cls. El original hacia un rodeo
(copiaba la columna B a la columna M del propio archivo fuente solo para
poder leer L:M como rango contiguo); aqui se toman las columnas L y B
directamente, sin ese paso intermedio. PA se procesa antes que PC y se
anexa, igual que el original.
"""
from __future__ import annotations

import pandas as pd

from ..config import Settings
from ..excel_io import join_path, last_row_by_column, map_columns, read_excel_raw

SHEET_DEST = "Fact"
COLUMN_MAPPING = {"A": "L", "B": "B"}


def load_facturas_deudores(settings: Settings) -> pd.DataFrame:
    frames: list[pd.DataFrame] = []

    for filename in (settings.file_facturas_deudores_pa, settings.file_facturas_deudores_pc):
        path = join_path(settings.folder_data, filename)
        if not path.is_file():
            continue

        raw = read_excel_raw(path)
        last_row = last_row_by_column(raw, "A")
        piece = map_columns(raw, COLUMN_MAPPING, first_row=2, last_row=last_row)
        if not piece.empty:
            frames.append(piece)

    if not frames:
        return pd.DataFrame(columns=list(COLUMN_MAPPING.keys()))
    return pd.concat(frames, ignore_index=True)
