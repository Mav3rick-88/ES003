"""Carga de Deudores -> hoja destino "DM Deudores".

Equivalente a carga2_Deudores.cls: fuente A2:AT{ultima fila por columna A},
sin eliminar filas intermedias vacias (el original no llama a
EliminarFilasVacias en este caso, a diferencia de carga1).
"""
from __future__ import annotations

import pandas as pd

from ..config import Settings
from ..excel_io import excel_range, join_path, last_row_by_column, read_excel_raw

SHEET_DEST = "DM Deudores"
FIRST_COL, LAST_COL = "A", "AT"


def load_deudores(settings: Settings) -> pd.DataFrame:
    path = join_path(settings.folder_data, settings.file_deudores)
    raw = read_excel_raw(path)

    last_row = last_row_by_column(raw, "A")
    # excel_range ya devuelve un frame vacio (con las columnas correctas)
    # cuando last_row < first_row, igual que "If lastRowSrc < 2 Then Exit Sub"
    return excel_range(raw, FIRST_COL, 2, LAST_COL, last_row).reset_index(drop=True)
