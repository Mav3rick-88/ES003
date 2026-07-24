"""Carga de Balance AC -> hoja destino "BA".

Equivalente a carga1_BalanceAC.cls: fuente A2:I{ultima fila}, eliminando
primero las filas con columna A vacia (EliminarFilasVacias en el original).
"""
from __future__ import annotations

import pandas as pd

from ..config import Settings
from ..excel_io import drop_blank_rows, join_path, read_excel_raw, select_columns

SHEET_DEST = "BA"
FIRST_COL, LAST_COL = "A", "I"


def load_balance_ac(settings: Settings) -> pd.DataFrame:
    path = join_path(settings.folder_data, settings.file_balance_ac)
    raw = read_excel_raw(path)

    body = raw.iloc[1:]  # filas Excel 2 en adelante (fila 1 = encabezado)
    body = drop_blank_rows(body, "A")

    return select_columns(body, FIRST_COL, LAST_COL).reset_index(drop=True)
