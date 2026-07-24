"""Carga de la cuenta 21410100 -> hoja destino "21410100".

Equivalente a la parte de carga (no de formulas) de
carga5_dt21410100.cls: dos archivos numerados (**num** = 1, 2), rango
fuente A3:Z{ultima fila por columna A}, anexados en orden (archivo 1
primero, luego archivo 2). Las formulas (aplicarFormulasVenta,
aplicarFormulasIVA, orderDataIVA) viven en rules/venta_formulas.py.
"""
from __future__ import annotations

import pandas as pd

from ..config import Settings
from ..excel_io import empty_columns_frame, excel_range, join_path, last_row_by_column, read_excel_raw

SHEET_DEST = "21410100"
FIRST_COL, LAST_COL = "A", "Z"
FIRST_ROW = 3


def load_cuenta_21410100(settings: Settings) -> pd.DataFrame:
    frames: list[pd.DataFrame] = []

    for i in (1, 2):
        filename = settings.file_21410100.replace("**num**", str(i))
        path = join_path(settings.folder_data, filename)
        if not path.is_file():
            continue

        raw = read_excel_raw(path)
        last_row = last_row_by_column(raw, "A")
        piece = excel_range(raw, FIRST_COL, FIRST_ROW, LAST_COL, last_row)
        if not piece.empty:
            frames.append(piece)

    if not frames:
        return empty_columns_frame(FIRST_COL, LAST_COL)
    return pd.concat(frames, ignore_index=True)
