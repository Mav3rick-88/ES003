"""Carga de Libro de Compras -> hoja destino "Libro de Compras".

Equivalente a carga4_LibroCompras.cls: fuente B4:Z{ultima fila}, donde la
ultima fila se determina con End(xlDown) desde D4 (no End(xlUp) como en
los demas loaders) porque asi lo hacia el original. La logica de "limpiar
destino" / "borrar filas sobrantes" del VBA no aplica aqui: en este
rewrite el reporte se arma desde cero cada corrida, no se reutiliza una
hoja con datos del mes anterior.
"""
from __future__ import annotations

import pandas as pd

from ..config import Settings
from ..excel_io import cell_value, excel_range, is_blank_value, join_path, last_row_down, read_excel_raw

SHEET_DEST = "Libro de Compras"
FIRST_COL, LAST_COL = "B", "Z"
KEY_COL, START_ROW = "D", 4


def load_libro_compras(settings: Settings) -> pd.DataFrame:
    path = join_path(settings.folder_libro_compras, settings.file_libro_compras)
    raw = read_excel_raw(path)

    if is_blank_value(cell_value(raw, KEY_COL, START_ROW)):
        return excel_range(raw, FIRST_COL, START_ROW, LAST_COL, START_ROW - 1)  # vacio

    last_src = last_row_down(raw, KEY_COL, START_ROW)
    return excel_range(raw, FIRST_COL, START_ROW, LAST_COL, last_src).reset_index(drop=True)
