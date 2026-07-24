"""Carga de la tabla de referencia estatica "DM" (usada por las formulas
AB/AC de Venta 1/Venta 2 en rules/venta_formulas.py).

Esta hoja NO la produce ningun carga*.cls: vive fija dentro de la propia
plantilla (plantilla_CalculoIVA), a diferencia de "DM Deudores" (que si
se recarga cada mes via carga2_Deudores) y "DM cuenta CP" (tabla
temporal que arma carga3_Venta y luego borra).

Nota pendiente de validar: se asume encabezado en la fila 1 y datos
desde la fila 2 en columnas A:C, igual que el resto de tablas de este
proyecto; no hay forma de confirmarlo sin abrir el archivo de plantilla
real (no esta disponible en este entorno de desarrollo).
"""
from __future__ import annotations

import pandas as pd

from ..config import Settings
from ..excel_io import empty_columns_frame, excel_range, join_path, last_row_by_column, read_excel_raw

SHEET_NAME = "DM"
FIRST_COL, LAST_COL = "A", "C"
FIRST_ROW = 2


def load_dm(settings: Settings) -> pd.DataFrame:
    path = join_path(settings.folder_templates, settings.file_template_calculo_iva)
    if not path.is_file():
        return empty_columns_frame(FIRST_COL, LAST_COL)

    raw = read_excel_raw(path, sheet=SHEET_NAME)
    last_row = last_row_by_column(raw, "A")
    return excel_range(raw, FIRST_COL, FIRST_ROW, LAST_COL, last_row).reset_index(drop=True)
