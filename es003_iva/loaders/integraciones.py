"""Carga de las 7 cuentas de Integraciones -> hojas "21411600", "21410700",
"13210500", "13210400", "13210300", "13210200", "13210100".

Equivalente a carga6_Integraciones.cls. Cada cuenta vive en un archivo
.xlsb propio con una hoja "Detalle Cuenta"; se extrae A8:S{ultima fila
por columna A}. La cuenta 21410100 (fn_IVA_DEBITO) estaba comentada en
el VBA original y nunca se cargaba; se mantiene esa omision aqui.

Las formulas T/U de la cuenta 21411600 (AplicarFormulas21411600 en el
original) dependen de Venta 1/Venta 2, asi que se calculan en
rules/venta_formulas.py junto con el resto de formulas cruzadas, no en
este loader de extraccion pura.
"""
from __future__ import annotations

import pandas as pd

from ..config import Settings
from ..excel_io import (
    cell_value,
    empty_columns_frame,
    excel_range,
    is_blank_value,
    join_path,
    last_row_by_column,
    read_excel_raw,
)

DETAIL_SHEET = "Detalle Cuenta"
FIRST_COL, LAST_COL = "A", "S"
FIRST_ROW = 8

# hoja destino -> campo de Settings con el nombre de archivo de esa cuenta
ACCOUNTS: dict[str, str] = {
    "21411600": "file_int_percepcion_iva",
    "21410700": "file_int_facturas_especiales",
    "13210500": "file_int_iva_credito_retenciones",
    "13210400": "file_int_iva_credito_fiscal",
    "13210300": "file_int_iva_servicios",
    "13210200": "file_int_iva_importaciones",
    "13210100": "file_int_iva_corriente",
}


def load_integraciones(settings: Settings) -> dict[str, pd.DataFrame]:
    return {
        sheet_name: _load_account(join_path(settings.folder_integraciones, getattr(settings, field)))
        for sheet_name, field in ACCOUNTS.items()
    }


def _load_account(path) -> pd.DataFrame:
    if not path.is_file():
        return empty_columns_frame(FIRST_COL, LAST_COL)

    try:
        raw = read_excel_raw(path, sheet=DETAIL_SHEET)
    except ValueError:
        return empty_columns_frame(FIRST_COL, LAST_COL)

    if is_blank_value(cell_value(raw, "A", FIRST_ROW)):
        return empty_columns_frame(FIRST_COL, LAST_COL)

    last_row = last_row_by_column(raw, "A")
    if last_row < FIRST_ROW:
        return empty_columns_frame(FIRST_COL, LAST_COL)

    return excel_range(raw, FIRST_COL, FIRST_ROW, LAST_COL, last_row).reset_index(drop=True)
