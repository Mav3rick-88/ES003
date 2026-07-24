"""Utilidades de E/S de Excel compartidas por loaders y validacion.

Lee .xlsx/.xlsm con el motor por defecto de pandas (openpyxl) y .xlsb con
el motor pyxlsb (solo lectura de valores, suficiente: son extractos de
datos, no formulas vivas). Equivalente de lectura a clsWorkbooksProperties.

Convencion usada en todo el proyecto: los DataFrames que representan un
rango de Excel quedan con columnas etiquetadas por su letra de Excel
("A", "B", "AT", ...) en vez de enteros, para que los loaders y, mas
adelante, la capa de escritura COM, puedan referirse a la misma columna
con el mismo nombre que tenia en el VBA original.
"""
from __future__ import annotations

from pathlib import Path
from typing import Literal

import pandas as pd

XLSB_SUFFIX = ".xlsb"

# Errores de formula de Excel que pueden llegar cacheados en el archivo
# fuente (p.ej. un VLOOKUP roto en el sistema de origen). Se leen tal cual
# como texto literal ("#NUM!", etc.); sin este saneo, ese texto se copiaria
# tal cual al reporte final en columnas que deberian quedar vacias.
_EXCEL_ERROR_VALUES = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"}


def join_path(folder: str, file: str) -> Path:
    """Compone folder + file en un Path, igual que BuildPath en
    clsWorkbooksProperties (tolera que folder ya termine en separador)."""
    return Path(folder) / file


def file_exists(folder: str, file: str) -> bool:
    return join_path(folder, file).is_file()


def _engine_for(path: Path) -> Literal["pyxlsb"] | None:
    return "pyxlsb" if path.suffix.lower() == XLSB_SUFFIX else None


def list_sheet_names(path: Path) -> list[str]:
    with pd.ExcelFile(path, engine=_engine_for(path)) as xls:
        return [str(name) for name in xls.sheet_names]


def read_excel_raw(path: Path, sheet: str | int | None = None) -> pd.DataFrame:
    """Lee una hoja completa sin asumir encabezados: la fila Excel N queda
    en el indice N-1 y la columna Excel A queda en el indice 0, para poder
    replicar rangos exactos (ej. "A2:I{last}") tal como hacia el VBA.
    """
    sheet_name = 0 if sheet is None else sheet
    df = pd.read_excel(path, sheet_name=sheet_name, header=None, engine=_engine_for(path))
    return df.mask(df.isin(_EXCEL_ERROR_VALUES))


def excel_col_to_index(col: str) -> int:
    """Convierte una letra de columna de Excel ('A', 'AT', ...) a indice 0-based."""
    col = col.strip().upper()
    index = 0
    for ch in col:
        index = index * 26 + (ord(ch) - ord("A") + 1)
    return index - 1


def index_to_excel_col(index: int) -> str:
    """Inversa de excel_col_to_index: indice 0-based -> letra de columna."""
    index += 1
    letters = ""
    while index > 0:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def reorder_by_excel_column(df: pd.DataFrame) -> pd.DataFrame:
    """Reordena las columnas de df por su posicion real en Excel (A, B, ...,
    Z, AA, AB, ...). write_dataframe vuelca el bloque de forma posicional
    (columna N del DataFrame -> columna start_col+N de la hoja), no por el
    nombre de columna; si las columnas se van agregando fuera de orden
    alfabetico (p.ej. con df["AE"] = ... antes que df["AB"] = ...), el
    volcado queda desalineado aunque cada columna tenga la letra correcta
    como nombre. Llamar justo antes de escribir un DataFrame cuyas columnas
    se construyeron incrementalmente."""
    return df[sorted(df.columns, key=excel_col_to_index)]


def select_columns(df: pd.DataFrame, first_col: str, last_col: str) -> pd.DataFrame:
    """Recorta columnas [first_col, last_col] (letras, inclusive) y las
    re-etiqueta con su letra de Excel real."""
    c0 = excel_col_to_index(first_col)
    c1 = excel_col_to_index(last_col)
    sliced = df.iloc[:, c0 : c1 + 1].copy()
    sliced.columns = [index_to_excel_col(c0 + i) for i in range(sliced.shape[1])]
    return sliced


def excel_range(df: pd.DataFrame, first_col: str, first_row: int, last_col: str, last_row: int) -> pd.DataFrame:
    """Recorta df (leido con read_excel_raw) emulando un rango Excel
    "first_col first_row : last_col last_row" (filas/columnas 1-based,
    inclusivas, igual que en VBA). Columnas resultantes etiquetadas por letra."""
    if last_row < first_row:
        return select_columns(df.iloc[0:0], first_col, last_col)
    row_slice = df.iloc[first_row - 1 : last_row]
    return select_columns(row_slice, first_col, last_col)


def is_blank(series: pd.Series) -> pd.Series:
    return series.isna() | (series.astype(str).str.strip() == "")


def is_blank_value(value) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and pd.isna(value):
        return True
    return str(value).strip() == ""


def cell_value(df: pd.DataFrame, col: str, row: int):
    """Equivalente a Range(col & row).Value sobre un df leido con read_excel_raw."""
    r, c = row - 1, excel_col_to_index(col)
    if r < 0 or r >= df.shape[0] or c < 0 or c >= df.shape[1]:
        return None
    return df.iat[r, c]


def empty_columns_frame(first_col: str, last_col: str) -> pd.DataFrame:
    """DataFrame vacio (0 filas) con columnas etiquetadas first_col..last_col,
    util como valor de retorno cuando una fuente no existe o no tiene datos."""
    c0 = excel_col_to_index(first_col)
    c1 = excel_col_to_index(last_col)
    columns = [index_to_excel_col(c0 + i) for i in range(c1 - c0 + 1)]
    return pd.DataFrame(columns=columns)


def drop_blank_rows(df: pd.DataFrame, key_col: str) -> pd.DataFrame:
    """Elimina filas con key_col vacio, identificando la columna por
    posicion (funciona tanto sobre un df crudo de read_excel_raw como
    sobre uno ya etiquetado por letra con select_columns/excel_range)."""
    c = excel_col_to_index(key_col)
    mask = ~is_blank(df.iloc[:, c])
    return df[mask]


def last_row_by_column(df: pd.DataFrame, col: str, header_rows: int = 0) -> int:
    """Equivalente a Cells(Rows.Count, col).End(xlUp).Row: ultima fila
    (1-based, en numeracion Excel) con dato no vacio en esa columna."""
    c = excel_col_to_index(col)
    if c >= df.shape[1]:
        return header_rows
    series = df.iloc[:, c]
    non_empty = series[series.notna() & (series.astype(str).str.strip() != "")]
    if non_empty.empty:
        return header_rows
    return int(non_empty.index[-1]) + 1


def last_row_down(df: pd.DataFrame, col: str, start_row: int) -> int:
    """Equivalente a Range(col & start_row).End(xlDown).Row, asumiendo que
    la celda de partida ya tiene dato (responsabilidad del llamador
    verificarlo antes, igual que hace el VBA original): ultima fila del
    primer bloque contiguo de celdas no vacias a partir de start_row."""
    c = excel_col_to_index(col)
    series = df.iloc[start_row - 1 :, c]
    blanks = is_blank(series).to_numpy()
    if blanks.size == 0 or blanks[0]:
        return start_row - 1
    if not blanks.any():
        return start_row - 1 + blanks.size
    first_blank_offset = int(blanks.argmax())
    return start_row - 1 + first_blank_offset


def map_columns(df: pd.DataFrame, mapping: dict[str, str], first_row: int, last_row: int) -> pd.DataFrame:
    """Construye un DataFrame nuevo tomando, fila a fila entre first_row y
    last_row (1-based, inclusive), las columnas fuente indicadas en
    mapping (columna_destino -> columna_origen). Util para los volcados
    "columna por columna" tipo carga8_Monitor / carga9_FacturasDeudores."""
    if last_row < first_row:
        return pd.DataFrame(columns=list(mapping.keys()))
    body = df.iloc[first_row - 1 : last_row]
    data = {dest: body.iloc[:, excel_col_to_index(src)].values for dest, src in mapping.items()}
    return pd.DataFrame(data)
