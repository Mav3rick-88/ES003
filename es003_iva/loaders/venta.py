"""Carga de Venta (Cuadre de Venta) -> hojas "Venta 1"/"Venta 2", y deteccion
de documentos anulados -> "Rev Anulados".

Equivalente a carga3_Venta.cls (recorridoHojas, replaceValues,
clientesVenta, ProcessAnulados). Es el modulo de mayor riesgo del
refactor: traduce ~15 formulas VLOOKUP/SUMIF que codifican la regla
fiscal de "que se considera un documento anulado". Requiere validacion
fila por fila contra un mes ya cerrado en VBA antes de confiar en el.

Notas de fidelidad:
- "Rev Anulados" en el VBA original tiene tres bloques de columnas
  independientes y de largo distinto (A:C, F:H, K:N), algo que no cabe en
  un unico DataFrame rectangular. Aqui se modela como un dict con tres
  DataFrames: "referencias", "anulados_cliente" y "flag_cliente".
- Cuando un VLOOKUP del original no tiene IFERROR de respaldo (columnas
  G/H y L/M/N de Rev Anulados), Excel deja un error #N/A si no hay match;
  aqui se deja None en su lugar.
- La exportacion de "Rev Anulados" como archivo aparte ("Informe de
  Anulados") y el borrado de la hoja temporal son responsabilidad de la
  capa de escritura (reports/excel_writer.py), no de este loader.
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
    last_row_down,
    list_sheet_names,
    read_excel_raw,
)

SOURCE_SHEET_PREFIX = "Cuadre de Venta "
DEST_SHEET_NAMES: dict[int, str] = {1: "Venta 1", 2: "Venta 2", 3: "Venta 3", 4: "Venta 4"}
FIRST_COL, LAST_COL = "A", "Z"
FIRST_ROW = 2

NAME_ERROR = "#NAME?"
CLIENTE_CODE_MAX_LEN = 8  # LEN(B) < 8 en el original


def load_venta(settings: Settings) -> dict[str, pd.DataFrame | dict[str, pd.DataFrame]]:
    ventas = _read_source_sheets(settings)

    for name in ("Venta 1", "Venta 2"):
        if name in ventas:
            ventas[name] = _replace_name_errors(ventas[name])

    venta1 = ventas.get("Venta 1", empty_columns_frame(FIRST_COL, LAST_COL))
    venta2 = ventas.get("Venta 2", empty_columns_frame(FIRST_COL, LAST_COL))

    venta1 = _apply_cliente_lookup(venta1)
    venta2 = _apply_cliente_lookup(venta2)

    referencias = _build_referencias(venta1, venta2)

    venta1 = _apply_ao(venta1, referencias)
    venta2 = _apply_ao(venta2, referencias)

    anulados_cliente = _build_anulados_cliente(venta1, venta2)
    flag_cliente = _build_flag_cliente(venta1, venta2)

    venta1 = _apply_clasificacion(venta1)
    venta2 = _apply_clasificacion(venta2)

    resultado: dict[str, pd.DataFrame | dict[str, pd.DataFrame]] = dict(ventas)
    resultado["Venta 1"] = venta1
    resultado["Venta 2"] = venta2
    resultado["Rev Anulados"] = {
        "referencias": referencias,
        "anulados_cliente": anulados_cliente,
        "flag_cliente": flag_cliente,
    }
    return resultado


def _read_source_sheets(settings: Settings) -> dict[str, pd.DataFrame]:
    path = join_path(settings.folder_principal, settings.file_cuadre_ventas)
    sheet_names = set(list_sheet_names(path))

    result: dict[str, pd.DataFrame] = {}
    for n, dest_name in DEST_SHEET_NAMES.items():
        source_name = f"{SOURCE_SHEET_PREFIX}{n}"
        if source_name not in sheet_names:
            continue

        raw = read_excel_raw(path, sheet=source_name)
        if is_blank_value(cell_value(raw, "A", FIRST_ROW)):
            continue

        last_row = last_row_down(raw, "A", FIRST_ROW)
        result[dest_name] = excel_range(raw, FIRST_COL, FIRST_ROW, LAST_COL, last_row).reset_index(drop=True)

    return result


def _replace_name_errors(df: pd.DataFrame) -> pd.DataFrame:
    """Un error #NAME? de Excel llega leido como NaN (tanto openpyxl como
    pyxlsb resuelven las celdas de error asi, no como texto); si por algun
    motivo llegara como texto literal tambien se cubre aqui. El original
    reemplazaba ambos casos por "", igual que esta funcion."""
    df = df.copy()
    if "L" in df.columns:
        df["L"] = df["L"].apply(lambda v: "" if pd.isna(v) or v == NAME_ERROR else v)
    return df


def _apply_cliente_lookup(df: pd.DataFrame) -> pd.DataFrame:
    """Columna AE: replica clientesVenta. La tabla "DM cuenta CP" del
    original tiene A=Venta!B (codigo de cliente), B=Venta!E, y
    C=LEN(B2) -- el filtro ">=8" que descarta filas se aplica sobre esa
    longitud de E, NO sobre la longitud del codigo de cliente. El VLOOKUP
    final busca el codigo de cliente (B) en esa tabla ya filtrada y
    devuelve E."""
    df = df.copy()
    if df.empty or "B" not in df.columns or "E" not in df.columns:
        df["AE"] = pd.Series(dtype=object)
        return df

    lookup = df[["B", "E"]].copy()
    lookup = lookup[lookup["E"].astype(str).str.len() < CLIENTE_CODE_MAX_LEN]
    lookup = lookup.drop_duplicates(subset="B", keep="first")
    mapping = lookup.set_index("B")["E"]

    df["AE"] = df["B"].map(mapping).fillna("")
    return df


def _build_referencias(venta1: pd.DataFrame, venta2: pd.DataFrame) -> pd.DataFrame:
    """Columnas A/B/C de Rev Anulados: referencia unica (G), neto sumado
    (Y) entre Venta 1 y Venta 2, y clasificacion Anulado/Movimiento."""
    refs = pd.concat([_column_or_empty(venta1, "G"), _column_or_empty(venta2, "G")])
    refs = refs[refs.apply(lambda v: not is_blank_value(v))]
    refs = refs.drop_duplicates(keep="first").reset_index(drop=True)

    sums = _sum_by_key(venta1, venta2, key_col="G", value_col="Y")

    b_values = refs.map(sums).fillna(0.0)
    c_values = b_values.abs().round(1).apply(lambda v: "Anulado" if v < 0.01 else "Movimiento del Mes")

    return pd.DataFrame({"A": refs.values, "B": b_values.values, "C": c_values.values})


def _apply_ao(df: pd.DataFrame, referencias: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    if df.empty or referencias.empty or "G" not in df.columns:
        df["AO"] = pd.Series(dtype=object)
        return df
    mapping = referencias.set_index("A")["C"]
    df["AO"] = df["G"].map(mapping).fillna("")
    return df


def _apply_clasificacion(df: pd.DataFrame) -> pd.DataFrame:
    """Columna AA: igual que el AA4 del original. El tercer caso
    (VLOOKUP(G4,RevAnulados!A:C,3,0)) es exactamente el valor que ya
    quedo en AO, asi que se reutiliza en vez de repetir el lookup."""
    df = df.copy()
    if df.empty:
        df["AA"] = pd.Series(dtype=object)
        return df

    def classify(row) -> str:
        if not is_blank_value(row.get("X")):
            return "Anulado"
        if row.get("I") == "IP":
            return "Pago Mes Anterior"
        return "Anulado" if row.get("AO") == "Anulado" else "Movimiento Del Mes"

    df["AA"] = df.apply(classify, axis=1)
    return df


def _build_anulados_cliente(venta1: pd.DataFrame, venta2: pd.DataFrame) -> pd.DataFrame:
    """Columnas F/G/H de Rev Anulados: clientes con al menos un
    documento Anulado (segun AO)."""
    mask1 = _column_or_empty(venta1, "AO") == "Anulado"
    mask2 = _column_or_empty(venta2, "AO") == "Anulado"
    codes = _filtered_unique([(venta1, mask1), (venta2, mask2)], "B")
    return pd.DataFrame(
        {
            "F": codes,
            "G": _lookup_first(codes, venta1, venta2, "V"),
            "H": _sum_y_by_client(codes, venta1, venta2),
        }
    )


def _build_flag_cliente(venta1: pd.DataFrame, venta2: pd.DataFrame) -> pd.DataFrame:
    """Columnas K/L/M/N de Rev Anulados: clientes con la columna X
    (flag propio del archivo Cuadre de Venta) no vacia."""
    mask1 = _column_or_empty(venta1, "X").apply(lambda v: not is_blank_value(v))
    mask2 = _column_or_empty(venta2, "X").apply(lambda v: not is_blank_value(v))
    codes = _filtered_unique([(venta1, mask1), (venta2, mask2)], "B")
    l_values = _lookup_first(codes, venta1, venta2, "V")
    return pd.DataFrame(
        {
            "K": codes,
            "L": l_values,
            "M": _sum_y_by_client(codes, venta1, venta2),
            "N": [_format_periodo(v) for v in l_values],
        }
    )


def _column_or_empty(df: pd.DataFrame, col: str) -> pd.Series:
    if df.empty or col not in df.columns:
        return pd.Series(dtype=object)
    return df[col]


def _sum_by_key(venta1: pd.DataFrame, venta2: pd.DataFrame, key_col: str, value_col: str) -> pd.Series:
    parts = []
    for df in (venta1, venta2):
        if df.empty or key_col not in df.columns or value_col not in df.columns:
            continue
        parts.append(df[[key_col, value_col]])
    if not parts:
        return pd.Series(dtype=float)
    combined = pd.concat(parts)
    combined[value_col] = pd.to_numeric(combined[value_col], errors="coerce").fillna(0.0)
    return combined.groupby(key_col)[value_col].sum()


def _sum_y_by_client(codes: list, venta1: pd.DataFrame, venta2: pd.DataFrame) -> list:
    sums = _sum_by_key(venta1, venta2, key_col="B", value_col="Y")
    return [float(sums.get(code, 0.0)) for code in codes]


def _lookup_first(codes: list, venta1: pd.DataFrame, venta2: pd.DataFrame, value_col: str) -> list:
    """Replica IFERROR(VLOOKUP(codigo,'Venta 1'!B:V,21,0), VLOOKUP(codigo,'Venta 2'!B:V,21,0)):
    primer match en Venta 1, si no en Venta 2, si no None (el original
    no tiene un IFERROR final de respaldo, asi que ahi Excel deja #N/A)."""
    index1 = _first_match_index(venta1, value_col)
    index2 = _first_match_index(venta2, value_col)
    result = []
    for code in codes:
        if code in index1:
            result.append(index1[code])
        elif code in index2:
            result.append(index2[code])
        else:
            result.append(None)
    return result


def _first_match_index(df: pd.DataFrame, value_col: str) -> dict:
    if df.empty or "B" not in df.columns or value_col not in df.columns:
        return {}
    dedup = df[["B", value_col]].drop_duplicates(subset="B", keep="first")
    return dict(zip(dedup["B"], dedup[value_col]))


def _filtered_unique(dfs_and_masks: list[tuple[pd.DataFrame, pd.Series]], column: str) -> list:
    pieces = []
    for df, mask in dfs_and_masks:
        if df.empty or column not in df.columns or mask.empty:
            continue
        pieces.append(df.loc[mask, column])
    if not pieces:
        return []
    combined = pd.concat(pieces)
    combined = combined[combined.apply(lambda v: not is_blank_value(v))]
    return combined.drop_duplicates(keep="first").tolist()


def _format_periodo(value) -> str:
    """Replica =MID(L,4,2) & " - " & RIGHT(L,4)."""
    if is_blank_value(value):
        return ""
    s = str(value)
    return f"{s[3:5]} - {s[-4:]}"
