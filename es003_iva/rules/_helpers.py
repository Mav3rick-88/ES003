"""Primitivas de traduccion de formulas de Excel a pandas, compartidas
por venta_formulas.py y anulados.py: VLOOKUP (simple y encadenado con
IFERROR), SUMIF/SUMIFS, y el patron "blanco si el resultado es cero"
que se repite en varias formulas del original.
"""
from __future__ import annotations

import pandas as pd


def to_number(value):
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def vlookup(keys: pd.Series, table: pd.DataFrame, key_col: str, value_col: str, default=""):
    """=VLOOKUP(keys, table!key_col:value_col, ..., 0) con IFERROR(...,default)."""
    if table.empty or key_col not in table.columns or value_col not in table.columns:
        return pd.Series([default] * len(keys), index=keys.index)
    mapping = table.drop_duplicates(subset=key_col, keep="first").set_index(key_col)[value_col]
    return keys.map(mapping).fillna(default)


def vlookup_chain(keys: pd.Series, sources: list[tuple[pd.DataFrame, str, str]], default="Revisar") -> pd.Series:
    """=IFERROR(VLOOKUP(..source1..), IFERROR(VLOOKUP(..source2..), ...default)):
    intenta cada fuente en orden, se queda con el primer match no vacio."""
    result = pd.Series([None] * len(keys), index=keys.index, dtype=object)
    for table, key_col, value_col in sources:
        if table.empty or key_col not in table.columns or value_col not in table.columns:
            continue
        mapping = table.drop_duplicates(subset=key_col, keep="first").set_index(key_col)[value_col]
        found = keys.map(mapping)
        result = result.where(result.notna(), found)
    return result.fillna(default)


def blank_if_zero(looked_up: pd.Series) -> pd.Series:
    """=IF(valor=0,"",valor): el patron que envuelve varias VLOOKUP del
    original. Importante: en Excel "0"=0 (texto vs numero) es FALSO, asi
    que solo un cero NUMERICO real debe volverse "" -- un texto "0"
    proveniente de la fuente debe conservarse tal cual."""

    def _check(v):
        if v == "":
            return ""
        if isinstance(v, bool):
            return v
        if isinstance(v, (int, float)) and v == 0:
            return ""
        return v

    return looked_up.apply(_check)


def sumif(df: pd.DataFrame, key_col: str, key_value: pd.Series, value_col: str) -> pd.Series:
    if df.empty or key_col not in df.columns or value_col not in df.columns:
        return pd.Series([0.0] * len(key_value), index=key_value.index)
    values = pd.to_numeric(df[value_col], errors="coerce").fillna(0.0)
    sums = values.groupby(df[key_col]).sum()
    return key_value.map(sums).fillna(0.0)


def sumifs(df: pd.DataFrame, group_col: str, keys: pd.Series, value_col: str, conditions: dict[str, object]) -> pd.Series:
    """=SUMIFS(value_col, group_col=keys, cond_col=cond_val, ...)."""
    if df.empty or group_col not in df.columns or value_col not in df.columns:
        return pd.Series([0.0] * len(keys), index=keys.index)
    subset = df
    for col, val in conditions.items():
        if col not in subset.columns:
            return pd.Series([0.0] * len(keys), index=keys.index)
        subset = subset[subset[col] == val]
    values = pd.to_numeric(subset[value_col], errors="coerce").fillna(0.0)
    sums = values.groupby(subset[group_col]).sum()
    return keys.map(sums).fillna(0.0)


def column_or_empty(df: pd.DataFrame, col: str) -> pd.Series:
    if df.empty or col not in df.columns:
        return pd.Series(dtype=object)
    return df[col]


def first_match_lookup(df: pd.DataFrame, key_col: str, value_col: str) -> dict:
    if df.empty or key_col not in df.columns or value_col not in df.columns:
        return {}
    dedup = df[[key_col, value_col]].drop_duplicates(subset=key_col, keep="first")
    return dict(zip(dedup[key_col], dedup[value_col]))


def filtered_unique(dfs_and_masks: list[tuple[pd.DataFrame, pd.Series]], column: str) -> list:
    """Codigos unicos de `column`, tomados en orden (primera fuente
    primero) y sin duplicados, igual que el patron
    EliminarDuplicadosYCopiarValores del VBA original."""
    pieces = []
    for df, mask in dfs_and_masks:
        if df.empty or column not in df.columns or mask is None or mask.empty:
            continue
        pieces.append(df.loc[mask, column])
    if not pieces:
        return []
    combined = pd.concat(pieces)
    combined = combined[combined.astype(str).str.strip() != ""]
    combined = combined.dropna()
    return combined.drop_duplicates(keep="first").tolist()
