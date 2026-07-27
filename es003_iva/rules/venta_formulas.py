"""Formulas cruzadas que dependen de varias hojas ya cargadas: las de
Venta 1/Venta 2 (carga5_dt21410100.aplicarFormulasVenta), las de la
cuenta 21410100 (aplicarFormulasIVA + orderDataIVA), las de Monitor
(carga8_Monitor.aplicarFormulas) y las de la cuenta 21411600
(carga6_Integraciones.AplicarFormulas21411600). Se agrupan en un solo
modulo porque todas comparten el mismo patron: enriquecer un DataFrame
ya cargado con columnas derivadas de un VLOOKUP/SUMIF contra otra hoja.

Modulo de alto riesgo: traduce ~25 formulas fiscales del original.
Requiere validacion fila por fila contra un mes ya cerrado en VBA (ver
el plan de migracion) antes de confiar en sus resultados.

Orden de aplicacion requerido (dependencias entre funciones):
1. apply_monitor_formulas   (Monitor necesita Fact)
2. apply_venta_formulas     (Venta necesita Monitor con columna C ya aplicada)
3. apply_21410100_formulas  (21410100 necesita Venta 1/2 con columna AI ya aplicada)
4. apply_21411600_formulas  (no depende de las anteriores, solo de Venta 1/2)
5. order_21410100           (al final, una vez que 21410100 tiene todas sus columnas)

Limitacion conocida, pendiente de validar contra la plantilla real: la
columna AA de "21410100" no la calcula carga5 - el VBA original solo
repite hacia abajo la formula que YA existiera en AA4 de la plantilla
(una formula que no aparece en ningun .cls, asi que se desconoce). Aqui
se deja intacta en vez de inventar una formula.
"""
from __future__ import annotations

import pandas as pd

from ..excel_io import is_blank_value, reorder_by_excel_column
from ._helpers import blank_if_zero, first_match_lookup, sumif, to_number, vlookup

PAISES_CENTROAMERICA = {"GT", "NI", "HN", "CR", "PA", "SV"}


def _vlookup_blank_if_zero(keys: pd.Series, table: pd.DataFrame, key_col: str, value_col: str) -> pd.Series:
    return blank_if_zero(vlookup(keys, table, key_col, value_col, default=""))


def _normalize_join_key(value):
    """Un mismo codigo (ej. 2011554) puede llegar como texto de un
    archivo Excel y como numero de otro -- pandas infiere el tipo por
    archivo de forma independiente, asi que sin esto un VLOOKUP entre
    dos hojas de origenes distintos nunca los empareja aunque
    representen el mismo valor (a diferencia de Excel/VBA). Solo
    normaliza la CLAVE de comparacion; el valor que trae el VLOOKUP
    (Nombre, NIT, NRC, etc.) no se toca."""
    if value is None:
        return None
    if isinstance(value, float):
        if pd.isna(value):
            return None
        return str(int(value)) if value.is_integer() else str(value)
    if isinstance(value, str):
        stripped = value.strip()
        return stripped or None
    return str(value)


def _normalized_key_series(series: pd.Series) -> pd.Series:
    return series.map(_normalize_join_key)


def apply_monitor_formulas(monitor: pd.DataFrame, *, fact: pd.DataFrame) -> pd.DataFrame:
    """Replica carga8_Monitor.aplicarFormulas (solo la tabla 1: columna
    C; D es la constante "4"). La tabla 2 (M/N) no aplica porque el
    loader de Monitor no la completa (ver loaders/monitor.py)."""
    df = monitor.copy()
    if df.empty:
        df["C"] = pd.Series(dtype=object)
        df["D"] = pd.Series(dtype=object)
        return df

    df["C"] = vlookup(df["A"], fact, "A", "B")
    df["D"] = "4"
    return df


def apply_venta_formulas(
    venta: pd.DataFrame,
    *,
    dm: pd.DataFrame,
    dm_deudores: pd.DataFrame,
    cuenta_21410100: pd.DataFrame,
    monitor: pd.DataFrame,
    int_21411600: pd.DataFrame,
) -> pd.DataFrame:
    """Replica carga5_dt21410100.aplicarFormulasVenta para una hoja
    Venta 1/Venta 2 ya cargada (con columnas AE/AA de loaders/venta.py).
    `monitor` debe venir con la columna C ya calculada (apply_monitor_formulas).

    Las columnas AE/AO (loaders/venta.py) y AA..AM (aqui abajo) se van
    agregando en el orden en que las calcula el codigo, no en orden
    alfabetico de letra Excel (p.ej. AE se calcula antes que AA); por eso
    se reordenan al final -- ver reorder_by_excel_column."""
    df = venta.copy()
    if df.empty:
        return df

    df["AB"] = vlookup(df["D"], dm, "A", "B")
    df["AC"] = vlookup(df["D"], dm, "A", "C")

    cuenta_21410100_b_norm = cuenta_21410100.assign(B=_normalized_key_series(cuenta_21410100["B"]))
    cuenta_match = vlookup(_normalized_key_series(df["B"]), cuenta_21410100_b_norm, "B", "D")
    df["AD"] = cuenta_match.apply(lambda v: "Gravada" if to_number(v) == 21410100 else "Exenta")

    ae_norm = _normalized_key_series(df["AE"])
    dm_deudores_a_norm = dm_deudores.assign(A=_normalized_key_series(dm_deudores["A"]))
    df["AF"] = vlookup(ae_norm, dm_deudores_a_norm, "A", "D")
    df["AG"] = _vlookup_blank_if_zero(ae_norm, dm_deudores_a_norm, "A", "X")
    df["AH"] = _vlookup_blank_if_zero(ae_norm, dm_deudores_a_norm, "A", "Y")

    y_numeric = pd.to_numeric(df["Y"], errors="coerce").fillna(0.0)
    df["AI"] = [round(y * 0.13, 2) if ad == "Gravada" else 0.0 for y, ad in zip(y_numeric, df["AD"])]

    int_match = vlookup(df["B"], int_21411600, "D", "E")
    df["AJ"] = [
        _calcular_aj(c, e, d, lookup, y)
        for c, e, d, lookup, y in zip(df["C"], df["E"], df["D"], int_match, y_numeric)
    ]

    df["AN"] = vlookup(df["B"], monitor, "C", "E", default="0")
    df["AK"] = df["AN"].apply(_clasificar_consumidor)
    df["AL"] = df["AK"]

    pais_lookup = vlookup(df["AE"], dm_deudores, "A", "C")
    df["AM"] = [
        "" if ac == "Local" else ("Centroamerica" if pais in PAISES_CENTROAMERICA else "Resto del Mundo")
        for ac, pais in zip(df["AC"], pais_lookup)
    ]

    return reorder_by_excel_column(df)


def _calcular_aj(c, e, d, int_lookup_value, y_value: float) -> float:
    if c == "S001" and to_number(e) in (10130, 10039):
        return y_value * 0.01
    if (
        c == "S003"
        and to_number(int_lookup_value) == 21411600
        and to_number(d) in (44011011, 45011011, 45011041)
    ):
        return round(y_value * 0.01, 2)
    return 0.0


def _clasificar_consumidor(an_value) -> str:
    n = to_number(an_value)
    if n == 1:
        return "Consumidor Final"
    if n in (3, 5, 0):
        return "Contribuyente"
    return "Revisar"


def apply_21411600_formulas(
    int_21411600: pd.DataFrame, *, venta1: pd.DataFrame, venta2: pd.DataFrame
) -> pd.DataFrame:
    """Replica carga6_Integraciones.AplicarFormulas21411600 (columnas T/U)."""
    df = int_21411600.copy()
    if df.empty:
        df["T"] = pd.Series(dtype=float)
        df["U"] = pd.Series(dtype=float)
        return df

    t1 = sumif(venta1, "B", df["D"], "AJ")
    t2 = sumif(venta2, "B", df["D"], "AJ")
    total = t1 + t2
    q = pd.to_numeric(df["Q"], errors="coerce").fillna(0.0)
    df["T"] = total.to_numpy()
    df["U"] = (q - total).to_numpy()
    return df


def apply_21410100_formulas(
    cuenta_21410100: pd.DataFrame,
    *,
    dm_deudores: pd.DataFrame,
    venta1: pd.DataFrame,
    venta2: pd.DataFrame,
) -> pd.DataFrame:
    """Replica carga5_dt21410100.aplicarFormulasIVA. `venta1`/`venta2`
    deben venir con su columna AI ya calculada (apply_venta_formulas). Las
    columnas AA, AB y AC no se calculan: el original tampoco las escribe
    (aplicarFormulasIVA salta de un fill-down de la propia AA4 directo a
    AD, por referencia absoluta de celda, sin tocar AB/AC). Por eso este
    DataFrame se escribe en main.py como dos bloques separados (A..Z y
    AD..AJ) en vez de uno solo contiguo desde A4 -- ver la nota en
    main.py sobre write_dataframe siendo posicional."""
    df = cuenta_21410100.copy()
    if df.empty:
        for col in ("AD", "AE", "AF", "AG", "AH"):
            df[col] = pd.Series(dtype=object)
        for col in ("AI", "AJ"):
            df[col] = pd.Series(dtype=float)
        return df

    df["AD"] = vlookup(df["E"], dm_deudores, "A", "D")
    df["AE"] = _vlookup_blank_if_zero(df["E"], dm_deudores, "A", "X")
    df["AF"] = _vlookup_blank_if_zero(df["E"], dm_deudores, "A", "Y")
    df["AG"] = df["G"].apply(_clasificar_por_codigo)

    # AH es asimetrica en el original: Venta 1 cubre S001/S003/S020/S051,
    # pero Venta 2 solo se consulta para S003. Se replica tal cual.
    lookup1 = first_match_lookup(venta1, "B", "C")
    lookup2 = first_match_lookup(venta2, "B", "C")
    codes_venta1 = {"S001", "S003", "S020", "S051"}
    df["AH"] = df["B"].apply(
        lambda b: "Registrado en Venta"
        if lookup1.get(b) in codes_venta1 or lookup2.get(b) == "S003"
        else "No Registrado en Venta"
    )

    df["AI"] = sumif(venta1, "B", df["B"], "AI") + sumif(venta2, "B", df["B"], "AI")
    df["AJ"] = pd.to_numeric(df["Y"], errors="coerce").fillna(0.0) - df["AI"]
    return df


def _clasificar_por_codigo(value) -> str:
    s = "" if is_blank_value(value) else str(value)
    if len(s) >= 8 and "F" in s:
        return "Consumidor Final"
    if len(s) >= 8 and ("C" in s or "T" in s):
        return "Contribuyente"
    return ""


def order_21410100(df: pd.DataFrame) -> pd.DataFrame:
    """Replica orderDataIVA. El original usa Header:=xlYes en un rango
    que ya arranca en la fila 4 (A4:AA...), lo que en Excel deja esa
    primera fila fija (tratada como encabezado) y solo ordena el resto.
    Se replica tal cual aunque probablemente sea un descuido del
    original (los encabezados reales del reporte estan en las filas
    1-3, no en la 4)."""
    if len(df) <= 1:
        return df.reset_index(drop=True)
    pinned = df.iloc[[0]]
    rest = df.iloc[1:].sort_values(by=["K", "G", "B"], kind="stable")
    return pd.concat([pinned, rest], ignore_index=True)
