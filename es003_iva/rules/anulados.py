"""Motor de clasificacion final de documentos -> hojas "Anulados" y
"Libro Ventas". Equivalente a carga7_LibroVenta_Anulados.FiltrarDatos
(las funciones EliminarDuplicadosYCopiarValores/EliminarFilas/
aplicarFormulas del original).

Es el modulo de mayor riesgo fiscal de todo el refactor: traduce ~60
celdas de formula repartidas en 4 "cubetas" de documentos. Requiere
validacion fila por fila contra un mes ya cerrado en VBA antes de
confiar en sus resultados (ver el plan de migracion).

Las 4 cubetas, segun las columnas AA (Anulado/Movimiento Del Mes/Pago
Mes Anterior, de loaders/venta.py) y AK (Consumidor Final/Contribuyente/
Revisar, de rules/venta_formulas.py) de Venta 1 + Venta 2:

  | AA                  | AK                          | hoja         | bloque
  |---------------------|------------------------------|--------------|-------
  | Anulado             | Consumidor Final              | Anulados     | consumidores (col. W..AH)
  | Anulado             | Contribuyente o Revisar       | Anulados     | contribuyentes (col. B..S)
  | Movimiento Del Mes  | Consumidor Final              | Libro Ventas | consumidores (col. AA..AP)
  | Movimiento Del Mes  | Contribuyente                 | Libro Ventas | contribuyentes (col. B..W)

(Notese la asimetria: la cubeta "Anulado" incluye "Revisar" junto con
Contribuyente, pero la cubeta "Movimiento Del Mes" no; es igual en el
VBA original.)

Cada hoja real ("Anulados", "Libro Ventas") tiene asi dos bloques de
columnas independientes y de largo distinto (igual que "Rev Anulados"
en loaders/venta.py): se modelan como DataFrames separados.

Limitaciones conocidas, heredadas del original (no son errores de esta
traduccion, se preservan por fidelidad):
- Las columnas AA/AB/AC de "21410100" son desconocidas (ver
  rules/venta_formulas.py); los VLOOKUP que las usan simplemente
  encuentran esa fuente vacia y siguen con el resto de la cadena.
- Las formulas de "Exportacion" en las cubetas de Contribuyentes
  (columnas I y M) cruzan, en el VBA original, la columna B de Venta 1
  con la columna Y/AC de Venta 2 (un desajuste que parece un error de
  copiar-pegar). Se replica identico, sin corregirlo.
"""
from __future__ import annotations

import pandas as pd

from ._helpers import blank_if_zero, column_or_empty, filtered_unique, sumifs, vlookup, vlookup_chain

MARIPOSA_EL_SALVADOR = "MARIPOSA EL SALVADOR"


def _select_keys(venta1: pd.DataFrame, venta2: pd.DataFrame, aa_value: str, ak_values: set[str]) -> list:
    def mask(df: pd.DataFrame) -> pd.Series:
        return (column_or_empty(df, "AA") == aa_value) & column_or_empty(df, "AK").isin(ak_values)

    return filtered_unique([(venta1, mask(venta1)), (venta2, mask(venta2))], "B")


def _sumif_exportacion_con_bug_de_criterio(venta1: pd.DataFrame, venta2: pd.DataFrame, keys: pd.Series) -> pd.Series:
    """Replica el SUMIFS de "Exportacion" de las cubetas Contribuyentes
    (columnas I/M), que en el VBA original usa la columna B de Venta 1
    como criterio pero suma/filtra Venta 2!Y / Venta 2!AC. Como ambas
    son referencias a columna completa en Excel, el emparejamiento real
    es por fila absoluta de hoja (no por codigo de cliente); como ambas
    hojas empiezan sus datos en la misma fila del reporte, replicarlo
    como un emparejamiento posicional (Venta1 fila N con Venta2 fila N)
    es fiel al comportamiento original."""
    venta1_b = venta1["B"] if not venta1.empty and "B" in venta1.columns else venta2.get("B")
    venta2_con_b_de_venta1 = venta2.assign(B=venta1_b) if not venta2.empty else venta2
    return sumifs(venta1, "B", keys, "Y", {"AC": "Exportacion"}) * -1 + sumifs(
        venta2_con_b_de_venta1, "B", keys, "Y", {"AC": "Exportacion"}
    ) * -1


def build_anulados_consumidores(
    venta1: pd.DataFrame, venta2: pd.DataFrame, *, cuenta_21410100: pd.DataFrame
) -> pd.DataFrame:
    """Hoja "Anulados", bloque de columnas W..AH (clave: codigo de cliente).

    No se calcula la columna AC: carga7.aplicarFormulas("ANULADO-CONSUMIDORES")
    tampoco la escribe en el original (salta de AB a AD por referencia
    absoluta de celda). Se preserva ese hueco tal cual; ver el split de
    escritura en main.py (write_dataframe es posicional, no por nombre de
    columna, asi que este DataFrame no debe fusionarse en un unico bloque
    contiguo con AD..AH al escribirse)."""
    codes = _select_keys(venta1, venta2, "Anulado", {"Consumidor Final"})
    w = pd.Series(codes, dtype=object)

    x = vlookup_chain(w, [(venta1, "B", "V"), (venta2, "B", "V"), (cuenta_21410100, "B", "V")])
    y = vlookup_chain(w, [(venta1, "B", "G"), (venta2, "B", "G"), (cuenta_21410100, "B", "G")])
    z = vlookup_chain(w, [(venta1, "B", "AE"), (venta2, "B", "AE"), (cuenta_21410100, "B", "AA")])
    aa = vlookup_chain(w, [(venta1, "B", "AF"), (venta2, "B", "AF"), (cuenta_21410100, "B", "AB")])
    ab = blank_if_zero(vlookup_chain(w, [(venta1, "B", "P"), (venta2, "B", "P")], default=""))

    ad = (sumifs(venta1, "B", w, "Y", {"AD": "Exenta", "AC": "Local"}) + sumifs(venta2, "B", w, "Y", {"AD": "Exenta", "AC": "Local"})) * -1
    ae = (sumifs(venta1, "B", w, "Y", {"AA": "Anulado"}) + sumifs(venta2, "B", w, "Y", {"AA": "Anulado"})) * -1
    af = (sumifs(venta1, "B", w, "Y", {"AC": "Exportacion"}) + sumifs(venta2, "B", w, "Y", {"AC": "Exportacion"})) * -1
    ag = ad + ae + af
    ah = vlookup_chain(w, [(venta1, "B", "AM")], default="")

    return pd.DataFrame(
        {"W": w, "X": x, "Y": y, "Z": z, "AA": aa, "AB": ab, "AD": ad, "AE": ae, "AF": af, "AG": ag, "AH": ah}
    )


def build_anulados_contribuyentes(
    venta1: pd.DataFrame, venta2: pd.DataFrame, *, cuenta_21410100: pd.DataFrame, name_society: str
) -> pd.DataFrame:
    """Hoja "Anulados", bloque de columnas B..S (clave: codigo de cliente)."""
    codes = _select_keys(venta1, venta2, "Anulado", {"Contribuyente", "Revisar"})
    b = pd.Series(codes, dtype=object)

    c = vlookup_chain(b, [(venta1, "B", "V"), (venta2, "B", "V"), (cuenta_21410100, "B", "V")])
    d = vlookup_chain(b, [(venta1, "B", "G"), (venta2, "B", "G"), (cuenta_21410100, "B", "G")])
    e = vlookup_chain(b, [(venta1, "B", "AF"), (venta2, "B", "AF"), (cuenta_21410100, "B", "AB")])
    f = vlookup_chain(b, [(venta1, "B", "AG"), (venta2, "B", "AG"), (cuenta_21410100, "B", "AC")])
    g = vlookup_chain(b, [(venta1, "B", "AH"), (venta2, "B", "AH"), (cuenta_21410100, "B", "AD")])

    h = sumifs(venta1, "B", b, "Y", {"AD": "Exenta"}) + sumifs(venta2, "B", b, "Y", {"AD": "Exenta"})
    i = _sumif_exportacion_con_bug_de_criterio(venta1, venta2, b)
    j = (sumifs(venta1, "B", b, "Y", {"AA": "Anulado"}) + sumifs(venta2, "B", b, "Y", {"AA": "Anulado"})) * -1
    k = (sumifs(venta1, "B", b, "AI", {}) + sumifs(venta2, "B", b, "AI", {})) * -1

    es_mariposa = name_society == MARIPOSA_EL_SALVADOR
    suma_aj = sumifs(venta1, "B", b, "AJ", {}) + sumifs(venta2, "B", b, "AJ", {})
    l = pd.Series([0.0] * len(b), index=b.index) if es_mariposa else suma_aj
    m = (suma_aj * -1) if es_mariposa else pd.Series([0.0] * len(b), index=b.index)
    n = pd.Series(["0"] * len(b), index=b.index)
    o = pd.Series(["0"] * len(b), index=b.index)
    p = pd.Series(["0"] * len(b), index=b.index)
    q = h + i + j + k + l + m + pd.to_numeric(n, errors="coerce") + pd.to_numeric(o, errors="coerce") + pd.to_numeric(p, errors="coerce")

    r = blank_if_zero(vlookup_chain(b, [(venta1, "B", "P"), (venta2, "B", "P")], default=""))
    s = vlookup_chain(b, [(venta1, "B", "AM")], default="")

    return pd.DataFrame(
        {"B": b, "C": c, "D": d, "E": e, "F": f, "G": g, "H": h, "I": i, "J": j, "K": k, "L": l, "M": m, "N": n, "O": o, "P": p, "Q": q, "R": r, "S": s}
    )


def build_libro_ventas_consumidores(
    venta1: pd.DataFrame, venta2: pd.DataFrame, *, cuenta_21410100: pd.DataFrame, monitor: pd.DataFrame
) -> pd.DataFrame:
    """Hoja "Libro Ventas", bloque de columnas AA..AP (clave: codigo de cliente)."""
    codes = _select_keys(venta1, venta2, "Movimiento Del Mes", {"Consumidor Final"})
    aa = pd.Series(codes, dtype=object)

    ab = vlookup_chain(aa, [(venta1, "B", "V"), (venta2, "B", "V"), (cuenta_21410100, "B", "V")])
    ac = vlookup(aa, monitor, "C", "D")
    ad = vlookup(aa, monitor, "C", "E")
    ae = vlookup(aa, monitor, "C", "F")
    af = vlookup(aa, monitor, "C", "G")
    ag = vlookup(aa, monitor, "C", "H")
    ah = vlookup_chain(aa, [(venta1, "B", "AE"), (venta2, "B", "AE"), (cuenta_21410100, "B", "AA")])
    ai = vlookup_chain(aa, [(venta1, "B", "AF"), (venta2, "B", "AF"), (cuenta_21410100, "B", "AB")])
    aj = blank_if_zero(vlookup_chain(aa, [(venta1, "B", "P"), (venta2, "B", "P")], default=""))
    ak = pd.Series(["0"] * len(aa), index=aa.index)

    al = (sumifs(venta1, "B", aa, "Y", {"AD": "Exenta", "AC": "Local"}) + sumifs(venta2, "B", aa, "Y", {"AD": "Exenta", "AC": "Local"})) * -1
    am = (sumifs(venta1, "B", aa, "Y", {"AD": "Gravada", "AC": "Local"}) + sumifs(venta2, "B", aa, "Y", {"AD": "Gravada", "AC": "Local"})) * -1
    an = (sumifs(venta1, "B", aa, "Y", {"AC": "Exportacion"}) + sumifs(venta2, "B", aa, "Y", {"AC": "Exportacion"})) * -1
    ao = al + am + an
    ap = vlookup_chain(aa, [(venta1, "B", "AM"), (venta2, "B", "AM")], default="")

    return pd.DataFrame(
        {
            "AA": aa, "AB": ab, "AC": ac, "AD": ad, "AE": ae, "AF": af, "AG": ag,
            "AH": ah, "AI": ai, "AJ": aj, "AK": ak, "AL": al, "AM": am, "AN": an, "AO": ao, "AP": ap,
        }
    )


def build_libro_ventas_contribuyentes(
    venta1: pd.DataFrame, venta2: pd.DataFrame, *, cuenta_21410100: pd.DataFrame, monitor: pd.DataFrame, int_21411600: pd.DataFrame, name_society: str
) -> pd.DataFrame:
    """Hoja "Libro Ventas", bloque de columnas B..W (clave: codigo de cliente)."""
    codes = _select_keys(venta1, venta2, "Movimiento Del Mes", {"Contribuyente"})
    b = pd.Series(codes, dtype=object)

    c = vlookup_chain(b, [(venta1, "B", "V"), (venta2, "B", "V"), (cuenta_21410100, "B", "V")])
    d = vlookup(b, monitor, "C", "D")
    e = vlookup(b, monitor, "C", "E")
    f = vlookup(b, monitor, "C", "F")
    g = vlookup(b, monitor, "C", "G")
    h = vlookup(b, monitor, "C", "H")
    i = vlookup_chain(b, [(venta1, "B", "AF"), (venta2, "B", "AF"), (cuenta_21410100, "B", "AB")])
    j = vlookup_chain(b, [(venta1, "B", "AG"), (venta2, "B", "AG"), (cuenta_21410100, "B", "AC")])
    k = vlookup_chain(b, [(venta1, "B", "AH"), (venta2, "B", "AH"), (cuenta_21410100, "B", "AD")])

    l = sumifs(venta1, "B", b, "Y", {"AD": "Exenta"}) + sumifs(venta2, "B", b, "Y", {"AD": "Exenta"})
    m = _sumif_exportacion_con_bug_de_criterio(venta1, venta2, b)
    n = (sumifs(venta1, "B", b, "Y", {"AC": "Local"}) + sumifs(venta2, "B", b, "Y", {"AC": "Local"})) * -1
    o = (sumifs(venta1, "B", b, "AI", {}) + sumifs(venta2, "B", b, "AI", {})) * -1

    int_codes = set(int_21411600["D"]) if not int_21411600.empty and "D" in int_21411600.columns else set()
    p = pd.Series(
        [0.0 if nv == 0 else (-(nv * 0.01) if code in int_codes else 0.0) for nv, code in zip(n, b)],
        index=b.index,
    )

    es_mariposa = name_society == MARIPOSA_EL_SALVADOR
    if es_mariposa:
        suma_aj = (sumifs(venta1, "B", b, "AJ", {}) + sumifs(venta2, "B", b, "AJ", {})) * -1
        q = suma_aj
    else:
        q = pd.Series([0.0] * len(b), index=b.index)

    r = pd.Series(["0"] * len(b), index=b.index)
    s = pd.Series(["0"] * len(b), index=b.index)
    t = pd.Series(["0"] * len(b), index=b.index)
    u = l + m + n + o + p + q + pd.to_numeric(r, errors="coerce") + pd.to_numeric(s, errors="coerce") + pd.to_numeric(t, errors="coerce")

    v = blank_if_zero(vlookup_chain(b, [(venta1, "B", "P"), (venta2, "B", "P")], default=""))
    w = vlookup_chain(b, [(venta1, "B", "AM"), (venta2, "B", "AM")], default="")

    return pd.DataFrame(
        {
            "B": b, "C": c, "D": d, "E": e, "F": f, "G": g, "H": h, "I": i, "J": j, "K": k,
            "L": l, "M": m, "N": n, "O": o, "P": p, "Q": q, "R": r, "S": s, "T": t, "U": u, "V": v, "W": w,
        }
    )


def build_anulados_y_libro_ventas(
    venta1: pd.DataFrame,
    venta2: pd.DataFrame,
    *,
    cuenta_21410100: pd.DataFrame,
    monitor: pd.DataFrame,
    int_21411600: pd.DataFrame,
    name_society: str,
) -> dict[str, dict[str, pd.DataFrame]]:
    """Orquesta las 4 cubetas. `venta1`/`venta2` deben venir con todas las
    columnas de rules/venta_formulas.apply_venta_formulas ya aplicadas."""
    return {
        "Anulados": {
            "consumidores": build_anulados_consumidores(venta1, venta2, cuenta_21410100=cuenta_21410100),
            "contribuyentes": build_anulados_contribuyentes(
                venta1, venta2, cuenta_21410100=cuenta_21410100, name_society=name_society
            ),
        },
        "Libro Ventas": {
            "consumidores": build_libro_ventas_consumidores(
                venta1, venta2, cuenta_21410100=cuenta_21410100, monitor=monitor
            ),
            "contribuyentes": build_libro_ventas_contribuyentes(
                venta1,
                venta2,
                cuenta_21410100=cuenta_21410100,
                monitor=monitor,
                int_21411600=int_21411600,
                name_society=name_society,
            ),
        },
    }
