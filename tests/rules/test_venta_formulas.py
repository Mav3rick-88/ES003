import pandas as pd

from es003_iva.rules.venta_formulas import (
    apply_21410100_formulas,
    apply_21411600_formulas,
    apply_monitor_formulas,
    apply_venta_formulas,
    order_21410100,
)


def test_apply_monitor_formulas_looks_up_fact_by_a():
    monitor = pd.DataFrame({"A": ["fact1", "fact2", "missing"]})
    fact = pd.DataFrame({"A": ["fact1", "fact2"], "B": ["valX", "valY"]})

    result = apply_monitor_formulas(monitor, fact=fact)

    assert result["C"].tolist() == ["valX", "valY", ""]
    assert result["D"].tolist() == ["4", "4", "4"]


def test_apply_venta_formulas_computes_derived_columns():
    venta = pd.DataFrame(
        {
            "B": ["BC1", "BC2"],
            "C": ["S001", "S003"],
            "D": [44011011, 99999],
            "E": [10130, 5],
            "Y": [100.0, 200.0],
            "AE": ["DEU1", "DEU2"],
        }
    )
    # "Puntos de mejora S001": AB="Nombre Cuenta" y AC="Tipo Cuenta" deben
    # salir de DM!A:B y DM!A:C respectivamente (VLOOKUP por D), sin
    # cruzarse entre si ni con AD/AE/AF (ver puntos 2-6 del documento).
    dm = pd.DataFrame({"A": [44011011], "B": ["VENTAS LOCALES TERCEROS"], "C": ["Movimiento Del Mes"]})
    dm_deudores = pd.DataFrame(
        {"A": ["DEU1", "DEU2"], "D": ["clientD1", "clientD2"], "X": [0, 5], "Y": ["GT", "US"], "C": ["GT", "US"]}
    )
    cuenta_21410100 = pd.DataFrame({"B": ["BC1", "BC2"], "D": [21410100, 99999]})
    monitor = pd.DataFrame({"C": ["BC1"], "E": [1]})
    int_21411600 = pd.DataFrame({"D": ["BC2"], "E": [21411600]})

    result = apply_venta_formulas(
        venta,
        dm=dm,
        dm_deudores=dm_deudores,
        cuenta_21410100=cuenta_21410100,
        monitor=monitor,
        int_21411600=int_21411600,
    )

    assert result["AB"].tolist() == ["VENTAS LOCALES TERCEROS", ""]
    assert result["AC"].tolist() == ["Movimiento Del Mes", ""]
    assert result["AD"].tolist() == ["Gravada", "Exenta"]
    assert result["AI"].tolist() == [13.0, 0.0]
    # BC1: C="S001" y E=10130 -> Y*0.01; BC2: D de venta (99999) no esta en la lista -> 0
    assert result["AJ"].tolist() == [1.0, 0.0]
    assert result["AF"].tolist() == ["clientD1", "clientD2"]
    assert result["AG"].tolist() == ["", 5]  # X=0 -> "" ; X=5 se conserva
    assert result["AH"].tolist() == ["GT", "US"]  # Y no numerico -> se conserva tal cual
    assert result["AN"].tolist() == [1, "0"]
    assert result["AK"].tolist() == ["Consumidor Final", "Contribuyente"]
    assert result["AL"].tolist() == result["AK"].tolist()
    assert result["AM"].tolist() == ["Centroamerica", "Resto del Mundo"]


def test_apply_venta_formulas_matches_join_keys_across_text_and_numeric_types():
    """'Puntos de mejora para la Informacion de Venta de S001': AD ('Tipo
    de Venta') salia siempre 'Exenta' (y por lo tanto AI 'Recalculo IVA
    Debito' siempre 0.00), y AF/AG/AH ('Nombre'/'NIT'/'NRC') llegaban
    vacios. Causa raiz: 'B' y 'AE' llegan como texto desde Cuadre de
    Venta, mientras que 'B' de 21410100 y 'A' de DM Deudores llegan como
    numero (son archivos Excel distintos; pandas infiere el tipo de cada
    uno por separado) -- VLOOKUP nunca los empareja aunque representen
    el mismo valor."""
    venta = pd.DataFrame(
        {
            "B": ["2011554"],  # texto, como en Cuadre de Venta
            "C": ["S001"],
            "D": [1],
            "E": [1],
            "Y": [100.0],
            "AE": ["40028922"],  # texto, codigo de cliente ya resuelto
        }
    )
    dm = pd.DataFrame({"A": [], "B": [], "C": []})
    dm_deudores = pd.DataFrame(
        {
            "A": [40028922],  # numero, como en DM Deudores
            "D": ["TIENDA MARIA CECILIA"],
            "X": ["NA"],
            "Y": ["CF"],
            "C": ["Local"],
        }
    )
    cuenta_21410100 = pd.DataFrame({"B": [2011554], "D": [21410100]})  # numero, como en el archivo 21410100
    monitor = pd.DataFrame({"C": [], "E": []})
    int_21411600 = pd.DataFrame({"D": [], "E": []})

    result = apply_venta_formulas(
        venta,
        dm=dm,
        dm_deudores=dm_deudores,
        cuenta_21410100=cuenta_21410100,
        monitor=monitor,
        int_21411600=int_21411600,
    )

    assert result["AD"].tolist() == ["Gravada"]
    assert result["AI"].tolist() == [13.0]
    assert result["AF"].tolist() == ["TIENDA MARIA CECILIA"]
    assert result["AG"].tolist() == ["NA"]
    assert result["AH"].tolist() == ["CF"]


def test_apply_venta_formulas_pais_exportador_matches_join_keys_across_types():
    """El mismo bug de tipos de
    'test_apply_venta_formulas_matches_join_keys_across_text_and_numeric_types'
    tambien rompia AM ('Pais Exportador'): el VLOOKUP contra DM Deudores!C
    seguia sin normalizar la clave aunque AF/AG/AH ya se habian arreglado,
    asi que un cliente de Centroamerica salia siempre como 'Resto del
    Mundo'."""
    venta = pd.DataFrame(
        {
            "B": ["2011554"],
            "C": ["S001"],
            "D": [1],
            "E": [1],
            "Y": [100.0],
            "AE": ["40028922"],  # texto, codigo de cliente ya resuelto
        }
    )
    dm = pd.DataFrame({"A": [], "B": [], "C": []})
    dm_deudores = pd.DataFrame(
        {
            "A": [40028922],  # numero, como en DM Deudores
            "D": ["TIENDA MARIA CECILIA"],
            "X": ["NA"],
            "Y": ["CF"],
            "C": ["GT"],  # pais Centroamerica; AC vacio (no "Local") por dm vacio
        }
    )
    cuenta_21410100 = pd.DataFrame({"B": [2011554], "D": [21410100]})
    monitor = pd.DataFrame({"C": [], "E": []})
    int_21411600 = pd.DataFrame({"D": [], "E": []})

    result = apply_venta_formulas(
        venta,
        dm=dm,
        dm_deudores=dm_deudores,
        cuenta_21410100=cuenta_21410100,
        monitor=monitor,
        int_21411600=int_21411600,
    )

    assert result["AM"].tolist() == ["Centroamerica"]


def test_apply_21411600_formulas_matches_join_keys_across_types():
    """Mismo bug de tipos: T/U de la cuenta 21411600 salian siempre 0 /
    Q completo porque sumif comparaba el 'D' numerico del archivo de
    integracion contra el 'B' de texto de Cuadre de Venta."""
    int_21411600 = pd.DataFrame({"D": [21411600123], "Q": [10.0]})
    venta1 = pd.DataFrame({"B": ["21411600123"], "AJ": [1.0]})
    venta2 = pd.DataFrame({"B": [], "AJ": []})

    result = apply_21411600_formulas(int_21411600, venta1=venta1, venta2=venta2)

    assert result["T"].tolist() == [1.0]
    assert result["U"].tolist() == [9.0]


def test_apply_21410100_formulas_matches_join_keys_across_types():
    """Mismo bug de tipos en las formulas propias de la hoja 21410100:
    AD/AE/AF (Nombre/NIT/NRC) via DM Deudores, AH ('Registrado en
    Venta') via first_match_lookup, y AI (sumif) via Venta 1/2 -- todas
    comparaban una clave numerica de un archivo contra una de texto de
    otro."""
    cuenta_21410100 = pd.DataFrame({"B": [2011554], "E": ["DEU1"], "G": ["12345678F"], "Y": [50.0]})
    dm_deudores = pd.DataFrame(
        {"A": ["DEU1"], "D": ["clientD1"], "X": [0], "Y": ["GT"], "C": ["GT"]}
    )
    venta1 = pd.DataFrame({"B": ["2011554"], "C": ["S001"], "AI": [5.0]})
    venta2 = pd.DataFrame({"B": [], "C": [], "AI": []})

    result = apply_21410100_formulas(cuenta_21410100, dm_deudores=dm_deudores, venta1=venta1, venta2=venta2)

    assert result["AD"].tolist() == ["clientD1"]
    assert result["AH"].tolist() == ["Registrado en Venta"]
    assert result["AI"].tolist() == [5.0]
    assert result["AJ"].tolist() == [45.0]


def test_apply_21411600_formulas_sums_aj_across_ventas():
    int_21411600 = pd.DataFrame({"D": ["BC1", "BC2"], "Q": [10.0, 5.0]})
    venta1 = pd.DataFrame({"B": ["BC1", "BC2"], "AJ": [1.0, 0.0]})
    venta2 = pd.DataFrame({"B": ["BC1"], "AJ": [2.0]})

    result = apply_21411600_formulas(int_21411600, venta1=venta1, venta2=venta2)

    assert result["T"].tolist() == [3.0, 0.0]
    assert result["U"].tolist() == [7.0, 5.0]


def test_apply_21410100_formulas_computes_derived_columns():
    cuenta_21410100 = pd.DataFrame(
        {
            "B": ["BC1", "BC2", "BC3"],
            "E": ["DEU1", "DEU2", "DEU3"],
            "G": ["12345678F", "1234", "12345678C"],
            "Y": [50.0, 20.0, 5.0],
        }
    )
    dm_deudores = pd.DataFrame(
        {"A": ["DEU1", "DEU2"], "D": ["clientD1", "clientD2"], "X": [0, 5], "Y": ["GT", "US"], "C": ["GT", "US"]}
    )
    venta1 = pd.DataFrame({"B": ["BC1", "BC2"], "C": ["S001", "S099"], "AI": [5.0, 3.0]})
    venta2 = pd.DataFrame({"B": ["BC2"], "C": ["S003"], "AI": [2.0]})

    result = apply_21410100_formulas(cuenta_21410100, dm_deudores=dm_deudores, venta1=venta1, venta2=venta2)

    assert result["AG"].tolist() == ["Consumidor Final", "", "Contribuyente"]
    assert result["AH"].tolist() == ["Registrado en Venta", "Registrado en Venta", "No Registrado en Venta"]
    assert result["AI"].tolist() == [5.0, 5.0, 0.0]
    assert result["AJ"].tolist() == [45.0, 15.0, 5.0]


def test_order_21410100_pins_first_row_and_sorts_the_rest():
    df = pd.DataFrame(
        {
            "K": [3, 1, 2, 1],
            "G": ["z", "a", "m", "b"],
            "B": ["x", "x", "x", "x"],
        }
    )

    result = order_21410100(df)

    assert result["K"].tolist() == [3, 1, 1, 2]
    assert result["G"].tolist() == ["z", "a", "b", "m"]
