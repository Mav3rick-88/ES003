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
