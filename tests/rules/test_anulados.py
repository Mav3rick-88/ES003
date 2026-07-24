import pandas as pd

from es003_iva.rules.anulados import (
    _sumif_exportacion_con_bug_de_criterio,
    build_anulados_consumidores,
    build_anulados_contribuyentes,
    build_anulados_y_libro_ventas,
    build_libro_ventas_consumidores,
    build_libro_ventas_contribuyentes,
)


def _venta1():
    return pd.DataFrame(
        {
            "B": ["CF1", "CT1", "MF1", "MT1"],
            "AA": ["Anulado", "Anulado", "Movimiento Del Mes", "Movimiento Del Mes"],
            "AK": ["Consumidor Final", "Contribuyente", "Consumidor Final", "Contribuyente"],
            "V": ["v1", "v2", "v3", "v4"],
            "G": ["g1", "g2", "g3", "g4"],
            "AE": ["ae1", "ae2", "ae3", "ae4"],
            "AF": ["af1", "af2", "af3", "af4"],
            "AG": ["ag1", "ag2", "ag3", "ag4"],
            "AH": ["ah1", "ah2", "ah3", "ah4"],
            "P": ["p1", "p2", "p3", "p4"],
            "AD": ["Exenta", "Gravada", "Exenta", "Gravada"],
            "AC": ["Local", "Local", "Local", "Local"],
            "AM": ["Centroamerica", "Resto del Mundo", "Centroamerica", "Resto del Mundo"],
            "AI": [10.0, 20.0, 5.0, 8.0],
            "AJ": [1.0, 2.0, 0.5, 0.8],
            "Y": [100.0, 200.0, 50.0, 80.0],
        }
    )


def _venta2_vacia() -> pd.DataFrame:
    return pd.DataFrame(columns=_venta1().columns)


def _cuenta_21410100_vacia() -> pd.DataFrame:
    return pd.DataFrame(columns=["B", "V", "G"])


def test_build_anulados_consumidores():
    result = build_anulados_consumidores(_venta1(), _venta2_vacia(), cuenta_21410100=_cuenta_21410100_vacia())

    assert result["W"].tolist() == ["CF1"]
    assert result["X"].tolist() == ["v1"]
    assert result["Y"].tolist() == ["g1"]
    assert result["Z"].tolist() == ["ae1"]
    assert result["AA"].tolist() == ["af1"]
    assert result["AB"].tolist() == ["p1"]
    assert result["AD"].tolist() == [-100.0]  # Exenta+Local, Y=100, *-1
    assert result["AE"].tolist() == [-100.0]  # Anulado, Y=100, *-1
    assert result["AF"].tolist() == [0.0]
    assert result["AG"].tolist() == [-200.0]
    assert result["AH"].tolist() == ["Centroamerica"]


def test_build_anulados_contribuyentes_no_mariposa():
    result = build_anulados_contribuyentes(
        _venta1(), _venta2_vacia(), cuenta_21410100=_cuenta_21410100_vacia(), name_society="OTRA SOCIEDAD"
    )

    assert result["B"].tolist() == ["CT1"]
    assert result["H"].tolist() == [0.0]  # AD="Gravada", no es Exenta
    assert result["J"].tolist() == [-200.0]  # Anulado, Y=200, *-1
    assert result["K"].tolist() == [-20.0]  # AI=20, *-1
    assert result["L"].tolist() == [2.0]  # no mariposa -> suma AJ tal cual
    assert result["M"].tolist() == [0.0]
    assert result["Q"].tolist() == [0.0 + 0.0 - 200.0 - 20.0 + 2.0 + 0.0]
    assert result["R"].tolist() == ["p2"]
    assert result["S"].tolist() == ["Resto del Mundo"]


def test_build_libro_ventas_consumidores():
    monitor = pd.DataFrame({"C": ["MF1"], "D": ["4"], "E": ["monE"], "F": ["monF"], "G": ["monG"], "H": ["monH"]})

    result = build_libro_ventas_consumidores(
        _venta1(), _venta2_vacia(), cuenta_21410100=_cuenta_21410100_vacia(), monitor=monitor
    )

    assert result["AA"].tolist() == ["MF1"]
    assert result["AC"].tolist() == ["4"]
    assert result["AD"].tolist() == ["monE"]
    assert result["AH"].tolist() == ["ae3"]
    assert result["AI"].tolist() == ["af3"]
    assert result["AL"].tolist() == [-50.0]  # Exenta+Local, Y=50, *-1
    assert result["AM"].tolist() == [0.0]  # AD="Exenta", no es Gravada
    assert result["AO"].tolist() == [-50.0]
    assert result["AP"].tolist() == ["Centroamerica"]


def test_build_libro_ventas_contribuyentes_mariposa():
    monitor = pd.DataFrame({"C": ["MT1"], "D": ["4"], "E": ["monE"], "F": ["monF"], "G": ["monG"], "H": ["monH"]})
    int_21411600 = pd.DataFrame({"D": ["MT1"], "Q": [1.0]})

    result = build_libro_ventas_contribuyentes(
        _venta1(),
        _venta2_vacia(),
        cuenta_21410100=_cuenta_21410100_vacia(),
        monitor=monitor,
        int_21411600=int_21411600,
        name_society="MARIPOSA EL SALVADOR",
    )

    assert result["B"].tolist() == ["MT1"]
    assert result["L"].tolist() == [0.0]  # AD="Gravada", no es Exenta
    assert result["N"].tolist() == [-80.0]  # AC=Local, Y=80, *-1
    assert result["P"].tolist() == [0.8]  # N=-80, MT1 esta en 21411600!D -> -(-80*0.01)
    assert result["Q"].tolist() == [-0.8]  # mariposa: -(suma AJ) = -(0.8)
    assert result["O"].tolist() == [-8.0]  # AI=8, *-1
    assert result["U"].tolist() == [0.0 + 0.0 - 80.0 - 8.0 + 0.8 - 0.8]
    assert result["V"].tolist() == ["p4"]
    assert result["W"].tolist() == ["Resto del Mundo"]


def test_build_anulados_y_libro_ventas_orquesta_las_4_cubetas():
    monitor = pd.DataFrame(
        {"C": ["MF1", "MT1"], "D": ["4", "4"], "E": ["e1", "e2"], "F": ["f1", "f2"], "G": ["g1", "g2"], "H": ["h1", "h2"]}
    )
    int_21411600 = pd.DataFrame({"D": ["MT1"], "Q": [1.0]})

    result = build_anulados_y_libro_ventas(
        _venta1(),
        _venta2_vacia(),
        cuenta_21410100=_cuenta_21410100_vacia(),
        monitor=monitor,
        int_21411600=int_21411600,
        name_society="OTRA SOCIEDAD",
    )

    assert result["Anulados"]["consumidores"]["W"].tolist() == ["CF1"]
    assert result["Anulados"]["contribuyentes"]["B"].tolist() == ["CT1"]
    assert result["Libro Ventas"]["consumidores"]["AA"].tolist() == ["MF1"]
    assert result["Libro Ventas"]["contribuyentes"]["B"].tolist() == ["MT1"]


def test_sumif_exportacion_replica_bug_de_criterio_cruzado():
    venta1 = pd.DataFrame({"B": ["X1", "X2"], "Y": [0.0, 0.0], "AC": ["Local", "Local"]})
    venta2 = pd.DataFrame({"B": ["Y1", "Y2"], "Y": [100.0, 50.0], "AC": ["Exportacion", "Local"]})
    keys = pd.Series(["X1", "X2"])

    result = _sumif_exportacion_con_bug_de_criterio(venta1, venta2, keys)

    # X1 "hereda" por posicion la fila 0 de Venta 2 (Y=100, AC=Exportacion)
    # aunque X1 no es un codigo real de Venta 2: asi se comporta el bug.
    assert result.tolist() == [-100.0, 0.0]
