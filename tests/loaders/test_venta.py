import openpyxl

from es003_iva.excel_io import excel_col_to_index
from es003_iva.loaders.venta import load_venta
from tests.factories import make_settings

WIDTH = 26  # columnas A..Z


def _row(values: dict[str, object]) -> list:
    row: list[object] = [None] * WIDTH
    for col, value in values.items():
        row[excel_col_to_index(col)] = value
    return row


def _write_cuadre_venta(path):
    wb = openpyxl.Workbook()

    ws1 = wb.active
    assert ws1 is not None
    ws1.title = "Cuadre de Venta 1"
    ws1.append(_row({}))  # fila 1: encabezado, no se usa
    # REF1: se anula entre Venta 1 (100) y Venta 2 (-100)
    ws1.append(_row({"A": "doc1", "B": "C0001", "E": "DescA", "G": "REF1", "Y": 100, "L": "#NAME?", "V": "V1"}))
    # REF2: fila marcada IP -> Pago Mes Anterior, sin importar el neto
    ws1.append(_row({"A": "doc2", "B": "C0002", "E": "DescB", "G": "REF2", "Y": 50, "I": "IP", "L": "100", "V": "V2"}))
    # REF3: columna X marcada -> Anulado por flag explicito, aunque el neto no sea cero.
    # E tiene 8+ caracteres a proposito: el filtro de clientesVenta mide la
    # longitud de E (no la del codigo de cliente B, aunque aqui tambien sea largo).
    ws1.append(
        _row(
            {
                "A": "doc3",
                "B": "LONGCODE1",
                "E": "DescripcionLarga",
                "G": "REF3",
                "Y": 10,
                "X": "flag",
                "L": "200",
                "V": "V3",
            }
        )
    )

    ws2 = wb.create_sheet("Cuadre de Venta 2")
    ws2.append(_row({}))
    ws2.append(_row({"A": "doc4", "B": "C0001", "E": "DescA2", "G": "REF1", "Y": -100, "V": "V1b"}))
    ws2.append(_row({"A": "doc5", "B": "C0003", "E": "DescD", "G": "REF2", "Y": 10, "V": "V4"}))

    wb.save(path)


def test_load_venta_classifies_anulados_and_resolves_cliente(tmp_path):
    # Se guarda en .xlsx para el test (openpyxl no puede escribir .xlsb);
    # el loader elige el motor de lectura segun la extension configurada
    # en Settings, asi que esto no afecta la logica que se esta probando.
    _write_cuadre_venta(tmp_path / "cuadre.xlsx")
    settings = make_settings(folder_principal=str(tmp_path) + "/", file_cuadre_ventas="cuadre.xlsx")

    result = load_venta(settings)

    venta1 = result["Venta 1"]
    venta2 = result["Venta 2"]
    rev_anulados = result["Rev Anulados"]

    # replaceValues: "#NAME?" en columna L se limpia
    assert venta1.loc[0, "L"] == ""

    # AE: el filtro de clientesVenta mide LEN(E), no LEN(B) (codigo de
    # cliente); doc3 tiene E con 8+ caracteres -> no se resuelve.
    assert venta1.loc[0, "AE"] == "DescA"
    assert venta1.loc[1, "AE"] == "DescB"
    assert venta1.loc[2, "AE"] == ""

    # AA: REF1 se anula por neto cero entre las dos hojas
    assert venta1.loc[0, "AA"] == "Anulado"
    assert venta2.loc[0, "AA"] == "Anulado"
    # REF2 en Venta 1 tiene I="IP" -> Pago Mes Anterior, pese a no anularse
    assert venta1.loc[1, "AA"] == "Pago Mes Anterior"
    # REF2 en Venta 2 (sin IP) sigue la clasificacion por neto (60 != 0)
    assert venta2.loc[1, "AA"] == "Movimiento Del Mes"
    # REF3 tiene columna X marcada -> Anulado por flag, aunque el neto (10) no sea cero
    assert venta1.loc[2, "AA"] == "Anulado"

    # AO ("Clasificacion Anulados", punto 10 de "Puntos de mejora S001"):
    # misma clasificacion que AA pero mirando el neto agregado por
    # referencia (columna G), no la fila individual.
    assert venta1.loc[0, "AO"] == "Anulado"
    assert venta1.loc[1, "AO"] == "Movimiento del Mes"
    assert venta1.loc[2, "AO"] == "Movimiento del Mes"

    referencias = rev_anulados["referencias"]
    ref_lookup = dict(zip(referencias["A"], referencias["C"]))
    assert ref_lookup["REF1"] == "Anulado"
    assert ref_lookup["REF2"] == "Movimiento del Mes"
    assert ref_lookup["REF3"] == "Movimiento del Mes"

    anulados_cliente = rev_anulados["anulados_cliente"]
    assert anulados_cliente["F"].tolist() == ["C0001"]
    assert anulados_cliente["H"].tolist() == [0.0]

    flag_cliente = rev_anulados["flag_cliente"]
    assert flag_cliente["K"].tolist() == ["LONGCODE1"]
    assert flag_cliente["M"].tolist() == [10.0]


def test_load_venta_missing_source_sheets_returns_empty_frames(tmp_path):
    wb = openpyxl.Workbook()
    ws_otra = wb.active
    assert ws_otra is not None
    ws_otra.title = "Otra Hoja"
    wb.save(tmp_path / "cuadre.xlsx")

    settings = make_settings(folder_principal=str(tmp_path) + "/", file_cuadre_ventas="cuadre.xlsx")

    result = load_venta(settings)

    assert result["Venta 1"].empty
    assert result["Venta 2"].empty
    assert result["Rev Anulados"]["referencias"].empty
