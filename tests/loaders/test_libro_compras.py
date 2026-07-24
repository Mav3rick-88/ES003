import openpyxl

from es003_iva.loaders.libro_compras import load_libro_compras
from tests.factories import make_settings


def test_load_libro_compras_stops_at_first_gap_in_column_d_like_end_xldown(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["h1", "h2", "h3", "h4", "h5", "h6"])  # fila 1: encabezado (ignorado)
    ws.append([None] * 6)  # fila 2
    ws.append([None] * 6)  # fila 3
    ws.append(["a4", "b4", "c4", "d4", "e4", "f4"])  # fila 4: inicio de datos
    ws.append(["a5", "b5", "c5", "d5", "e5", "f5"])  # fila 5
    ws.append(["a6", "b6", "c6", None, "e6", "f6"])  # fila 6: D vacia -> corta el bloque
    ws.append(["a7", "b7", "c7", "d7", "e7", "f7"])  # fila 7: no deberia incluirse
    wb.save(tmp_path / "libro_compras.xlsx")

    settings = make_settings(
        folder_libro_compras=str(tmp_path) + "/", file_libro_compras="libro_compras.xlsx"
    )

    result = load_libro_compras(settings)

    assert list(result.columns) == ["B", "C", "D", "E", "F"]
    assert len(result) == 2
    assert result["B"].tolist() == ["b4", "b5"]
    assert result["D"].tolist() == ["d4", "d5"]


def test_load_libro_compras_no_data_in_d4_returns_empty(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    for _ in range(4):
        ws.append([None] * 6)
    wb.save(tmp_path / "libro_compras.xlsx")

    settings = make_settings(
        folder_libro_compras=str(tmp_path) + "/", file_libro_compras="libro_compras.xlsx"
    )

    result = load_libro_compras(settings)

    assert result.empty
