import openpyxl

from es003_iva.excel_io import excel_col_to_index
from es003_iva.loaders.facturas_deudores import load_facturas_deudores
from tests.factories import make_settings

WIDTH = 13  # hasta columna M (indice 12)


def _row(values: dict[str, object]) -> list:
    row: list[object] = [None] * WIDTH
    for col, value in values.items():
        row[excel_col_to_index(col)] = value
    return row


def _write_file(path, data_rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(_row({}))  # encabezado, no se usa
    for values in data_rows:
        ws.append(_row(values))
    wb.save(path)


def test_load_facturas_deudores_appends_pa_then_pc(tmp_path):
    _write_file(tmp_path / "pa.xlsx", [{"A": "x1", "B": "b1", "L": "l1"}])
    _write_file(tmp_path / "pc.xlsx", [{"A": "x2", "B": "b2", "L": "l2"}, {"A": "x3", "B": "b3", "L": "l3"}])

    settings = make_settings(
        folder_data=str(tmp_path) + "/",
        file_facturas_deudores_pa="pa.xlsx",
        file_facturas_deudores_pc="pc.xlsx",
    )

    result = load_facturas_deudores(settings)

    assert list(result.columns) == ["A", "B"]
    assert result["A"].tolist() == ["l1", "l2", "l3"]  # destino A = origen L
    assert result["B"].tolist() == ["b1", "b2", "b3"]  # destino B = origen B


def test_load_facturas_deudores_skips_missing_file(tmp_path):
    _write_file(tmp_path / "pa.xlsx", [{"A": "x1", "B": "b1", "L": "l1"}])
    # "pc.xlsx" no existe

    settings = make_settings(
        folder_data=str(tmp_path) + "/",
        file_facturas_deudores_pa="pa.xlsx",
        file_facturas_deudores_pc="pc.xlsx",
    )

    result = load_facturas_deudores(settings)

    assert result["B"].tolist() == ["b1"]
