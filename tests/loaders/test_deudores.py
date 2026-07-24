import openpyxl

from es003_iva.loaders.deudores import load_deudores
from tests.factories import make_settings


def test_load_deudores_keeps_gaps_and_trims_to_last_row_in_column_a(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["A", "B"])  # encabezado
    ws.append(["a1", "b1"])
    ws.append([None, "b2"])  # fila con A vacia: carga2 NO la elimina (a diferencia de carga1)
    ws.append(["a3", "b3"])
    wb.save(tmp_path / "deudores.xlsx")

    settings = make_settings(folder_data=str(tmp_path) + "/", file_deudores="deudores.xlsx")

    result = load_deudores(settings)

    assert list(result.columns)[:2] == ["A", "B"]
    assert len(result) == 3  # se conservan las 3 filas, incluida la del hueco
    assert result["A"].tolist()[1] is None or str(result["A"].tolist()[1]) in ("nan", "None")


def test_load_deudores_no_data_returns_empty_frame(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["A", "B"])
    wb.save(tmp_path / "deudores.xlsx")

    settings = make_settings(folder_data=str(tmp_path) + "/", file_deudores="deudores.xlsx")

    result = load_deudores(settings)

    assert result.empty
