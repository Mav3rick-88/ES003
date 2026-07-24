import openpyxl

from es003_iva.loaders.integraciones import load_integraciones
from tests.factories import make_settings


def _write_detalle_cuenta(path, data_rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Detalle Cuenta"
    # Relleno no vacio ("_") en todas las columnas para forzar que la hoja
    # realmente ocupe hasta la columna S; con None u "" openpyxl no deja
    # rastro de la celda y la hoja "encoge" al releerla con pandas.
    for _ in range(7):  # filas 1-7: encabezados/otros, sin usar
        ws.append(["_"] * 19)
    for row in data_rows:
        ws.append([value if value is not None else "_" for value in row])
    wb.save(path)


def test_load_integraciones_reads_each_account_from_row_8(tmp_path):
    # openpyxl no puede escribir .xlsb; se usa .xlsx para el test (el
    # loader elige el motor de lectura segun la extension configurada).
    settings = make_settings(
        folder_integraciones=str(tmp_path) + "/", file_int_percepcion_iva="21411600.xlsx"
    )

    _write_detalle_cuenta(
        tmp_path / settings.file_int_percepcion_iva,
        [["a8"] + [None] * 18, ["a9"] + [None] * 18],
    )

    result = load_integraciones(settings)

    assert set(result.keys()) == {
        "21411600",
        "21410700",
        "13210500",
        "13210400",
        "13210300",
        "13210200",
        "13210100",
    }
    assert result["21411600"]["A"].tolist() == ["a8", "a9"]
    # las demas cuentas no tienen archivo en el tmp_path -> vacias
    assert result["21410700"].empty
    assert list(result["21410700"].columns) == list(result["21411600"].columns)


def test_load_integraciones_missing_detalle_cuenta_sheet_returns_empty(tmp_path):
    settings = make_settings(
        folder_integraciones=str(tmp_path) + "/", file_int_percepcion_iva="21411600.xlsx"
    )

    wb = openpyxl.Workbook()
    ws_otra = wb.active
    assert ws_otra is not None
    ws_otra.title = "Otra Hoja"
    wb.save(tmp_path / settings.file_int_percepcion_iva)

    result = load_integraciones(settings)

    assert result["21411600"].empty
