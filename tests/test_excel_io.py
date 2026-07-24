import openpyxl
import pytest

from es003_iva.excel_io import (
    excel_col_to_index,
    excel_range,
    join_path,
    last_row_by_column,
    read_excel_raw,
)


@pytest.fixture
def sample_xlsx(tmp_path):
    path = tmp_path / "sample.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Hoja1"
    # Fila 1: encabezado; filas 2-4: datos en A..C; fila 5 en blanco en A
    ws.append(["Col A", "Col B", "Col C"])
    ws.append(["a1", "b1", 1])
    ws.append(["a2", "b2", 2])
    ws.append(["a3", "b3", 3])
    ws.append([None, None, None])
    wb.save(path)
    return path


def test_excel_col_to_index():
    assert excel_col_to_index("A") == 0
    assert excel_col_to_index("C") == 2
    assert excel_col_to_index("Z") == 25
    assert excel_col_to_index("AA") == 26
    assert excel_col_to_index("AT") == 45


def test_join_path():
    assert str(join_path(r"C:\carpeta", "archivo.xlsx")) == r"C:\carpeta\archivo.xlsx"
    assert str(join_path(r"C:\carpeta\\", "archivo.xlsx")) == r"C:\carpeta\archivo.xlsx"


def test_read_excel_raw_preserves_excel_row_column_alignment(sample_xlsx):
    df = read_excel_raw(sample_xlsx)

    # fila Excel 2 (indice 1) columna A (indice 0) = "a1"
    assert df.iloc[1, 0] == "a1"
    # fila Excel 1 (indice 0) es el encabezado, no se descarta
    assert df.iloc[0, 0] == "Col A"


def test_excel_range_matches_vba_style_slice(sample_xlsx):
    df = read_excel_raw(sample_xlsx)

    # Equivalente a Range("A2:C4")
    rng = excel_range(df, "A", 2, "C", 4)

    assert rng.shape == (3, 3)
    assert rng.iloc[0, 0] == "a1"
    assert rng.iloc[2, 2] == 3


def test_read_excel_raw_blanks_excel_error_literals(tmp_path):
    """Puntos de mejora S001, punto 1: registros que deben venir vacios
    (p.ej. columnas Doc.comp./Clave ref./Orden del Cuadre de Venta) no
    deben arrastrar el texto de error de Excel (#NUM!, #N/A, etc.) tal
    cual al reporte -- read_excel_raw ya los enmascara a NaN/blanco."""
    path = tmp_path / "con_errores.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["Col A", "Col B"])
    ws.append(["#NUM!", "ok"])
    ws.append(["#N/A", "#REF!"])
    wb.save(path)

    df = read_excel_raw(path)

    assert df.iloc[1, 0] is None or str(df.iloc[1, 0]) == "nan"
    assert df.iloc[1, 1] == "ok"
    assert df.iloc[2, 0] is None or str(df.iloc[2, 0]) == "nan"
    assert df.iloc[2, 1] is None or str(df.iloc[2, 1]) == "nan"


def test_last_row_by_column_emulates_end_xlup(sample_xlsx):
    df = read_excel_raw(sample_xlsx)

    # Columna A tiene datos en filas Excel 1..4 (5 esta vacia)
    assert last_row_by_column(df, "A") == 4

    # Columna inexistente (mas alla del rango) cae al header_rows
    assert last_row_by_column(df, "Z", header_rows=1) == 1
