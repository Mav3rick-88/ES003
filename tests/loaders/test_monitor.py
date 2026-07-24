import openpyxl

from es003_iva.excel_io import excel_col_to_index
from es003_iva.loaders.monitor import load_monitor
from tests.factories import make_settings

WIDTH = 16  # hasta columna P (indice 15)


def _row(values: dict[str, object]) -> list:
    row: list[object] = [None] * WIDTH
    for col, value in values.items():
        row[excel_col_to_index(col)] = value
    return row


def _write_monitor_file(path, data_rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(_row({}))  # encabezado (fila 1), no se usa
    for values in data_rows:
        ws.append(_row(values))
    wb.save(path)


def test_load_monitor_concatenates_sequential_files_with_column_remap(tmp_path):
    _write_monitor_file(
        tmp_path / "Monitor 1.xlsx",
        [
            {"C": "c1", "K": "k1", "H": "h1", "G": "g1", "P": "p1", "F": "f1"},
            {"C": "c2", "K": "k2", "H": "h2", "G": "g2", "P": "p2", "F": "f2"},
        ],
    )
    _write_monitor_file(
        tmp_path / "Monitor 2.xlsx",
        [{"C": "c3", "K": "k3", "H": "h3", "G": "g3", "P": "p3", "F": "f3"}],
    )
    # no existe "Monitor 3.xlsx": el loop debe detenerse ahi

    settings = make_settings(folder_data=str(tmp_path) + "/", file_monitor="Monitor +num+.xlsx")

    result = load_monitor(settings)

    assert list(result.columns) == ["A", "B", "E", "F", "G", "H"]
    assert result["A"].tolist() == ["c1", "c2", "c3"]
    assert result["B"].tolist() == ["k1", "k2", "k3"]
    assert result["E"].tolist() == ["h1", "h2", "h3"]
    assert result["F"].tolist() == ["g1", "g2", "g3"]
    assert result["G"].tolist() == ["p1", "p2", "p3"]
    assert result["H"].tolist() == ["f1", "f2", "f3"]


def test_load_monitor_no_files_returns_empty_frame(tmp_path):
    settings = make_settings(folder_data=str(tmp_path) + "/", file_monitor="Monitor +num+.xlsx")

    result = load_monitor(settings)

    assert result.empty
    assert list(result.columns) == ["A", "B", "E", "F", "G", "H"]
