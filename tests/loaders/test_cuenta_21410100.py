import openpyxl

from es003_iva.loaders.cuenta_21410100 import load_cuenta_21410100
from tests.factories import make_settings


def _write_source(path, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    for row in rows:
        ws.append(row)
        
    wb.save(path)


def test_load_cuenta_21410100_appends_file1_then_file2(tmp_path):
    _write_source(
        tmp_path / "21410100 1.XLSX",
        [["h1", "h2"], [None, None], ["a3", "b3"], ["a4", "b4"]],
    )
    _write_source(
        tmp_path / "21410100 2.XLSX",
        [["h1", "h2"], [None, None], ["a3b", "b3b"]],
    )

    settings = make_settings(folder_data=str(tmp_path) + "/", file_21410100="21410100 **num**.XLSX")

    result = load_cuenta_21410100(settings)

    assert result["A"].tolist() == ["a3", "a4", "a3b"]


def test_load_cuenta_21410100_missing_files_returns_empty(tmp_path):
    settings = make_settings(folder_data=str(tmp_path) + "/", file_21410100="21410100 **num**.XLSX")

    result = load_cuenta_21410100(settings)

    assert result.empty
    assert "A" in result.columns and "Z" in result.columns
