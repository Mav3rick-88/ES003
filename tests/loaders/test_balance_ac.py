import openpyxl

from es003_iva.loaders.balance_ac import load_balance_ac
from tests.factories import make_settings


def _write_source(path, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    for row in rows:
        ws.append(row)
    wb.save(path)


def test_load_balance_ac_drops_blank_a_rows_and_slices_a_to_i(tmp_path):
    header = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J"]
    rows = [
        header,
        ["a1", "b1", "c1", "d1", "e1", "f1", "g1", "h1", "i1", "ignorado1"],
        [None, "b2", "c2", "d2", "e2", "f2", "g2", "h2", "i2", "ignorado2"],  # A vacia -> se elimina
        ["a3", "b3", "c3", "d3", "e3", "f3", "g3", "h3", "i3", "ignorado3"],
    ]
    _write_source(tmp_path / "balance.xlsx", rows)

    settings = make_settings(folder_data=str(tmp_path) + "/", file_balance_ac="balance.xlsx")

    result = load_balance_ac(settings)

    assert list(result.columns) == ["A", "B", "C", "D", "E", "F", "G", "H", "I"]
    assert len(result) == 2
    assert result["A"].tolist() == ["a1", "a3"]
    assert result["I"].tolist() == ["i1", "i3"]


def test_load_balance_ac_empty_source_returns_empty_frame(tmp_path):
    _write_source(tmp_path / "balance.xlsx", [["A", "B", "C", "D", "E", "F", "G", "H", "I"]])

    settings = make_settings(folder_data=str(tmp_path) + "/", file_balance_ac="balance.xlsx")

    result = load_balance_ac(settings)

    assert result.empty
    assert list(result.columns) == ["A", "B", "C", "D", "E", "F", "G", "H", "I"]
