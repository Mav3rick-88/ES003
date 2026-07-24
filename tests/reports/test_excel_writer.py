"""Pruebas de integracion reales contra Excel via COM (no mocks): esta
maquina tiene Excel instalado, asi que se valida el comportamiento real
de la capa de escritura contra una plantilla sintetica (no la real, que
no esta disponible en este entorno)."""
import openpyxl
import pandas as pd
import pytest
from openpyxl.workbook.defined_name import DefinedName

from es003_iva.reports import excel_writer

pytestmark = pytest.mark.slow


def _excel_disponible() -> bool:
    try:
        with excel_writer.excel_application() as app:
            return app is not None
    except Exception:
        return False


pytestmark = pytest.mark.skipif(not _excel_disponible(), reason="Excel no esta disponible via COM en esta maquina")


def _build_template(path):
    wb = openpyxl.Workbook()
    ws1 = wb.active
    assert ws1 is not None
    ws1.title = "Datos"

    portada = wb.create_sheet("Portada")
    portada["B2"] = ""
    wb.defined_names["periodo"] = DefinedName("periodo", attr_text="Portada!$B$2")

    wb.create_sheet("ParaCopiar1")["A1"] = "copiar1"
    wb.create_sheet("ParaCopiar2")["A1"] = "copiar2"
    wb.create_sheet("NoSeCopia")["A1"] = "no copiar"
    wb.create_sheet("Temporal")["A1"] = "temporal"

    wb.save(path)


def test_write_dataframe_save_as_xlsb_and_named_range(tmp_path):
    template_path = tmp_path / "plantilla.xlsx"
    _build_template(template_path)
    report_path = tmp_path / "reporte.xlsb"

    df = pd.DataFrame({"A": ["a1", "a2"], "B": [1.5, 2.5]})

    with excel_writer.excel_application() as app:
        wb = excel_writer.open_workbook(app, template_path)

        excel_writer.write_dataframe(wb, "Datos", df, "A2")
        excel_writer.set_named_range(wb, "periodo", "Mayo 2026")

        excel_writer.save_as_xlsb(wb, report_path)
        wb.Save()
        wb.Close(SaveChanges=False)

    assert report_path.exists()

    leido = pd.read_excel(report_path, sheet_name="Datos", header=None, engine="pyxlsb")
    assert leido.iat[1, 0] == "a1"
    assert leido.iat[1, 1] == 1.5
    assert leido.iat[2, 0] == "a2"

    portada = pd.read_excel(report_path, sheet_name="Portada", header=None, engine="pyxlsb")
    assert portada.iat[1, 1] == "Mayo 2026"  # B2 -> fila idx1, col idx1


def test_write_dataframe_skips_empty_dataframe(tmp_path):
    template_path = tmp_path / "plantilla.xlsx"
    _build_template(template_path)

    with excel_writer.excel_application() as app:
        wb = excel_writer.open_workbook(app, template_path)
        # No debe lanzar excepcion ni escribir nada
        excel_writer.write_dataframe(wb, "Datos", pd.DataFrame(), "A2")
        wb.Close(SaveChanges=False)


def test_copy_sheets_to_new_workbook_keeps_only_requested_sheets(tmp_path):
    template_path = tmp_path / "plantilla.xlsx"
    _build_template(template_path)
    libro_ventas_path = tmp_path / "libro_ventas.xlsb"

    with excel_writer.excel_application() as app:
        wb = excel_writer.open_workbook(app, template_path)

        excel_writer.copy_sheets_to_new_workbook(
            app, wb, ["ParaCopiar1", "ParaCopiar2"], libro_ventas_path
        )

        wb.Close(SaveChanges=False)

    assert libro_ventas_path.exists()
    hojas = pd.ExcelFile(libro_ventas_path, engine="pyxlsb").sheet_names
    assert set(hojas) == {"ParaCopiar1", "ParaCopiar2"}


def test_export_and_delete_sheet(tmp_path):
    template_path = tmp_path / "plantilla.xlsx"
    _build_template(template_path)
    anulados_path = tmp_path / "anulados.xlsb"

    with excel_writer.excel_application() as app:
        wb = excel_writer.open_workbook(app, template_path)

        excel_writer.export_and_delete_sheet(app, wb, "Temporal", anulados_path)

        assert not excel_writer.has_sheet(wb, "Temporal")
        wb.Close(SaveChanges=False)

    assert anulados_path.exists()
    hojas = pd.ExcelFile(anulados_path, engine="pyxlsb").sheet_names
    assert hojas == ["Temporal"]
