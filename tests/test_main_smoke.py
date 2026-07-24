"""Prueba de extremo a extremo del orquestador (main._generar_reporte)
contra Excel real, usando una plantilla y un archivo de Cuadre de Venta
sinteticos (no los reales, no disponibles en este entorno). El objetivo
no es validar los montos fiscales (eso requiere los archivos reales y
esta fuera de alcance aqui), sino que el cableado completo -- todos los
loaders, las reglas en el orden correcto, y la escritura via COM -- corre
sin romperse y produce los 3 entregables con las hojas esperadas.
"""
import openpyxl
import pandas as pd
import pytest
from openpyxl.workbook.defined_name import DefinedName

from es003_iva import main
from es003_iva.excel_io import excel_col_to_index
from es003_iva.reports import excel_writer
from tests.factories import make_settings


def _excel_realmente_disponible() -> bool:
    try:
        with excel_writer.excel_application():
            return True
    except Exception:
        return False


pytestmark = pytest.mark.skipif(
    not _excel_realmente_disponible(), reason="Excel no esta disponible via COM en esta maquina"
)

SHEETS = [
    "BA", "DM Deudores", "Libro de Compras", "21410100",
    "21411600", "21410700", "13210500", "13210400", "13210300", "13210200", "13210100",
    "Monitor", "Fact", "Venta 1", "Venta 2", "Anulados", "Libro Ventas", "Rev Anulados",
    "DM", "Portada",
]


def _row(values: dict[str, object], width: int = 26) -> list:
    row: list[object] = [None] * width
    for col, value in values.items():
        row[excel_col_to_index(col)] = value
    return row


def _build_template(path):
    wb = openpyxl.Workbook()
    ws0 = wb.active
    assert ws0 is not None
    ws0.title = SHEETS[0]
    for name in SHEETS[1:]:
        wb.create_sheet(name)

    portada = wb["Portada"]
    portada["B2"] = ""
    portada["B3"] = ""
    portada["B4"] = ""
    wb.defined_names["periodo"] = DefinedName("periodo", attr_text="Portada!$B$2")
    wb.defined_names["pais"] = DefinedName("pais", attr_text="Portada!$B$3")
    wb.defined_names["vecimiento"] = DefinedName("vecimiento", attr_text="Portada!$B$4")

    wb.save(path)


def _build_cuadre_venta(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Cuadre de Venta 1"
    ws.append(_row({}))  # encabezado
    ws.append(_row({"A": "doc1", "B": "CLI1", "C": "S001", "D": 1, "E": "DescA", "G": "REF1", "Y": 100.0}))
    wb.save(path)


def _build_simple_source(path, width: int = 26):
    """Stub minimo para fuentes que los loaders asumen que ya existen
    (BalanceAC/Deudores/LibroCompras: son de los 12 archivos que
    clsFilesVerify validaba antes de correr el pipeline en el VBA
    original). Relleno no vacio ("_"): openpyxl no deja rastro de
    celdas con valor None y la hoja "encoge" al releerla con pandas."""
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["_"] * width)
    wb.save(path)


def test_generar_reporte_end_to_end_con_plantilla_sintetica(tmp_path):
    template_path = tmp_path / "plantilla.xlsx"
    _build_template(template_path)

    cuadre_path = tmp_path / "cuadre.xlsx"
    _build_cuadre_venta(cuadre_path)

    # Stubs para las fuentes que los loaders asumen que ya existen
    # (clsFilesVerify las validaba antes de correr el pipeline original).
    _build_simple_source(tmp_path / "balance.xlsx")
    _build_simple_source(tmp_path / "deudores.xlsx")
    _build_simple_source(tmp_path / "libro_compras.xlsx")

    iva_general_folder = tmp_path / "IVA General"

    settings = make_settings(
        folder_templates=str(tmp_path) + "/",
        file_template_calculo_iva="plantilla.xlsx",
        folder_principal=str(tmp_path) + "/",
        file_cuadre_ventas="cuadre.xlsx",
        folder_data=str(tmp_path) + "/",
        file_balance_ac="balance.xlsx",
        file_deudores="deudores.xlsx",
        folder_libro_compras=str(tmp_path) + "/",
        file_libro_compras="libro_compras.xlsx",
        folder_integraciones=str(tmp_path) + "/no_existe/",
        folder_iva_general=str(iva_general_folder) + "/",
        file_reporte_iva_general="reporte.xlsb",
        file_reporte_anulados="anulados.xlsb",
        file_reporte_libro_ventas="libro_ventas.xlsb",
    )

    report_path = main._generar_reporte(settings)

    assert report_path.exists()
    anulados_path = iva_general_folder / "anulados.xlsb"
    libro_ventas_path = iva_general_folder / "libro_ventas.xlsb"
    assert anulados_path.exists()
    assert libro_ventas_path.exists()

    venta1 = pd.read_excel(report_path, sheet_name="Venta 1", header=None, engine="pyxlsb")
    # recorridoHojas pega los datos desde A4 (indice de fila 3)
    assert venta1.iat[3, 0] == "doc1"
    assert venta1.iat[3, 1] == "CLI1"

    hojas_reporte = pd.ExcelFile(report_path, engine="pyxlsb").sheet_names
    assert "Monitor" not in hojas_reporte
    assert "Fact" not in hojas_reporte
    assert "Rev Anulados" not in hojas_reporte

    hojas_libro_ventas = pd.ExcelFile(libro_ventas_path, engine="pyxlsb").sheet_names
    assert set(hojas_libro_ventas) == {"Libro Ventas", "Anulados", "Venta 1", "Venta 2"}

    portada = pd.read_excel(report_path, sheet_name="Portada", header=None, engine="pyxlsb")
    assert "2026" in str(portada.iat[1, 1])
