"""Carga de configuracion del pipeline ES003 IVA.

Equivalente a clsConstructor.cls: toda la configuracion (fechas, sociedad,
rutas y nombres de archivo) se lee de los rangos con nombre de la hoja
'settings' del libro macro (.xlsm) indicado en config.yml.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

import openpyxl
import yaml
from openpyxl.utils.cell import coordinate_to_tuple

from .paths import app_dir

DEFAULT_CONFIG_FILE = app_dir() / "config.yml"

SETTINGS_SHEET = "settings"


class ConfigError(FileNotFoundError):
    """config.yml o el libro macro que referencia no existen/son invalidos.
    Distinta de io_utils.MissingFilesError: esto es sobre la CONFIGURACION
    de la corrida, no sobre los archivos de datos del mes. run.py la
    mapea al codigo de salida EXIT_INVALID_CONFIG."""

# Rango con nombre (hoja 'settings') -> campo de Settings
_NAMED_RANGES: dict[str, str] = {
    # fecha
    "fullDate": "full_date",
    "day_dd": "day_dd",
    "month_mmmm": "month_text",
    "month_m": "month_m",
    "month_mm": "month_mm",
    "year_yyyy": "year_yyyy",
    # sociedad
    "soc": "society",
    "pais_soc": "country",
    "name_soc": "name_society",
    "moneda": "currency",
    # plantillas
    "folder_Plantillas": "folder_templates",
    "plantilla_CalculoIVA": "file_template_calculo_iva",
    # cuadre de venta
    "folder_Principal": "folder_principal",
    "archivo_CuadreVenta": "file_cuadre_ventas",
    # libro de compras
    "folder_LibroCompras": "folder_libro_compras",
    "archivo_LibroCompras": "file_libro_compras",
    # data
    "folder_Data": "folder_data",
    "data_BalanceAC": "file_balance_ac",
    "data_Deduores": "file_deudores",
    "data_21410100": "file_21410100",
    "data_FacturasD_PA": "file_facturas_deudores_pa",
    "data_FacturasDPC": "file_facturas_deudores_pc",
    "data_Monitor": "file_monitor",
    # integraciones
    "data_Integraciones": "folder_integraciones",
    "int_21411600": "file_int_percepcion_iva",
    "int_21410700": "file_int_facturas_especiales",
    "int_13210500": "file_int_iva_credito_retenciones",
    "int_13210400": "file_int_iva_credito_fiscal",
    "int_13210300": "file_int_iva_servicios",
    "int_13210200": "file_int_iva_importaciones",
    "int_13210100": "file_int_iva_corriente",
    "int_21410100": "file_int_iva_debito",
    # IVA general
    "folder_IvaGeneral": "folder_iva_general",
    "reporte_IvaGeneral": "file_reporte_iva_general",
    "reporte_LibroVentas": "file_reporte_libro_ventas",
    "rep_anulados": "file_reporte_anulados",
}


@dataclass(frozen=True)
class Settings:
    # fecha
    full_date: str
    day_dd: str
    month_text: str
    month_m: str
    month_mm: str
    year_yyyy: str
    # sociedad
    society: str
    country: str
    name_society: str
    currency: str
    # plantillas
    folder_templates: str
    file_template_calculo_iva: str
    # cuadre de venta
    folder_principal: str
    file_cuadre_ventas: str
    # libro de compras
    folder_libro_compras: str
    file_libro_compras: str
    # data
    folder_data: str
    file_balance_ac: str
    file_deudores: str
    file_21410100: str
    file_facturas_deudores_pa: str
    file_facturas_deudores_pc: str
    file_monitor: str
    # integraciones
    folder_integraciones: str
    file_int_percepcion_iva: str
    file_int_facturas_especiales: str
    file_int_iva_credito_retenciones: str
    file_int_iva_credito_fiscal: str
    file_int_iva_servicios: str
    file_int_iva_importaciones: str
    file_int_iva_corriente: str
    file_int_iva_debito: str
    # IVA general
    folder_iva_general: str
    file_reporte_iva_general: str
    file_reporte_libro_ventas: str
    file_reporte_anulados: str

    @property
    def vencimiento(self) -> date:
        """Replica DateSerial(year, month(full_date)+1, 12) del original,
        incluyendo el rollover de diciembre a enero del anio siguiente."""
        fecha = datetime.strptime(self.full_date, "%d.%m.%Y").date()
        month = fecha.month + 1
        year = fecha.year
        if month > 12:
            month = 1
            year += 1
        return date(year, month, 12)


def _load_config_yaml(config_path: Path) -> dict[str, Any]:
    with config_path.open("r", encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def _read_named_values(macro_file: Path) -> dict[str, str]:
    wb = openpyxl.load_workbook(macro_file, data_only=True, read_only=True)
    try:
        ws = wb[SETTINGS_SHEET]
        values: dict[str, str] = {}
        for excel_name, field in _NAMED_RANGES.items():
            defined_name = wb.defined_names[excel_name]
            cell_ref = defined_name.attr_text.split("!")[-1].replace("$", "")
            row, column = coordinate_to_tuple(cell_ref)
            value = ws.cell(row=row, column=column).value
            values[field] = "" if value is None else str(value)
        return values
    finally:
        wb.close()


def load_settings(config_path: Path | str = DEFAULT_CONFIG_FILE) -> Settings:
    """Lee config.yml y el libro macro referenciado, y arma Settings."""
    config_path = Path(config_path)
    if not config_path.exists():
        raise ConfigError(f"No se encontro el archivo de configuracion: {config_path}")

    cfg = _load_config_yaml(config_path)
    macro_file = Path(cfg["macro_file"])
    if not macro_file.exists():
        raise ConfigError(f"No se encontro el libro macro: {macro_file}")

    values = _read_named_values(macro_file)
    return Settings(**values)
