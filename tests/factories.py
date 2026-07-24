"""Fabrica de Settings con valores ficticios, para tests de loaders/rules
que no dependen del libro macro real ni de archivos externos."""
from __future__ import annotations

from dataclasses import replace

from es003_iva.config import Settings

_BASE_KWARGS = dict(
    full_date="31.05.2026",
    day_dd="31",
    month_text="MAYO",
    month_m="5",
    month_mm="05",
    year_yyyy="2026",
    society="S003",
    country="El Salvador",
    name_society="COMERCIALIZADORA INTERAMERICANA",
    currency="USD",
    folder_templates="C:/templates/",
    file_template_calculo_iva="Plantilla.xlsb",
    folder_principal="C:/principal/",
    file_cuadre_ventas="Cuadre de Venta.xlsb",
    folder_libro_compras="C:/libro_compras/",
    file_libro_compras="Libro de Compras.xlsb",
    folder_data="C:/data/",
    file_balance_ac="Balance AC.XLSX",
    file_deudores="Deudores.XLSX",
    file_21410100="21410100 **num**.XLSX",
    file_facturas_deudores_pa="Facturas Deudores PA.XLSX",
    file_facturas_deudores_pc="Facturas Deudores PC.XLSX",
    file_monitor="Monitor +num+.xlsx",
    folder_integraciones="C:/integraciones/",
    file_int_percepcion_iva="21411600.xlsb",
    file_int_facturas_especiales="21410700.xlsb",
    file_int_iva_credito_retenciones="13210500.xlsb",
    file_int_iva_credito_fiscal="13210400.xlsb",
    file_int_iva_servicios="13210300.xlsb",
    file_int_iva_importaciones="13210200.xlsb",
    file_int_iva_corriente="13210100.xlsb",
    file_int_iva_debito="21410100.xlsb",
    folder_iva_general="C:/iva_general/",
    file_reporte_iva_general="Reporte IVA General.xlsb",
    file_reporte_libro_ventas="Libro de Ventas.xlsb",
    file_reporte_anulados="Informe de Anulados.xlsb",
)

_BASE_SETTINGS = Settings(**_BASE_KWARGS)


def make_settings(**overrides) -> Settings:
    return replace(_BASE_SETTINGS, **overrides)
