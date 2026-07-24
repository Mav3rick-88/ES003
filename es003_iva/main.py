"""Orquestador del pipeline IVA General. Equivalente a Main.mainReporte.

Carga todos los datos y aplica las reglas de negocio en Python puro (sin
Excel), y solo al final abre la plantilla via COM para volcar los
resultados ya calculados y producir los 3 entregables (.xlsb): el
Reporte IVA General, el Informe de Anulados y el Libro de Ventas.

Las celdas de inicio usadas en cada write_dataframe (p.ej. "BA"!A2,
"21411600"!A3, "Anulados"!W10) se derivaron leyendo el VBA original
(carga1..carga9, carga7_LibroVenta_Anulados); no se pudieron verificar
contra la plantilla real (no disponible en este entorno de desarrollo).
Validar contra un mes ya cerrado en VBA antes de usar en produccion (ver
el plan de migracion).
"""
from __future__ import annotations

import logging
import time
from datetime import datetime
from pathlib import Path
from typing import cast

import pandas as pd

from . import io_utils
from .config import ConfigError, Settings, load_settings
from .excel_io import join_path, select_columns
from .io_utils import MissingFilesError
from .loaders.balance_ac import load_balance_ac
from .loaders.cuenta_21410100 import load_cuenta_21410100
from .loaders.deudores import load_deudores
from .loaders.dm_reference import load_dm
from .loaders.facturas_deudores import load_facturas_deudores
from .loaders.integraciones import load_integraciones
from .loaders.libro_compras import load_libro_compras
from .loaders.monitor import load_monitor
from .loaders.venta import load_venta
from .log_utils import configure_logging
from .reports import excel_writer
from .reports.excel_writer import ReportWriteError
from .rules.anulados import build_anulados_y_libro_ventas
from .rules.venta_formulas import (
    apply_21410100_formulas,
    apply_21411600_formulas,
    apply_monitor_formulas,
    apply_venta_formulas,
    order_21410100,
)

logger = logging.getLogger(__name__)

# Hoja -> celda donde empieza cada bloque, segun el VBA original.
_START_CELL_DATA = "A2"  # BA, DM Deudores
_START_CELL_VENTA = "A4"  # Venta 1 / Venta 2 (recorridoHojas)
_START_CELL_21410100 = "A4"  # carga5.getInfoData
_START_CELL_INTEGRACIONES = "A3"  # carga6.ProcessCuenta (rowStart=3)
_START_CELL_MONITOR_FACT = "A3"  # carga8 / carga9 (destRow inicial)
_START_CELL_LIBRO_COMPRAS = "B4"  # carga4
_START_CELL_REV_ANULADOS = {"referencias": "A3", "anulados_cliente": "F3", "flag_cliente": "K3"}
_START_CELL_ANULADOS = {"consumidores": "W10", "contribuyentes": "B10"}
_START_CELL_LIBRO_VENTAS = {"consumidores": "AA10", "contribuyentes": "B10"}

# carga5.aplicarFormulasIVA escribe AD..AJ por referencia absoluta de celda
# y nunca toca AB/AC (y solo repite en AA una formula que ya existiera en
# AA4 de la plantilla, ver rules/venta_formulas.order_21410100). Si
# cuenta_21410100 (A..Z + AD..AJ en un unico DataFrame) se escribiera de
# un tiro desde A4, write_dataframe -- que vuelca en forma posicional, no
# por nombre de columna -- pisaria AA/AB/AC con los datos de AD..AJ. Se
# escribe en dos bloques separados para reproducir ese hueco.
_START_CELL_21410100_DERIVADAS = "AD4"
_COLS_21410100_DERIVADAS = ["AD", "AE", "AF", "AG", "AH", "AI", "AJ"]

# carga7.aplicarFormulas("ANULADO-CONSUMIDORES") tampoco escribe la columna
# AC (salta de AB a AD); mismo motivo que arriba.
_START_CELL_ANULADOS_CONSUMIDORES_DERIVADAS = "AD10"
_COLS_ANULADOS_CONSUMIDORES_BASE = ["W", "X", "Y", "Z", "AA", "AB"]
_COLS_ANULADOS_CONSUMIDORES_DERIVADAS = ["AD", "AE", "AF", "AG", "AH"]

# El original (rep_LibroVentas.CrearNuevoLibroYCopiaHojas) copia estas
# hojas en el orden en que aparecen fisicamente en las pestanas de la
# plantilla, no en un orden fijo. Sin la plantilla real no se pudo
# verificar ese orden; el contenido de cada hoja es identico de todas
# formas, solo podria cambiar el orden de las pestanas resultantes.
_HOJAS_LIBRO_VENTAS = ["Libro Ventas", "Anulados", "Venta 1", "Venta 2"]


def run(config_path: str | Path | None = None) -> Path:
    log_path = configure_logging()
    logger.info("Inicio de ejecucion. Log: %s", log_path)
    inicio = time.monotonic()

    try:
        settings = load_settings(config_path) if config_path else load_settings()
        logger.info(
            "Configuracion cargada: sociedad=%s periodo=%s %s",
            settings.society,
            settings.month_text,
            settings.year_yyyy,
        )

        io_utils.verificar_rutas(settings)
        logger.info("Validacion de archivos requeridos: OK")

        report_path = _generar_reporte(settings)

        duracion = time.monotonic() - inicio
        logger.info("Ejecucion completada en %.1fs. Reporte: %s", duracion, report_path)
        return report_path
    except Exception:
        duracion = time.monotonic() - inicio
        logger.exception("Ejecucion fallida tras %.1fs", duracion)
        raise


def _generar_reporte(settings: Settings) -> Path:
    # --- Carga (pandas puro, sin Excel) ---
    logger.info("Fase 1/3: carga de fuentes")
    ba = load_balance_ac(settings)
    logger.info("Cargado Balance AC: %d filas", len(ba))
    dm_deudores = load_deudores(settings)
    logger.info("Cargado DM Deudores: %d filas", len(dm_deudores))
    dm = load_dm(settings)
    logger.info("Cargado DM (tabla de referencia): %d filas", len(dm))
    libro_compras = load_libro_compras(settings)
    logger.info("Cargado Libro de Compras: %d filas", len(libro_compras))
    cuenta_21410100 = load_cuenta_21410100(settings)
    logger.info("Cargada cuenta 21410100: %d filas", len(cuenta_21410100))
    integraciones = load_integraciones(settings)
    logger.info(
        "Cargadas Integraciones: %s",
        ", ".join(f"{cuenta}={len(df)}" for cuenta, df in integraciones.items()),
    )
    fact = load_facturas_deudores(settings)
    logger.info("Cargado Fact (Facturas Deudores): %d filas", len(fact))
    monitor = load_monitor(settings)
    logger.info("Cargado Monitor: %d filas", len(monitor))
    venta = load_venta(settings)

    venta1 = cast(pd.DataFrame, venta["Venta 1"])
    venta2 = cast(pd.DataFrame, venta["Venta 2"])
    rev_anulados = cast(dict[str, pd.DataFrame], venta["Rev Anulados"])
    logger.info("Cargado Venta 1: %d filas, Venta 2: %d filas", len(venta1), len(venta2))

    # --- Reglas (pandas puro); el orden importa, ver rules/venta_formulas.py ---
    logger.info("Fase 2/3: aplicacion de reglas de negocio")
    monitor = apply_monitor_formulas(monitor, fact=fact)
    venta1 = apply_venta_formulas(
        venta1,
        dm=dm,
        dm_deudores=dm_deudores,
        cuenta_21410100=cuenta_21410100,
        monitor=monitor,
        int_21411600=integraciones["21411600"],
    )
    venta2 = apply_venta_formulas(
        venta2,
        dm=dm,
        dm_deudores=dm_deudores,
        cuenta_21410100=cuenta_21410100,
        monitor=monitor,
        int_21411600=integraciones["21411600"],
    )

    integraciones["21411600"] = apply_21411600_formulas(
        integraciones["21411600"], venta1=venta1, venta2=venta2
    )

    cuenta_21410100 = apply_21410100_formulas(
        cuenta_21410100, dm_deudores=dm_deudores, venta1=venta1, venta2=venta2
    )
    cuenta_21410100 = order_21410100(cuenta_21410100)

    cubetas = build_anulados_y_libro_ventas(
        venta1,
        venta2,
        cuenta_21410100=cuenta_21410100,
        monitor=monitor,
        int_21411600=integraciones["21411600"],
        name_society=settings.name_society,
    )

    # --- Escritura (Excel via COM) ---
    logger.info("Fase 3/3: escritura via Excel/COM")
    report_folder = Path(settings.folder_iva_general)
    report_path = report_folder / settings.file_reporte_iva_general
    template_path = join_path(settings.folder_templates, settings.file_template_calculo_iva)

    try:
        with excel_writer.excel_application() as app:
            logger.debug("Abriendo plantilla: %s", template_path)
            wb = excel_writer.open_workbook(app, template_path)
            excel_writer.save_as_xlsb(wb, report_path)
            logger.info("Reporte IVA General guardado como: %s", report_path)

            excel_writer.write_dataframe(wb, "BA", ba, _START_CELL_DATA)
            excel_writer.write_dataframe(wb, "DM Deudores", dm_deudores, _START_CELL_DATA)
            excel_writer.write_dataframe(wb, "Libro de Compras", libro_compras, _START_CELL_LIBRO_COMPRAS)
            excel_writer.write_dataframe(
                wb, "21410100", select_columns(cuenta_21410100, "A", "Z"), _START_CELL_21410100
            )
            excel_writer.write_dataframe(
                wb, "21410100", cuenta_21410100[_COLS_21410100_DERIVADAS], _START_CELL_21410100_DERIVADAS
            )
            for sheet_name, df in integraciones.items():
                excel_writer.write_dataframe(wb, sheet_name, df, _START_CELL_INTEGRACIONES)
            excel_writer.write_dataframe(wb, "Monitor", monitor, _START_CELL_MONITOR_FACT)
            excel_writer.write_dataframe(wb, "Fact", fact, _START_CELL_MONITOR_FACT)
            excel_writer.write_dataframe(wb, "Venta 1", venta1, _START_CELL_VENTA)
            excel_writer.write_dataframe(wb, "Venta 2", venta2, _START_CELL_VENTA)

            anulados_consumidores = cubetas["Anulados"]["consumidores"]
            excel_writer.write_dataframe(
                wb,
                "Anulados",
                anulados_consumidores[_COLS_ANULADOS_CONSUMIDORES_BASE],
                _START_CELL_ANULADOS["consumidores"],
            )
            excel_writer.write_dataframe(
                wb,
                "Anulados",
                anulados_consumidores[_COLS_ANULADOS_CONSUMIDORES_DERIVADAS],
                _START_CELL_ANULADOS_CONSUMIDORES_DERIVADAS,
            )
            excel_writer.write_dataframe(
                wb, "Anulados", cubetas["Anulados"]["contribuyentes"], _START_CELL_ANULADOS["contribuyentes"]
            )
            for bloque, celda in _START_CELL_LIBRO_VENTAS.items():
                excel_writer.write_dataframe(wb, "Libro Ventas", cubetas["Libro Ventas"][bloque], celda)

            # Informe de Anulados: "Rev Anulados" es una hoja de trabajo
            # temporal que se exporta a su propio archivo y luego se borra.
            for bloque, celda in _START_CELL_REV_ANULADOS.items():
                excel_writer.write_dataframe(wb, "Rev Anulados", rev_anulados[bloque], celda)
            anulados_path = report_folder / settings.file_reporte_anulados
            excel_writer.export_and_delete_sheet(app, wb, "Rev Anulados", anulados_path)
            logger.info("Informe de Anulados guardado como: %s", anulados_path)

            # Hojas auxiliares que no van en el reporte final (igual que Main.bas)
            excel_writer.delete_sheet(wb, "Monitor")
            excel_writer.delete_sheet(wb, "Fact")

            libro_ventas_path = report_folder / settings.file_reporte_libro_ventas
            excel_writer.copy_sheets_to_new_workbook(app, wb, _HOJAS_LIBRO_VENTAS, libro_ventas_path)
            logger.info("Libro de Ventas guardado como: %s", libro_ventas_path)

            _llenar_portada(wb, settings)

            wb.Save()
            wb.Close(SaveChanges=False)
            logger.debug("Libro principal guardado y cerrado")
    except Exception as exc:
        raise ReportWriteError(f"Fallo al escribir el reporte via Excel/COM: {exc}") from exc

    return report_path


def _llenar_portada(workbook, settings: Settings) -> None:
    periodo = f"{settings.month_text.title()} {settings.year_yyyy}"
    excel_writer.set_named_range(workbook, "periodo", periodo)
    excel_writer.set_named_range(workbook, "pais", settings.country.title())
    # COM exige datetime.datetime, no datetime.date (pywintypes no lo
    # marshala): se verifico contra Excel real (TypeError sin esto).
    vencimiento = datetime.combine(settings.vencimiento, datetime.min.time())
    excel_writer.set_named_range(workbook, "vecimiento", vencimiento)
    excel_writer.set_named_range_number_format(workbook, "vecimiento", "[$-x-sysdate]dddd, mmmm dd, yyyy")



# Codigos de salida para que UiPath (o cualquier orquestador externo)
# distinga el tipo de fallo sin tener que parsear el log. 0 siempre es
# exito; cualquier otro valor es fallo, con detalle en stderr.
EXIT_OK = 0
EXIT_MISSING_FILES = 1  # falta algun archivo de entrada requerido (io_utils.MissingFilesError)
EXIT_INVALID_CONFIG = 2  # config.yml o el libro macro no existen/son invalidos (config.ConfigError)
EXIT_WRITE_FAILURE = 3  # fallo escribiendo el reporte via Excel/COM (excel_writer.ReportWriteError)
EXIT_UNEXPECTED = 4  # cualquier otro error no clasificado (carga o reglas de negocio)


def cli(argv: list[str] | None = None) -> int:
    """Punto de entrada de linea de comandos: `python main.py [config.yml]`.
    Sin argumento usa config.DEFAULT_CONFIG_FILE (config.yml junto al
    .exe/proyecto). Devuelve el codigo de salida EXIT_* correspondiente
    en vez de propagar la excepcion, para que run.py pueda hacer
    sys.exit(cli()) y UiPath reaccione segun el codigo."""
    import sys as _sys

    argv = _sys.argv[1:] if argv is None else argv
    config_path = argv[0] if argv else None

    try:
        run(config_path)
    except ConfigError as exc:
        print(f"Configuracion invalida: {exc}", file=_sys.stderr)
        return EXIT_INVALID_CONFIG
    except MissingFilesError as exc:
        print(f"Archivo(s) requerido(s) faltante(s): {exc}", file=_sys.stderr)
        return EXIT_MISSING_FILES
    except ReportWriteError as exc:
        print(f"Fallo al escribir el reporte (Excel/COM): {exc}", file=_sys.stderr)
        return EXIT_WRITE_FAILURE
    except Exception as exc:
        print(f"Error inesperado: {exc}", file=_sys.stderr)
        return EXIT_UNEXPECTED
    return EXIT_OK


if __name__ == "__main__":
    import sys

    sys.exit(cli())
