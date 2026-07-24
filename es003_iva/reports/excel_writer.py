"""Capa de escritura Excel via COM (win32com/pywin32): la unica parte
del pipeline que necesita Excel instalado en la maquina. Recibe
DataFrames ya calculados por loaders/ y rules/ y los vuelca en la
plantilla -- igual que hacia clsWorkbooksProperties/clsGenerarReporte en
VBA, pero sin formulas que recalcular (todo el computo ya esta resuelto
en Python).

Se mantiene deliberadamente delgada: no toma decisiones de negocio, solo
sabe abrir/escribir/copiar/guardar libros de Excel.
"""
from __future__ import annotations

import logging
import re
from contextlib import contextmanager
from pathlib import Path

import pandas as pd
import win32com.client as win32

from ..excel_io import excel_col_to_index

logger = logging.getLogger(__name__)

XLSB_FILE_FORMAT = 50  # xlExcel12, igual que FileFormat:=50 en el VBA original

_CELL_REF_RE = re.compile(r"^([A-Za-z]+)(\d+)$")


class ReportWriteError(Exception):
    """Fallo durante la Fase 3 (escritura via Excel/COM): plantilla
    corrupta, Excel no disponible, hoja/rango inesperado, etc. main.py
    envuelve aqui cualquier excepcion de esta capa para que run.py la
    mapee al codigo de salida EXIT_WRITE_FAILURE."""


def _parse_cell_ref(cell_ref: str) -> tuple[int, int]:
    """'A2' -> (fila, columna) 1-based, como espera Worksheet.Cells(...)."""
    match = _CELL_REF_RE.match(cell_ref.strip())
    if not match:
        raise ValueError(f"Referencia de celda invalida: {cell_ref!r}")
    col_letters, row_str = match.groups()
    return int(row_str), excel_col_to_index(col_letters) + 1


@contextmanager
def excel_application(visible: bool = False):
    """Abre una instancia propia de Excel (DispatchEx, no la del usuario)
    y garantiza Quit() aunque algo falle a mitad de camino."""
    logger.debug("Abriendo Excel.Application (DispatchEx)")
    app = win32.DispatchEx("Excel.Application")
    app.Visible = visible
    app.DisplayAlerts = False
    app.ScreenUpdating = False
    try:
        yield app
    finally:
        logger.debug("Cerrando Excel.Application")
        app.Quit()


def open_workbook(app, path: Path):
    logger.debug("Abriendo libro: %s", path)
    return app.Workbooks.Open(str(path))


def has_sheet(workbook, sheet_name: str) -> bool:
    for ws in workbook.Worksheets:
        if ws.Name == sheet_name:
            return True
    return False


def write_dataframe(workbook, sheet_name: str, df: pd.DataFrame, start_cell: str) -> None:
    """Vuelca df como bloque rectangular desde start_cell, en una sola
    asignacion (Range.Value = array), igual que los loaders VBA
    refactorizados (sin loops celda por celda).

    Nota: el rango destino se arma con Worksheet.Cells(...) en vez de
    Range(...).Resize(...). Con el Excel.Application late-bound de este
    proyecto (win32com.client.DispatchEx, sin makepy/EnsureDispatch),
    Resize(filas, columnas) no devuelve el rango esperado (se verifico
    contra Excel real: terminaba apuntando a una sola celda desplazada);
    Cells()+Range() si funciona de forma confiable."""
    if df.empty:
        logger.debug("Hoja %r: nada que escribir (DataFrame vacio)", sheet_name)
        return
    ws = workbook.Worksheets(sheet_name)
    start_row, start_col = _parse_cell_ref(start_cell)
    rows, cols = df.shape
    target = ws.Range(
        ws.Cells(start_row, start_col), ws.Cells(start_row + rows - 1, start_col + cols - 1)
    )
    target.Value = _to_com_values(df)
    logger.debug("Hoja %r: %d filas x %d columnas escritas desde %s", sheet_name, rows, cols, start_cell)


def _to_com_values(df: pd.DataFrame) -> tuple[tuple, ...]:
    """NaN/NaT rotos via COM: se convierten a None para que Excel los
    deje como celda vacia en vez de fallar la asignacion. Tuplas (no
    listas) porque es el formato que pywin32 marshalea de forma
    confiable a un SAFEARRAY 2D para Range.Value."""
    return tuple(tuple(row) for row in df.where(pd.notna(df), None).values.tolist())


def set_named_range(workbook, name: str, value) -> None:
    workbook.Names(name).RefersToRange.Value = value


def set_named_range_number_format(workbook, name: str, number_format: str) -> None:
    workbook.Names(name).RefersToRange.NumberFormat = number_format


def delete_sheet(workbook, sheet_name: str) -> None:
    if has_sheet(workbook, sheet_name):
        workbook.Worksheets(sheet_name).Delete()


def save_as_xlsb(workbook, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.SaveAs(str(path), FileFormat=XLSB_FILE_FORMAT)
    logger.debug("Guardado como .xlsb: %s", path)


def export_and_delete_sheet(app, workbook, sheet_name: str, save_path: Path) -> None:
    """Equivalente a carga3_Venta.SaveAndDeleteSheet: copia una sola hoja
    a un libro nuevo (Informe de Anulados), la guarda como .xlsb, y
    borra esa hoja del libro fuente."""
    if not has_sheet(workbook, sheet_name):
        logger.warning("Hoja %r no encontrada; no se genera %s", sheet_name, save_path)
        return
    ws = workbook.Worksheets(sheet_name)
    ws.Copy()  # sin destino: Excel crea un libro nuevo solo con esta hoja
    new_workbook = app.ActiveWorkbook
    save_as_xlsb(new_workbook, save_path)
    new_workbook.Close(SaveChanges=False)
    ws.Delete()


def copy_sheets_to_new_workbook(app, source_workbook, sheet_names: list[str], save_path: Path) -> None:
    """Equivalente a rep_LibroVentas.CrearNuevoLibroYCopiaHojas: crea un
    libro nuevo, copia las hojas indicadas (en orden) y borra cualquier
    otra hoja por defecto, luego guarda como .xlsb y cierra."""
    available = [name for name in sheet_names if has_sheet(source_workbook, name)]
    if not available:
        logger.warning("Ninguna de las hojas %s existe; no se genera %s", sheet_names, save_path)
        return
    faltantes = [name for name in sheet_names if name not in available]
    if faltantes:
        logger.warning("Hojas no encontradas, se omiten en %s: %s", save_path, faltantes)

    new_workbook = app.Workbooks.Add()
    for name in available:
        # Posicional, no After=...: con dispatch tardio (ver write_dataframe)
        # el argumento nombrado se ignora en silencio y Copy() termina
        # creando un libro nuevo en vez de copiar dentro de new_workbook.
        source_workbook.Worksheets(name).Copy(None, new_workbook.Worksheets(new_workbook.Worksheets.Count))

    for i in range(new_workbook.Worksheets.Count, 0, -1):
        ws = new_workbook.Worksheets(i)
        if ws.Name not in available:
            ws.Delete()

    save_as_xlsb(new_workbook, save_path)
    new_workbook.Close(SaveChanges=False)
