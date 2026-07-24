"""Carga de Monitor -> hoja destino "Monitor" (intermedia, se descarta del
reporte final igual que en el VBA: Main.bas borra esta hoja al terminar).

Equivalente a carga8_Monitor.cls: consolida "Monitor +num+.xlsx" para
num=1,2,3... hasta que falte el siguiente archivo. Mapeo de columnas
origen -> destino: C->A, K->B, H->E, G->F, P->G, F->H (igual que el
original). Las formulas C/D (VLOOKUP contra Fact) se aplican despues, en
la capa de reglas, no en el loader.

Nota de fidelidad: el original tenia una "tabla 2" (columnas K..R) usada
solo si la tabla 1 superara 1,048,576 filas (limite de Excel). Para datos
fiscales mensuales eso nunca ocurre, asi que ese branch no se replica
aqui.
"""
from __future__ import annotations

import pandas as pd

from ..config import Settings
from ..excel_io import join_path, last_row_by_column, map_columns, read_excel_raw

SHEET_DEST = "Monitor"
COLUMN_MAPPING = {"A": "C", "B": "K", "E": "H", "F": "G", "G": "P", "H": "F"}


def load_monitor(settings: Settings) -> pd.DataFrame:
    frames: list[pd.DataFrame] = []
    i = 1
    while True:
        filename = settings.file_monitor.replace("+num+", str(i))
        path = join_path(settings.folder_data, filename)
        if not path.is_file():
            break

        raw = read_excel_raw(path)
        last_row = last_row_by_column(raw, "C")
        piece = map_columns(raw, COLUMN_MAPPING, first_row=2, last_row=last_row)
        if not piece.empty:
            frames.append(piece)

        i += 1

    if not frames:
        return pd.DataFrame(columns=list(COLUMN_MAPPING.keys()))
    return pd.concat(frames, ignore_index=True)
