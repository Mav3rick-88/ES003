"""Resolucion de la carpeta base de la aplicacion, compartida por config.py
(para ubicar config.yml) y log_utils.py (para ubicar logs/).

Congelado con PyInstaller, __file__ apunta a la carpeta temporal de
extraccion (sys._MEIPASS), que se recrea en cada ejecucion y no es un
lugar donde el usuario pueda ver logs ni editar config.yml; en ese caso
se usa la carpeta del .exe (sys.executable) en su lugar.
"""
from __future__ import annotations

import sys
from pathlib import Path


def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent
