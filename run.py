"""Punto de entrada para distribucion como ejecutable (PyInstaller).

es003_iva/main.py usa imports relativos (from . import io_utils, etc.),
que solo funcionan si el paquete se carga como paquete (python -m
es003_iva.main), nunca como script suelto. Este archivo vive fuera del
paquete a proposito: es el que hay que apuntar con PyInstaller
(ejecutando desde la raiz del proyecto, junto a config.yml).

    pyinstaller --onefile run.py

Invocacion (UiPath u otro orquestador externo):

    run.exe [ruta a config.yml]

Sin argumento usa config.yml junto al .exe. Codigo de salida 0 = exito;
!=0 = fallo, con el detalle en stderr y en logs/es003_iva.log (ver los
EXIT_* documentados en es003_iva/main.py).
"""
import sys

from es003_iva.main import cli

if __name__ == "__main__":
    sys.exit(cli())
