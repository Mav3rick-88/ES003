# ES003 — Reporte IVA General (migración VBA → Python)

Migración a Python del proceso fiscal `Main.mainReporte` (VBA) que arma el
**Reporte IVA General**, el **Informe de Anulados** y el **Libro de Ventas**
para la sociedad S003. Sigue el estándar de migración VBA → Python del
equipo (loaders/ → rules/ → reports/). Este README documenta lo específico
de este proceso; ver el estándar general para la convención de módulos.

## Cómo lo invoca UiPath

```
run.exe [ruta a config.yml]
```

Sin argumento, usa `config.yml` junto al `.exe`. El robot solo dispara la
ejecución; no decide sociedad ni fechas (eso viene de la hoja `settings`
del `.xlsm` de la macro, ver más abajo). Código de salida:

| Código | Significado | Excepción interna |
|---|---|---|
| 0 | Éxito | — |
| 1 | Falta algún archivo de entrada requerido | `io_utils.MissingFilesError` |
| 2 | `config.yml` o el libro macro no existen / son inválidos | `config.ConfigError` |
| 3 | Falló la escritura del reporte vía Excel/COM | `reports.excel_writer.ReportWriteError` |
| 4 | Error inesperado (fase de carga o de reglas de negocio) | cualquier otra excepción |

El detalle del error va a stderr y también queda en `logs/es003_iva.log`
(timestamp, nivel, módulo, mensaje — y traceback completo si fue una
excepción no manejada).

## Configuración: named ranges que consume

`config.yml` solo define `macro_file` (ruta al `.xlsm` de la macro). Python
lee de su hoja `settings` los siguientes named ranges (ver
`es003_iva/config.py::_NAMED_RANGES`):

| Named range | Campo `Settings` |
|---|---|
| `fullDate`, `day_dd`, `month_mmmm`, `month_m`, `month_mm`, `year_yyyy` | fecha del período |
| `soc`, `pais_soc`, `name_soc`, `moneda` | datos de la sociedad |
| `folder_Plantillas`, `plantilla_CalculoIVA` | plantilla del reporte |
| `folder_Principal`, `archivo_CuadreVenta` | Cuadre de Venta |
| `folder_LibroCompras`, `archivo_LibroCompras` | Libro de Compras |
| `folder_Data`, `data_BalanceAC`, `data_Deduores`, `data_21410100`, `data_FacturasD_PA`, `data_FacturasDPC`, `data_Monitor` | archivos de data mensuales |
| `data_Integraciones`, `int_21411600`, `int_21410700`, `int_13210500`, `int_13210400`, `int_13210300`, `int_13210200`, `int_13210100`, `int_21410100` | Integraciones |
| `folder_IvaGeneral`, `reporte_IvaGeneral`, `reporte_LibroVentas`, `rep_anulados` | salidas |

Este flujo no se modifica: las fórmulas de la hoja `settings` (VLOOKUP,
CONCAT) ya resuelven rutas y nombres de archivo; Python solo lee los
valores cacheados (`data_only=True`).

## Archivos de entrada

**Requeridos** (`io_utils.required_paths`, 12 rutas — aborta con código 1 si
falta alguno; replica `clsFilesVerify.arrayConstructor`):
plantilla de cálculo IVA, Cuadre de Venta, Libro de Compras, Balance AC,
Deudores, y las 6 Integraciones (21411600, 21410700, 13210500, 13210400,
13210300, 13210200).

**Opcionales** (si falta, el loader deja un WARNING en el log y devuelve un
DataFrame vacío con las columnas correctas — no detiene la ejecución):
- Cuenta 21410100 (`data_21410100`, archivos `**num**`=1,2)
- Monitor (`data_Monitor`, archivos `+num+`=1,2,3… hasta que falte el siguiente)
- Facturas Deudores PA/PC (`data_FacturasD_PA` / `data_FacturasDPC`)
- Hojas "Cuadre de Venta 3"/"Cuadre de Venta 4" (si existen se leen pero no se usan: solo Venta 1/2 llevan reglas y van al reporte)
- Integración 21410100 (`int_21410100`, IVA Débito): nunca se carga — ver "código muerto" abajo.

## Hojas y celdas de salida

Todo se calcula en pandas puro (Fases 1-2) y se vuelca en la plantilla vía
COM (Fase 3, `es003_iva/main.py::_generar_reporte`) en las celdas exactas
derivadas del VBA original:

| Hoja destino | Celda(s) de inicio |
|---|---|
| BA, DM Deudores | A2 |
| Libro de Compras | B4 |
| 21410100 | A4 (A:Z) + AD4 (AD:AJ, ver nota de hueco AB/AC en `rules/venta_formulas.py`) |
| 21411600, 21410700, 13210500, 13210400, 13210300, 13210200, 13210100 | A3 |
| Monitor, Fact | A3 (hojas auxiliares; se borran antes de guardar) |
| Venta 1, Venta 2 | A4 |
| Anulados | W10 (consumidores base) + AD10 (consumidores derivadas) + B10 (contribuyentes) |
| Libro Ventas | AA10 (consumidores) + B10 (contribuyentes) |
| Rev Anulados | A3 (referencias) + F3 (anulados cliente) + K3 (flag cliente) — hoja temporal, se exporta a "Informe de Anulados" y se borra |
| Portada | named ranges `periodo`, `pais`, `vecimiento` |

**Salidas** (todas `.xlsb`, motor `com`):
1. **Reporte IVA General** (`reporte_IvaGeneral`) — el libro completo.
2. **Informe de Anulados** (`rep_anulados`) — hoja "Rev Anulados" exportada aparte.
3. **Libro de Ventas** (`reporte_LibroVentas`) — hojas "Libro Ventas", "Anulados", "Venta 1", "Venta 2" copiadas a un libro nuevo.

## Motor de escritura

`com` (pywin32/win32com) — es el único que implementa este proceso; no hay
fallback a `openpyxl`. Requiere Windows con Excel instalado. Particularidades
de COM con dispatch tardío ya resueltas en `reports/excel_writer.py`: rango
armado con `Cells()` (no `Resize()`), `Copy()` posicional, `datetime.date` →
`datetime.datetime`, `NaN`/`NaT` → `None`, y una sola asignación
`Range.Value = tupla-de-tuplas` por hoja.

## Código muerto conocido (no se traduce a Python)

- `clsWorkbooksProperties` (abrir/cerrar libro de datos vía Excel COM antes
  de copiar rangos): sin equivalente — los loaders leen los archivos fuente
  directo con pandas/openpyxl, sin pasar por Excel.
- Integración `21410100` / IVA Débito (`int_21410100`, `fn_IVA_DEBITO`):
  comentada en el VBA original y nunca se cargaba; se mantiene la omisión.
- "Tabla 2" de Monitor (columnas K..R en `carga8_Monitor.cls`, usada solo si
  la tabla 1 superara el límite de filas de Excel): no aplica a volúmenes
  fiscales mensuales, no se replica.
- Aceleradores de `carga4_LibroCompras.cls` (`ScreenUpdating`, `Calculation
  manual`, etc.): ya estaban comentados en el VBA original.
- Borrado de la hoja "Rev Anulados" en `Main.bas`: quedó comentado ahí
  porque el borrado real ocurre antes, dentro de `carga3_Venta`
  (`SaveAndDeleteSheet` ≈ `excel_writer.export_and_delete_sheet`).

## Validación pendiente

Ningún módulo de `rules/` (el de mayor riesgo fiscal) se ha corrido todavía
contra la plantilla real ni contra un mes ya cerrado en VBA — ver los
docstrings de `rules/venta_formulas.py` y `rules/anulados.py`. Antes de
producción, correr una comparación celda por celda contra el `.xlsb` que
produce el VBA para un mes conocido (tolerancia numérica para redondeos).

## Desarrollo

```
pip install -r requirements.txt
pytest
pyinstaller run.spec        # genera dist/run.exe
```
