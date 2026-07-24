VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "carga1_BalanceAC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================
' Clase: (Balance AC) - Refactor
' Objetivo: Cargar datos de Balance a hoja "BA"
' - Sin .Select/.Activate
' - Sin Copy/Paste: usa arrays
' - Limpieza de filas vacías por columna A (origen)
' - Destino exacto: desde A2:I hasta última fila
'==============================================
Option Explicit

Private wk As New clsWorkbooksProperties
Private sv As New clsGenerarReporte

'-------------------------------------------------------------
' Punto de entrada
'-------------------------------------------------------------
Public Sub carga(ByVal folderData As String, ByVal fNameData As String, ByVal fNameReporte As String)
    Dim wbReporte As Workbook
    Dim wsDest As Worksheet

    ' 1) Referencias seguras al reporte y hoja destino
    Set wbReporte = Workbooks(fNameReporte)
    Set wsDest = wbReporte.Sheets("BA")

    ' 2) Limpiar datos existentes en destino (A2:I{last})
    If Len(wsDest.Range("A2").Value) > 0 Then
        Dim lastDest As Long
        lastDest = wsDest.Cells(wsDest.Rows.Count, "A").End(xlUp).Row
        If lastDest < 2 Then lastDest = 2
        wsDest.Range("A2:I" & lastDest).ClearContents
    End If

    ' 3) Abrir archivo de BALANCE y procesar
    wk.open_workbook folderData, fNameData

    ' 4) Volcar datos desde el archivo de data (sin activar/seleccionar)
    getInfoData fNameReporte, fNameData, wsDest

    ' 5) Cerrar archivo de data BALANCE
    wk.close_workbook fNameData

    ' 6) Guardar reporte explícitamente
    wbReporte.Save

    Debug.Print "realizada la carga de Balance AC..."
End Sub

'-------------------------------------------------------------
' Obtiene datos desde el ActiveSheet del libro de data y los
' vuelca en la hoja "BA" del reporte.
'-------------------------------------------------------------
Private Sub getInfoData(ByVal fNameReporte As String, ByVal dataWbName As String, ByVal wsDest As Worksheet)
    Dim wbData As Workbook
    Dim wsSrc As Worksheet
    Dim lastRowSrc As Long
    Dim arr As Variant

    Set wbData = Workbooks(dataWbName)
    Set wsSrc = wbData.ActiveSheet   ' Se mantiene el comportamiento original

    ' 1) Eliminar filas con columna A vacía en el origen
    EliminarFilasVacias wsSrc

    ' 2) Determinar última fila con datos en A
    lastRowSrc = wsSrc.Cells(wsSrc.Rows.Count, "A").End(xlUp).Row
    If lastRowSrc < 2 Then Exit Sub

    ' 3) Leer por array (sin Copy/Paste) desde A2:I{lastRowSrc}
    arr = wsSrc.Range("A2:I" & lastRowSrc).Value

    ' 4) Escribir en destino desde A2, redimensionando al tamaño
    wsDest.Range("A2").Resize(UBound(arr, 1), UBound(arr, 2)).Value = arr
End Sub

'-------------------------------------------------------------
' Elimina filas con la columna A vacía usando Autofiltro
'-------------------------------------------------------------
Private Sub EliminarFilasVacias(ByVal ws As Worksheet)
    Dim tblRng As Range, dataRng As Range

    ' CurrentRegion desde A1 para abarcar la tabla completa
    Set tblRng = ws.Range("A1").CurrentRegion

    ' Limpiar filtros si hubiera
    If ws.AutoFilterMode Then ws.AutoFilterMode = False

    ' Filtrar vacíos en la primera columna del CurrentRegion (col A)
    tblRng.AutoFilter Field:=1, Criteria1:=""

    ' Seleccionar solo las filas visibles (excluye encabezado)
    On Error Resume Next
    Set dataRng = tblRng.Offset(1).Resize(tblRng.Rows.Count - 1).SpecialCells(xlCellTypeVisible)
    On Error GoTo 0

    ' Eliminar filas visibles filtradas
    If Not dataRng Is Nothing Then dataRng.EntireRow.Delete

    ' Quitar el filtro
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
End Sub




