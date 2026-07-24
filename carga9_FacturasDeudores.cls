VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "carga9_FacturasDeudores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================
' Clase: carga9_FacturasDeudores (Refactor)
' Objetivo: Cargar facturas de deudores en hoja "Fact"
' - Origen: A2:L (última fila por col A) en ActiveSheet de cada archivo
' - Destino: "Fact" desde A3; el segundo archivo se anexa
' - Sin .Select/.Activate ni Copy/Paste
'==============================================
Option Explicit

Private wk As New clsWorkbooksProperties
Private sv As New clsGenerarReporte  ' Conservado por compatibilidad

'-------------------------------------------------------------
' Punto de entrada: procesa dos archivos (si existen)
'-------------------------------------------------------------
Public Sub carga(ByVal folderData As String, _
                 ByVal fNameData1 As String, _
                 ByVal fNameData2 As String, _
                 ByVal fNameReporte As String)

    Dim wbReporte As Workbook
    Dim wsDest As Worksheet

    ' 1) Referencias seguras al reporte y hoja destino
    Set wbReporte = Workbooks(fNameReporte)
    Set wsDest = wbReporte.Sheets("Fact")

    ' 2) Procesar cada archivo si existe
    ProcessOneFile folderData, fNameData1, wsDest
    ProcessOneFile folderData, fNameData2, wsDest

    ' 3) Guardar reporte explícitamente
    wbReporte.Save

    Debug.Print "realizada la carga de Factura Deudores..."
End Sub

'-------------------------------------------------------------
' Procesa un archivo: abre, vuelca datos y cierra
'-------------------------------------------------------------
Private Sub ProcessOneFile(ByVal folderData As String, _
                           ByVal fileName As String, _
                           ByVal wsDest As Worksheet)

    If wk.FileExists(folderData, fileName) Then
        ' Abrir archivo de datos
        wk.open_workbook folderData, fileName

        ' Volcar datos desde el libro de datos a "Fact"
        getInfoData fileName, wsDest

        ' Cerrar archivo de datos
        wk.close_workbook fileName
    Else
        Debug.Print "Archivo no encontrado (omitido): " & folderData & fileName
    End If
End Sub

'-------------------------------------------------------------
' Lee del ActiveSheet del libro de datos y escribe en "Fact"
' - Origen exacto: A2:L(lastRowSrc) según col A
' - Destino exacto: desde A3, anexando si ya hay datos
'-------------------------------------------------------------
Private Sub getInfoData(ByVal dataWbName As String, ByVal wsDest As Worksheet)
    Dim wbData As Workbook
    Dim wsSrc As Worksheet
    Dim lastRowSrc As Long
    Dim destRow As Long
    Dim arr As Variant

    Set wbData = Workbooks(dataWbName)
    Set wsSrc = wbData.ActiveSheet  ' Mantener comportamiento original

    ' Última fila con datos en columna A
    lastRowSrc = wsSrc.Cells(wsSrc.Rows.Count, "A").End(xlUp).Row
    If lastRowSrc < 2 Then Exit Sub  ' No hay datos debajo del encabezado
    
    ' trasladar no. de docs a la columna M
    arr = wsSrc.Range("B1:B" & lastRowSrc).Value
    wsSrc.Range("M1").Resize(UBound(arr, 1), UBound(arr, 2)).Value = arr
    
    ' Leer por array sin Copy/Paste
    arr = wsSrc.Range("L2:M" & lastRowSrc).Value

    ' Determinar fila destino (A3 en primera carga; luego anexar)
    destRow = wsDest.Cells(wsDest.Rows.Count, "B").End(xlUp).Row + 1
    If destRow < 3 Then destRow = 3  ' asegurar inicio en A3

    ' Escribir en destino redimensionando al tamaño del array
    wsDest.Range("A" & destRow).Resize(UBound(arr, 1), UBound(arr, 2)).Value = arr
End Sub

'-------------------------------------------------------------
' Fórmulas (mantenidas, sin Select/Activate)
' ------------------------------------------------------------
Public Function aplicarFormulas()
    Const SHEETNAME As String = "Fact"
    Dim ws As Worksheet
    Dim ultimaFila As Long

    Set ws = Worksheets(SHEETNAME)
    ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If ultimaFila < 2 Then Exit Function

    With ws.Range("L2:L" & ultimaFila)
        .Formula = "4"
        .Value = .Value
    End With

    With ws.Range("M2:M" & ultimaFila)
        .Formula = "=IFERROR(VLOOKUP(K2,Monitor!C:P,6,0),"""")"
        .Value = .Value
    End With

    With ws.Range("N2:N" & ultimaFila)
        .Formula = "=IFERROR(VLOOKUP(K2,Monitor!C:P,5,0),"""")"
        .Value = .Value
    End With

    With ws.Range("O2:O" & ultimaFila)
        .Formula = "=IFERROR(VLOOKUP(K2,Monitor!C:P,14,0),"""")"
        .Value = .Value
    End With

    With ws.Range("P2:P" & ultimaFila)
        .Formula = "=IFERROR(VLOOKUP(K2,Monitor!C:P,4,0),"""")"
        .Value = .Value
    End With
End Function




