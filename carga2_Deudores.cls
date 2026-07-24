VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "carga2_Deudores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================
' Clase: carga2_Deudores (Refactor)
' Objetivo: Cargar datos a "DM Deudores"
' - Origen: A2:AT (última fila por col A)
' - Destino: A2 (redimensiona al tamaño)
' - Sin .Select/.Activate ni Copy/Paste
'==============================================
Option Explicit

Private wk As New clsWorkbooksProperties
Private sv As New clsGenerarReporte   ' Conservado por compatibilidad

'-------------------------------------------------------------
' Punto de entrada
'-------------------------------------------------------------
Public Sub carga(ByVal folderData As String, ByVal fNameData As String, ByVal fNameReporte As String)
    Dim wbReporte As Workbook
    Dim wsDest As Worksheet
    Dim lastDest As Long

    ' 1) Referencias seguras al reporte y hoja destino
    Set wbReporte = Workbooks(fNameReporte)
    Set wsDest = wbReporte.Sheets("DM Deudores")

    ' 2) Limpiar datos existentes en destino (A2:AT{last})
    If Len(wsDest.Range("A2").Value) > 0 Then
        lastDest = wsDest.Cells(wsDest.Rows.Count, "A").End(xlUp).Row
        If lastDest < 2 Then lastDest = 2
        wsDest.Range("A2:AT" & lastDest).ClearContents
    End If

    ' 3) Abrir archivo de datos
    wk.open_workbook folderData, fNameData

    ' 4) Volcar datos desde el archivo (sin activar/seleccionar)
    getInfoData fNameReporte, fNameData, wsDest

    ' 5) Cerrar archivo de datos
    wk.close_workbook fNameData

    ' 6) Guardar reporte explícitamente
    wbReporte.Save

    Debug.Print "realizada la carga de DM Deudores..."
End Sub

'-------------------------------------------------------------
' Lee del ActiveSheet del libro de datos y escribe en "DM Deudores"
' - Origen exacto: A2:AT(lastRowSrc) según col A
' - Destino exacto: A2 (redimensiona por tamaño)
'-------------------------------------------------------------
Private Sub getInfoData(ByVal fNameReporte As String, ByVal dataWbName As String, ByVal wsDest As Worksheet)
    Dim wbData As Workbook
    Dim wsSrc As Worksheet
    Dim lastRowSrc As Long
    Dim arr As Variant

    Set wbData = Workbooks(dataWbName)
    Set wsSrc = wbData.ActiveSheet   ' Mantener comportamiento original

    ' Última fila con datos en columna A
    lastRowSrc = wsSrc.Cells(wsSrc.Rows.Count, "A").End(xlUp).Row
    If lastRowSrc < 2 Then Exit Sub  ' No hay datos debajo del encabezado

    ' Leer por array y escribir sin copiar/pegar
    ' Origen: A2:AT{lastRowSrc}  ?  Destino: A2
    arr = wsSrc.Range("A2:AT" & lastRowSrc).Value
    wsDest.Range("A2").Resize(UBound(arr, 1), UBound(arr, 2)).Value = arr
End Sub





