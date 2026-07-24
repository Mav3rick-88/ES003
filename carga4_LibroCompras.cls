VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "carga4_LibroCompras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private wk As New clsWorkbooksProperties
Private sv As New clsGenerarReporte   ' (conservado por compatibilidad)

'===========================================================
' Carga "Libro de Compras"
' - Destino: Hoja "Libro de Compras" del reporte
' - Limpia C4:Z{última por D} si D4 tiene datos
' - Origen: B4:Z{última por D} del ActiveSheet del archivo de datos
' - Pega en destino desde B4
' - Luego elimina filas A{última por D}:Z16165 en destino (como el original)
'===========================================================
Public Sub carga(ByVal folderData As String, ByVal fNameData As String, ByVal fNameReporte As String)
    Dim wbRep As Workbook, wsDest As Worksheet
    Dim wbData As Workbook, wsSrc As Worksheet
    Dim lastDest As Long, lastSrc As Long
    Dim arr As Variant
    Dim oldCalc As XlCalculation

'     Aceleradores
'    With Application
'        .ScreenUpdating = False
'        .EnableEvents = False
'        oldCalc = .Calculation
'        .Calculation = xlCalculationManual
'        .DisplayAlerts = False
'    End With

    ' Referencias seguras
    Set wbRep = Workbooks(fNameReporte)
    Set wsDest = wbRep.Worksheets("Libro de Compras")

    ' ================
    ' 1) Limpiar destino
    ' ================
    If Len(wsDest.Range("D4").Value) > 0 Then
        lastDest = LastRowDown(wsDest, "D", 4)        ' emula Range("D4").End(xlDown).Row
        If lastDest < 4 Then lastDest = 4
        wsDest.Range("C4:Z" & lastDest).ClearContents ' exactamente como el original
    End If

    ' ================
    ' 2) Abrir y validar origen
    ' ================
    wk.open_workbook folderData, fNameData
    Set wbData = Workbooks(fNameData)
    Set wsSrc = wbData.ActiveSheet   ' el original trabaja sobre la hoja activa

    ' Si no hay datos en D4 del origen, saltar
    If Len(wsSrc.Range("D4").Value) = 0 Then GoTo NoData

    ' Última fila en origen según D4.End(xlDown)
    lastSrc = LastRowDown(wsSrc, "D", 4)
    If lastSrc < 4 Then GoTo NoData

    ' ================
    ' 3) Transferencia por array (sin Copy/Paste)
    '    Origen EXACTO: B4:Z{lastSrc}  ?  Destino: B4
    ' ================
    arr = wsSrc.Range("B4:Z" & lastSrc).Value
    wsDest.Range("B4").Resize(UBound(arr, 1), UBound(arr, 2)).Value = arr

    ' ================
    ' 4) Eliminar filas sobrantes en destino (como el original)
    '    Determina última por D4.End(xlDown) y borra A{última}:Z16165
    ' ================
    Call EliminarFilasDestino(wsDest)

NoData:
    ' Cerrar archivo de datos
    wk.close_workbook fNameData

    ' Guardar reporte
    wbRep.Save

Cleanup:
'    With Application
'        .DisplayAlerts = True
'        .Calculation = oldCalc
'        .EnableEvents = True
'        .ScreenUpdating = True
'    End With

    Debug.Print "realizada la carga del Libro de Compras..."
End Sub

'---------------------------------------------
' Emula exactamente: Range("D4").End(xlDown).Row
' Nota: Si D4 está al final o hay huecos, End(xlDown) puede
'       saltar hasta la última fila; replicamos ese comportamiento.
'---------------------------------------------
Private Function LastRowDown(ByVal ws As Worksheet, ByVal col As String, ByVal startRow As Long) As Long
    Dim r As Range
    Set r = ws.Range(col & startRow)
    On Error Resume Next
    LastRowDown = r.End(xlDown).Row
    On Error GoTo 0
    ' Si End(xlDown) no avanzó (p.ej. r está vacío), devolvemos startRow
    If LastRowDown = 0 Then LastRowDown = startRow
End Function

'---------------------------------------------
' Eliminar filas como el original:
' - última por D4.End(xlDown)
' - borra A{última}:Z16165 (Shift:=xlUp)
'---------------------------------------------
Private Sub EliminarFilasDestino(ByVal ws As Worksheet)
    Dim ultimaFila As Long
    ultimaFila = LastRowDown(ws, "D", 4)
    If ultimaFila < 4 Then ultimaFila = 4

    ' Proteger ante rangos fuera de orden
    If ultimaFila <= 16165 Then
        ws.Range("A" & ultimaFila & ":Z" & 16165).Delete Shift:=xlUp
    End If
End Sub

