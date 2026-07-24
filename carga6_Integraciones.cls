VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "carga6_Integraciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private wk As New clsWorkbooksProperties
Private sv As New clsGenerarReporte   ' Conservado por compatibilidad

'========================================================================
' Entrada principal (optimizada)
' - Procesa exactamente las mismas cuentas que el original:
'   1) 21411600  (fNameData1)  Limpia A3:U…  Pega desde A3
'   2) 21410700  (fNameData2)  Limpia A3:S…  Pega desde A3
'   3) (21410100)   *** Comentado en el original: NO se procesa aquí ***
'   4) 13210500  (fNameData4)  Limpia A3:S…  Pega desde A3
'   5) 13210400  (fNameData5)  Limpia A3:S…  Pega desde A3
'   6) 13210300  (fNameData6)  Limpia A3:S…  Pega desde A3
'   7) 13210200  (fNameData7)  Limpia A3:S…  Pega desde A3
'   8) 13210100  (fNameData8)  Limpia A3:S…  Pega desde A3
'========================================================================
Public Sub carga( _
    ByVal folderData As String, _
    ByVal fNameData1 As String, ByVal fNameData2 As String, _
    ByVal fNameData3 As String, ByVal fNameData4 As String, _
    ByVal fNameData5 As String, ByVal fNameData6 As String, _
    ByVal fNameData7 As String, ByVal fNameData8 As String, _
    ByVal fNameReporte As String)

    Dim wbRep As Workbook
    Dim oldCalc As XlCalculation
    Dim cfg As Variant, i As Long

'    '--- acelerar ejecución
'    With Application
'        .ScreenUpdating = False
'        .EnableEvents = False
'        oldCalc = .Calculation
'        .Calculation = xlCalculationManual
'        .DisplayAlerts = False
'    End With

    Set wbRep = Workbooks(fNameReporte)

    ' Tabla de trabajo (misma cobertura funcional que el código original)
    '   Campos: HojaDestino, Archivo, ColumnaFinLimpieza, PegaDesdeFila
    '   Nota: Se omite 21410100 (fNameData3) porque está comentada en el original.
    cfg = Array( _
        Array("21411600", fNameData1, "U", 3), _
        Array("21410700", fNameData2, "S", 3), _
        Array("13210500", fNameData4, "S", 3), _
        Array("13210400", fNameData5, "S", 3), _
        Array("13210300", fNameData6, "S", 3), _
        Array("13210200", fNameData7, "S", 3), _
        Array("13210100", fNameData8, "S", 3) _
    )

    '--- Procesar cada cuenta exactamente como hacía el original
    For i = LBound(cfg) To UBound(cfg)
        ProcessCuenta wbRep, folderData, CStr(cfg(i)(0)), CStr(cfg(i)(1)), CStr(cfg(i)(2)), CLng(cfg(i)(3))
    Next i

    '--- restaurar y guardar
    wbRep.Save
Cleanup:
'    With Application
'        .DisplayAlerts = True
'        .Calculation = oldCalc
'        .EnableEvents = True
'        .ScreenUpdating = True
'    End With

    Debug.Print "realizada la carga de todas las integraciones..."
End Sub

'========================================================================
' Procesa una cuenta:
' - Limpia destino (A3:ColFin ...).
' - Abre archivo, toma ActiveSheet("Detalle Cuenta") ? Origen A8:S(last).
' - Pega en HojaDestino desde A{rowStart} usando arrays (sin Copy/Paste).
' - Aplica fórmulas sólo para caso 21411600 (índice 1 en el original).
'========================================================================
Private Sub ProcessCuenta(ByVal wbRep As Workbook, ByVal folderData As String, _
                          ByVal hojaDestino As String, ByVal fileName As String, _
                          ByVal colFin As String, ByVal rowStart As Long)

    Dim wsDest As Worksheet
    Dim wbData As Workbook
    Dim wsData As Worksheet
    Dim lastSrc As Long
    Dim arr As Variant
    Dim hasData As Boolean

    Set wsDest = wbRep.Worksheets(hojaDestino)

    ' 1) Limpiar destino como el original
    ClearDestino wsDest, colFin, rowStart

    ' 2) Abrir y preparar origen
    wk.open_workbook folderData, fileName
    Set wbData = Workbooks(fileName)

    ' En el original se hacía Sheets("Detalle Cuenta").Select; aquí referenciamos directo.
    On Error Resume Next
    Set wsData = wbData.Worksheets("Detalle Cuenta")
    On Error GoTo 0
    If wsData Is Nothing Then GoTo CloseAndExit

    ' 3) Detectar datos y leer por arrays (A8:S{lastSrc})
    lastSrc = wsData.Cells(wsData.Rows.Count, "A").End(xlUp).Row
    If lastSrc >= 8 And Len(wsData.Range("A8").Value) > 0 Then
        arr = wsData.Range("A8:S" & lastSrc).Value
        hasData = True
    End If

    ' 4) Volcar a destino desde A{rowStart}
    If hasData Then
        wsDest.Range("A" & rowStart).Resize(UBound(arr, 1), UBound(arr, 2)).Value = arr

        ' 5) Fórmulas (sólo para 21411600, como en el Case 1 del original)
        If hojaDestino = "21411600" Then
            AplicarFormulas21411600 wsDest
        End If
    End If

CloseAndExit:
    wk.close_workbook fileName
End Sub

'========================================================================
' Limpia destino exactamente como el original:
' - Si hay dato en A{rowStart}, borra A{rowStart}:{colFin} hasta la última fila por A.
'========================================================================
Private Sub ClearDestino(ByVal ws As Worksheet, ByVal colFin As String, ByVal rowStart As Long)
    If Len(ws.Range("A" & rowStart).Value) > 0 Then
        Dim lastRow As Long
        lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If lastRow < rowStart Then lastRow = rowStart
        ws.Range("A" & rowStart & ":" & colFin & lastRow).ClearContents
    End If
End Sub

'========================================================================
' Fórmulas caso 21411600 (índice 1 en el original):
' - T: =SUMIF('Venta 1'!B:B,'21411600'!D3,'Venta 1'!AJ:AJ)+SUMIF('Venta 2'!B:B,'21411600'!D3,'Venta 2'!AJ:AJ)
' - U: =Q3-T3
' Se fijan como valores (como el original).
'========================================================================
Public Sub AplicarFormulas21411600(ByVal ws As Worksheet)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If lastRow < 3 Then Exit Sub

    With ws.Range("T3:T" & lastRow)
        .Formula = "=SUMIF('Venta 1'!B:B,'21411600'!D3,'Venta 1'!AJ:AJ)+SUMIF('Venta 2'!B:B,'21411600'!D3,'Venta 2'!AJ:AJ)"
        .Value = .Value
    End With

    With ws.Range("U3:U" & lastRow)
        .Formula = "=Q3-T3"
        .Value = .Value
    End With
End Sub

