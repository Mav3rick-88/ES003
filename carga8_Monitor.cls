VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "carga8_Monitor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================
' Clase: carga8_Monitor (Refactor)
' Objetivo: Consolidar archivos "Monitor +num+.xlsx" en hoja "Monitor"
' - Sin .Select/.Activate
' - Sin Copy/Paste: usa arrays
' - Mantiene rangos origen/destino y lógica de doble tabla (A..H / K..R)
'==============================================
Option Explicit

Private wk As New clsWorkbooksProperties
Private sv As New clsGenerarReporte   ' Conservado por compatibilidad

'-------------------------------------------------------------
' Punto de entrada
' - folderData: ruta base de datos
' - fNameData: patrón con placeholder "+num+" (p.ej. "Monitor +num+.xlsx")
' - fNameReporte: nombre del libro de reporte ya abierto
'-------------------------------------------------------------
Public Sub carga(ByVal folderData As String, ByVal fNameData As String, ByVal fNameReporte As String)
    Dim wbReporte As Workbook
    Dim wsDest As Worksheet
    Dim i As Long
    Dim fileName As String

    ' 1) Referencias seguras al reporte y hoja destino
    Set wbReporte = Workbooks(fNameReporte)
    Set wsDest = wbReporte.Sheets("Monitor")

    ' 2) Iterar archivos Monitor +num+ (1,2,3,...) hasta que falte el siguiente
    i = 1
    Do
        fileName = Replace(fNameData, "+num+", CStr(i))
        If Not wk.FileExists(folderData, fileName) Then Exit Do

        ' Abrir archivo de datos
        wk.open_workbook folderData, fileName

        ' Volcar datos (sin activar/seleccionar)
        getInfoData fileName, wsDest

        ' Cerrar archivo de datos
        wk.close_workbook fileName

        i = i + 1
    Loop

    ' 3) Forzar conversión a texto en columnas requeridas
    ConvertColumnsToText wsDest

    ' 4) Aplicar fórmulas (C,D / M,N)
    aplicarFormulas wsDest

    ' 5) Guardar reporte explícitamente
    wbReporte.Save

    Debug.Print "Realizada la carga del MONITOR..."
End Sub

'-------------------------------------------------------------
' Transfiere columnas específicas desde el ActiveSheet del libro
' de datos hacia la hoja "Monitor" del reporte.
' Origen: C2,C… / K2,K… / H2,H… / G2,G… / P2,P… / F2,F… hasta última fila por C
' Destino:
'   - Tabla 1 (A,B,E,F,G,H) desde fila 3
'   - Si excede el límite, usar Tabla 2 (K,L,O,P,Q,R) desde fila 3
'-------------------------------------------------------------
Private Sub getInfoData(ByVal dataWbName As String, ByVal wsDest As Worksheet)
    Const MAXROWS As Long = 1048576
    Dim wbData As Workbook, wsSrc As Worksheet
    Dim lastRow As Long, n As Long
    Dim destRow As Long, useSecondTable As Boolean
    Dim arrC As Variant, arrK As Variant, arrH As Variant
    Dim arrG As Variant, arrP As Variant, arrF As Variant

    Set wbData = Workbooks(dataWbName)
    Set wsSrc = wbData.ActiveSheet

    ' Última fila según columna C (igual al original)
    lastRow = wsSrc.Cells(wsSrc.Rows.Count, "C").End(xlUp).Row
    If lastRow < 2 Then Exit Sub    ' no hay datos bajo encabezado

    ' Número de filas a trasladar (desde fila 2)
    n = lastRow - 1
    If n <= 0 Then Exit Sub

    ' Leer columnas por arrays (2..lastRow)
    arrC = wsSrc.Range("C2:C" & lastRow).Value
    arrK = wsSrc.Range("K2:K" & lastRow).Value
    arrH = wsSrc.Range("H2:H" & lastRow).Value
    arrG = wsSrc.Range("G2:G" & lastRow).Value
    arrP = wsSrc.Range("P2:P" & lastRow).Value
    arrF = wsSrc.Range("F2:F" & lastRow).Value

    ' Calcular fila de destino en tabla 1 (columna A)
    destRow = wsDest.Cells(wsDest.Rows.Count, "A").End(xlUp).Row
    If destRow < 3 Then
        destRow = 3
    Else
        destRow = destRow + 1
    End If

    ' Si se excede, usar segunda tabla en K
    If destRow + n - 1 > MAXROWS Then
        useSecondTable = True
        destRow = wsDest.Cells(wsDest.Rows.Count, "K").End(xlUp).Row
        If destRow < 3 Then
            destRow = 3
        Else
            destRow = destRow + 1
        End If
    Else
        useSecondTable = False
    End If

    ' Escribir en destino sin Copy/Paste
    If Not useSecondTable Then
        ' Tabla 1: A,B,E,F,G,H
        wsDest.Range("A" & destRow).Resize(n, 1).Value = arrC  ' C ? A
        wsDest.Range("B" & destRow).Resize(n, 1).Value = arrK  ' K ? B
        wsDest.Range("E" & destRow).Resize(n, 1).Value = arrH  ' H ? E
        wsDest.Range("F" & destRow).Resize(n, 1).Value = arrG  ' G ? F
        wsDest.Range("G" & destRow).Resize(n, 1).Value = arrP  ' P ? G
        wsDest.Range("H" & destRow).Resize(n, 1).Value = arrF  ' F ? H
    Else
        ' Tabla 2: K,L,O,P,Q,R
        wsDest.Range("K" & destRow).Resize(n, 1).Value = arrC  ' C ? K
        wsDest.Range("L" & destRow).Resize(n, 1).Value = arrK  ' K ? L
        wsDest.Range("O" & destRow).Resize(n, 1).Value = arrH  ' H ? O
        wsDest.Range("P" & destRow).Resize(n, 1).Value = arrG  ' G ? P
        wsDest.Range("Q" & destRow).Resize(n, 1).Value = arrP  ' P ? Q
        wsDest.Range("R" & destRow).Resize(n, 1).Value = arrF  ' F ? R
    End If
End Sub

'-------------------------------------------------------------
' Aplica fórmulas en hoja "Monitor" (sin .Select/.Activate)
' - Tabla 1: C = VLOOKUP(A,Fact!A:B,2), D = 4
' - Tabla 2: M = VLOOKUP(K,Fact!A:B,2), N = 4
'-------------------------------------------------------------
Public Function aplicarFormulas(ByVal ws As Worksheet)
    Dim ultimaFilaA As Long, ultimaFilaK As Long

    ultimaFilaA = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If ultimaFilaA >= 3 Then
        With ws.Range("C3:C" & ultimaFilaA)
            .Formula = "=IFERROR(VLOOKUP(A3,Fact!A:B,2,0),"""")"
            .Value = .Value
        End With
        With ws.Range("D3:D" & ultimaFilaA)
            .Formula = "4"
            .Value = .Value
        End With
    End If

    ultimaFilaK = ws.Cells(ws.Rows.Count, "K").End(xlUp).Row
    If ultimaFilaK >= 3 Then
        With ws.Range("M3:M" & ultimaFilaK)
            .Formula = "=IFERROR(VLOOKUP(K3,Fact!A:B,2,0),"""")"
            .Value = .Value
        End With
        With ws.Range("N3:N" & ultimaFilaK)
            .Formula = "4"
            .Value = .Value
        End With
    End If
End Function

'-------------------------------------------------------------
' Fuerza conversión a texto en columnas A,B y K,L
' (mantiene la lógica original con TextToColumns)
'-------------------------------------------------------------
Public Sub ConvertColumnsToText(ByVal ws As Worksheet)
    Dim columnas As Variant, i As Long
    Dim rngCol As Range, lastR As Long

    columnas = Array("A", "B", "K", "L")

    For i = LBound(columnas) To UBound(columnas)
        lastR = ws.Cells(ws.Rows.Count, columnas(i)).End(xlUp).Row
        If lastR < 1 Then lastR = 1
        Set rngCol = ws.Range(columnas(i) & "1:" & columnas(i) & lastR)

        ' Usamos DataType:=xlDelimited como en el original; sin seleccionar
        rngCol.TextToColumns Destination:=rngCol.Cells(1, 1), _
            DataType:=xlDelimited, TextQualifier:=xlDoubleQuote, _
            ConsecutiveDelimiter:=False, Tab:=False, Semicolon:=False, _
            Comma:=True, Space:=False, Other:=False
    Next i
End Sub





