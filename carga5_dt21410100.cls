VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "carga5_dt21410100"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==========================================
' Clase: carga5_dt21410100 (refactorizada)
' Prop�sito: Cargar data de 21410100 desde dos archivos numerados
'            y volcarla a la hoja "21410100" del reporte,
'            manteniendo exactamente los rangos originales.
'==========================================
Option Explicit

Private wk As New clsWorkbooksProperties

'-------------------------------------------------------------
' Punto de entrada
' - folderData: ruta del folder donde est�n los archivos de data
' - fNameData: patr�n con placeholder, ej: "S003 21410100 **num**.xlsx"
' - fNameReporte: nombre del libro de reporte ya abierto
' Flujo: abre num=1 ? consolida ? cierra; luego num=2 ? consolida ? cierra.
' Si un archivo no existe, lo salta sin error.
'-------------------------------------------------------------
Public Sub carga(ByVal folderData As String, ByVal fNameData As String, ByVal fNameReporte As String)
    Dim wbReporte As Workbook
    Dim wsDest As Worksheet
    Dim i As Long
    Dim fileName As String
    Dim anyImported As Boolean

    '--- Referencias seguras al reporte y hoja destino
    Set wbReporte = Workbooks(fNameReporte)
    Set wsDest = wbReporte.Sheets("21410100")

    '--- Secuencia requerida: primero **num** = 1, luego **num** = 2
    For i = 1 To 2
        fileName = Replace(fNameData, "**num**", CStr(i))

        If wk.FileExists(folderData, fileName) Then
            ' Abrir data con helper existente (compatibilidad con clsWorkbooksProperties)
            wk.open_workbook folderData, fileName

            ' Importar desde el libro reci�n abierto (sin activar/seleccionar)
            ' Origen: ActiveSheet del archivo de datos (igual que el original)
            ' Rango origen: A3:Z(lastRow)  ->  Destino: "21410100"!A4
            getInfoData fNameReporte, fileName, wsDest

            ' Cerrar data
            wk.close_workbook fileName

            anyImported = True
        Else
            ' Si no existe, continuar sin error
            Debug.Print "Archivo no encontrado (omitido): " & folderData & fileName
        End If
    Next i

    '--- Guardar el reporte expl�citamente
    wbReporte.Save

    Debug.Print IIf(anyImported, "Carga 21410100 completada.", "No se importaron archivos para 21410100.")
End Sub


'-------------------------------------------------------------
' Volcado de datos desde el archivo de data hacia el reporte
'-------------------------------------------------------------
Private Sub getInfoData(ByVal fNameReporte As String, ByVal dataWbName As String, ByVal wsDest As Worksheet)
    Dim wbData As Workbook
    Dim wsSrc As Worksheet
    Dim lastRowSrc As Long
    Dim destRow As Long
    Dim arr As Variant

    Set wbData = Workbooks(dataWbName)
    Set wsSrc = wbData.ActiveSheet  ' Igual que el original

    ' �ltima fila en origen por Columna A (igual al original)
    lastRowSrc = wsSrc.Cells(wsSrc.Rows.Count, "A").End(xlUp).Row

    ' Si no hay filas de datos (debajo de A3), no hacer nada
    If lastRowSrc < 3 Then Exit Sub

    ' Determinar la siguiente fila disponible en destino (columna A)
    destRow = wsDest.Cells(wsDest.Rows.Count, "A").End(xlUp).Row + 1
    If destRow < 4 Then destRow = 4  ' Asegurar que la primera carga inicie en A4

    ' Leer por array y escribir sin Copy/Paste
    ' Origen EXACTO: A3:Z(lastRowSrc)  ?  Destino: A{destRow}
    arr = wsSrc.Range("A3:Z" & lastRowSrc).Value
    wsDest.Range("A" & destRow).Resize(UBound(arr, 1), UBound(arr, 2)).Value = arr
End Sub


'-------------------------------------------------------------
' Asignaci�n de f�rmulas para "Venta 1" y "Venta 2"
'-------------------------------------------------------------
Public Function aplicarFormulasVenta()
    Dim ultimaFila As Long
    Dim i As Long
    Dim sht As String
    Dim ws As Worksheet

    For i = 1 To 2
        sht = "Venta " & CStr(i)
        Set ws = Worksheets(sht)

        ultimaFila = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If ultimaFila < 4 Then GoTo NextSheet

        With ws.Range("AB4:AB" & ultimaFila)
            .Formula = "=IFERROR(VLOOKUP(D4,DM!A:C,2,0),"""")"
            .Value = .Value
        End With

        With ws.Range("AC4:AC" & ultimaFila)
            .Formula = "=IFERROR(VLOOKUP(D4,DM!A:C,3,0),"""")"
            .Value = .Value
        End With

        With ws.Range("AD4:AD" & ultimaFila)
            .Formula = "=IF(IFERROR(VLOOKUP(B4,'21410100'!B:D,3,0),"""")=21410100,""Gravada"",""Exenta"")"
            .Value = .Value
        End With

        With ws.Range("AF4:AF" & ultimaFila)
            .Formula = "=IFERROR(VLOOKUP(AE4,'DM Deudores'!A:AL,4,0),"""")"
            .Value = .Value
        End With

        With ws.Range("AG4:AG" & ultimaFila)
            .Formula = "=IF(IFERROR(VLOOKUP(AE4,'DM Deudores'!A:Z,24,0),"""")=0,"""",IFERROR(VLOOKUP(AE4,'DM Deudores'!A:Z,24,0),""""))"
            .Value = .Value
        End With

        With ws.Range("AH4:AH" & ultimaFila)
            .Formula = "=IF(IFERROR(VLOOKUP(AE4,'DM Deudores'!A:Z,25,0),"""")=0,"""",IFERROR(VLOOKUP(AE4,'DM Deudores'!A:Z,25,0),""""))"
            .Value = .Value
        End With

        With ws.Range("AI4:AI" & ultimaFila)
            .Formula = "=IF(AD4=""Gravada"",ROUND(Y4*0.13,2),0)"
            .Value = .Value
        End With

        With ws.Range("AJ4:AJ" & ultimaFila)
            .Formula = "=IF(AND(C4=""S001"",OR(E4=10130,E4=10039)),Y4*0.01,IF(AND(C4=""S003"",IFERROR(VLOOKUP(B4,'21411600'!D:E,2,0),"""")=21411600,OR(D4=44011011,D4=45011011,D4=45011041)),ROUND(Y4*0.01,2),0))"
            .Value = .Value
        End With

        With ws.Range("AN4:AN" & ultimaFila)
            .Formula = "=IFERROR(VLOOKUP(B4,Monitor!C:H,3,0),""0"")"
            .Value = .Value
        End With

        With ws.Range("AK4:AK" & ultimaFila)
            .Formula = "=IF(AN4=1,""Consumidor Final"",IF(OR(AN4=3,AN4=5,AN4=0),""Contribuyente"",""Revisar""))"
            .Value = .Value
        End With

        With ws.Range("AL4:AL" & ultimaFila)
            .Formula = "=IF(AN4=1,""Consumidor Final"",IF(OR(AN4=3,AN4=5,AN4=0),""Contribuyente"",""Revisar""))"
            .Value = .Value
        End With

        With ws.Range("AM4:AM" & ultimaFila)
            .Formula = "=IF(AC4=""Local"","""",IF(OR(IFERROR(VLOOKUP(AE4,'DM Deudores'!A:C,3,0),"""")=""GT"",IFERROR(VLOOKUP(AE4,'DM Deudores'!A:C,3,0),"""")=""NI"",IFERROR(VLOOKUP(AE4,'DM Deudores'!A:C,3,0),"""")=""HN"",IFERROR(VLOOKUP(AE4,'DM Deudores'!A:C,3,0),"""")=""CR"",IFERROR(VLOOKUP(AE4,'DM Deudores'!A:C,3,0),"""")=""PA"",IFERROR(VLOOKUP(AE4,'DM Deudores'!A:C,3,0),"""")=""SV""),""Centroamerica"",""Resto del Mundo""))"
            .Value = .Value
        End With

NextSheet:
    Next i
End Function

'-------------------------------------------------------------
' Asignaci�n de f�rmulas para hoja "21410100"
'-------------------------------------------------------------
Public Function aplicarFormulasIVA()
    Const SHEETNAME As String = "21410100"
    Dim ws As Worksheet
    Dim ultimaFila As Long

    Set ws = Worksheets(SHEETNAME)
    ultimaFila = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    If ultimaFila < 4 Then Exit Function

    ' AA4:AA{ultimaFila} toma la f�rmula de AA2 (exacto al original, sin copiar/pegar)
    With ws.Range("AA4:AA" & ultimaFila)
        .Formula = ws.Range("AA4").Formula
        .Value = .Value
    End With

    With ws.Range("AD4:AD" & ultimaFila)
        .Formula = "=IFERROR(VLOOKUP(E4,'DM Deudores'!A:D,4,0),"""")"
        .Value = .Value
    End With

    With ws.Range("AE4:AE" & ultimaFila)
        .Formula = "=IF(IFERROR(VLOOKUP(E4,'DM Deudores'!A:Z,24,0),"""")=0,"""",IFERROR(VLOOKUP(E4,'DM Deudores'!A:Z,24,0),""""))"
        .Value = .Value
    End With

    With ws.Range("AF4:AF" & ultimaFila)
        .Formula = "=IF(IFERROR(VLOOKUP(E4,'DM Deudores'!A:Z,25,0),"""")=0,"""",IFERROR(VLOOKUP(E4,'DM Deudores'!A:Z,25,0),""""))"
        .Value = .Value
    End With

    With ws.Range("AG4:AG" & ultimaFila)
        .Formula = "=IF(AND(LEN(G4)>=8,IFERROR(FIND(""F"",G4,1),0)),""Consumidor Final"",IF(AND(LEN(G4)>=8,OR(IFERROR(FIND(""C"",G4,1),0),IFERROR(FIND(""T"",G4,1),0))),""Contribuyente"",""""))"
        .Value = .Value
    End With

    With ws.Range("AH4:AH" & ultimaFila)
        .Formula = "=IF(OR(IFERROR(VLOOKUP(B4,'Venta 1'!B:C,2,0),"""")=""S001"",IFERROR(VLOOKUP(B4,'Venta 2'!B:C,2,0),"""")=""S003"",IFERROR(VLOOKUP(B4,'Venta 1'!B:C,2,0),"""")=""S003"",IFERROR(VLOOKUP(B4,'Venta 1'!B:C,2,0),"""")=""S020"",IFERROR(VLOOKUP(B4,'Venta 1'!B:C,2,0),"""")=""S051""),""Registrado en Venta"",""No Registrado en Venta"")"
        .Value = .Value
    End With

    With ws.Range("AI4:AI" & ultimaFila)
        .Formula = "=SUMIF('Venta 1'!B:B,'21410100'!B4,'Venta 1'!AI:AI)+SUMIF('Venta 2'!B:B,'21410100'!B4,'Venta 2'!AI:AI)"
        .Value = .Value
    End With

    With ws.Range("AJ4:AJ" & ultimaFila)
        .Formula = "=Y4-AI4"
        .Value = .Value
    End With
End Function

'-------------------------------------------------------------
' Ordenamiento sin Select/Activate
'-------------------------------------------------------------
Public Function orderDataIVA()
    Dim ws As Worksheet
    Set ws = Worksheets("21410100")

    With ws.Sort
        .SortFields.Clear
        .SortFields.Add2 Key:=ws.Range("K4:K1048576"), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=ws.Range("G4:G1048576"), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=ws.Range("B4:B1048576"), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SetRange ws.Range("A4:AA1048576")
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
End Function


