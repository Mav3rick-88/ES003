VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "carga3_Venta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Dim wk  As New clsWorkbooksProperties
Dim sv As New clsGenerarReporte


Sub carga(folderPrincipal As String, fNameCuadre As String, folderData As String, fName21410100 As String, folderLibroCompras As String, fNameLibroCompras As String, fNameReporte As String, folder_Rep As String, fName_Anulados As String)

'----Seleccionamos la hoja de la plantilla que vamos a utilizar
    Windows(fNameReporte).Activate
    
'----abrimos el archivo de CUADRE DE VENTA para obtener la info.
    Call wk.open_workbook(folderPrincipal, fNameCuadre)
    Windows(fNameCuadre).Activate

'----metodo para relizar recorrido en la hojas de cuadre de venta
    Call recorridoHojas(fNameReporte, fNameCuadre)

'----metodo para sustituir de la columna L los valos con #NAME?
    Windows(fNameReporte).Activate
    ActiveWorkbook.Sheets("Venta 1").Select
    replaceValues
    ActiveWorkbook.Sheets("Venta 2").Select
    replaceValues
    
'----cerramos el archivo de data CUADRE DE VENTA
    Call wk.close_workbook(fNameCuadre)
    
'----metodo para obtener las info de las cuentas de ventas
    clientesVenta
    
'----metodo para obtener las info de las cuentas de ventas
    ProcessAnulados
    
    Call SaveAndDeleteSheet(folder_Rep, fName_Anulados)
           
'----Guardamos para liberar espacio en memoria
    Application.ActiveWorkbook.Save
        
    
''----Fin de la clase.
    Debug.Print "realizada la carga de informacion de Ventas..."

End Sub


Sub SaveAndDeleteSheet(folder As String, fileName As String)
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim newWb As Workbook
    Dim fullPath As String
    
    Set wb = ActiveWorkbook
    Set ws = wb.Sheets("Rev Anulados")
    
    ws.Copy
    Set newWb = ActiveWorkbook
    
    fullPath = folder & fileName
    Debug.Print fullPath
    newWb.SaveAs fileName:=fullPath, FileFormat:=xlExcel12
    newWb.Close SaveChanges:=False
    
    ws.Delete
End Sub


Sub ProcessAnulados()
    Dim wsVenta1 As Worksheet, wsVenta2 As Worksheet, wsRevAnulados As Worksheet
    Dim lastRowG1 As Long, lastRowG2 As Long, lastRowA As Long, lastRowF As Long, lastRowK As Long
    Dim rngCopy As Range, rngPaste As Range
    Dim rngVisible As Range
    
    ' Asigna las hojas de trabajo
    Set wsVenta1 = ActiveWorkbook.Sheets("Venta 1")
    Set wsVenta2 = ActiveWorkbook.Sheets("Venta 2")
    Set wsRevAnulados = ActiveWorkbook.Sheets("Rev Anulados")
    
    lastRowG1 = wsVenta1.Cells(wsVenta1.Rows.Count, "G").End(xlUp).Row
    lastRowG2 = wsVenta2.Cells(wsVenta2.Rows.Count, "G").End(xlUp).Row
    
    'TRASLADAR INFORMACION DE REFERENCIAS VENTA 1
    Set rngCopy = wsVenta1.Range("G4:G" & lastRowG1)
    Set rngPaste = wsRevAnulados.Range("A3")
    rngCopy.Copy
    rngPaste.PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False
    
    lastRowA = wsRevAnulados.Cells(wsRevAnulados.Rows.Count, "A").End(xlUp).Row
    wsRevAnulados.Range("A3:A" & lastRowA).RemoveDuplicates Columns:=1, Header:=xlNo
    
    lastRowA = wsRevAnulados.Cells(wsRevAnulados.Rows.Count, "A").End(xlUp).Row
    
    'TRASLADAR INFORMACION DE REFERENCIAS VENTA 2
    Set rngCopy = wsVenta2.Range("G4:G" & lastRowG2)
    Set rngPaste = wsRevAnulados.Cells(lastRowA + 1, "A")
    rngCopy.Copy
    rngPaste.PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False
    
    lastRowA = wsRevAnulados.Cells(wsRevAnulados.Rows.Count, "A").End(xlUp).Row
    wsRevAnulados.Range("A3:A" & lastRowA).RemoveDuplicates Columns:=1, Header:=xlNo
    
    lastRowA = wsRevAnulados.Cells(wsRevAnulados.Rows.Count, "A").End(xlUp).Row
    
    'FORMULAS REFERENCIAS
    wsRevAnulados.Range("B3:B" & lastRowA).Formula = _
        "=SUMIF('Venta 1'!G:G,A3,'Venta 1'!Y:Y) + SUMIF('Venta 2'!G:G,A3,'Venta 2'!Y:Y)"
    wsRevAnulados.Range("B3:B" & lastRowA).Value = wsRevAnulados.Range("B3:B" & lastRowA).Value
    
    wsRevAnulados.Range("C3:C" & lastRowA).Formula = "=IF(AND(ROUND(ABS(B3),1)>-0.01,ROUND(ABS(B3),1)<0.01),""Anulado"",""Movimiento del Mes"")"
    wsRevAnulados.Range("C3:C" & lastRowA).Value = wsRevAnulados.Range("C3:C" & lastRowA).Value
    
    'APLICAR FILTRO Y EXTRAER VALORES ANULADOS DE VENTA 1
    wsVenta1.Range("AO4:AO" & lastRowG1).Formula = "=VLOOKUP(G4,'Rev Anulados'!A:C,3,0)"
    wsVenta1.Range("AO4:AO" & lastRowG1).Value = wsVenta1.Range("AO4:AO" & lastRowG1).Value
    
    wsVenta1.Range("A3:AO3").AutoFilter Field:=41, Criteria1:="Anulado"
    Set rngVisible = wsVenta1.Range("B4:B" & lastRowG1).SpecialCells(xlCellTypeVisible)
    
    rngVisible.Copy
    wsRevAnulados.Range("F3").PasteSpecial Paste:=xlPasteValues
    
    lastRowF = wsRevAnulados.Cells(wsRevAnulados.Rows.Count, "F").End(xlUp).Row
    wsRevAnulados.Range("F3:F" & lastRowF).RemoveDuplicates Columns:=1, Header:=xlNo
    
    wsVenta1.AutoFilterMode = False
    
    'APLICAR FILTRO Y EXTRAER VALORES ANULADOS DE VENTA 2
    wsVenta2.Range("AO4:AO" & lastRowG2).Formula = "=VLOOKUP(G4,'Rev Anulados'!A:C,3,0)"
    wsVenta2.Range("AO4:AO" & lastRowG2).Value = wsVenta2.Range("AO4:AO" & lastRowG2).Value
    
    wsVenta2.Range("A3:AO3").AutoFilter Field:=41, Criteria1:="Anulado"
    lastRowF = wsRevAnulados.Cells(wsRevAnulados.Rows.Count, "F").End(xlUp).Row + 1
    Set rngVisible = wsVenta2.Range("B4:B" & lastRowG2).SpecialCells(xlCellTypeVisible)
    
    rngVisible.Copy
    wsRevAnulados.Cells(lastRowF, "F").PasteSpecial Paste:=xlPasteValues
    
    lastRowF = wsRevAnulados.Cells(wsRevAnulados.Rows.Count, "F").End(xlUp).Row
    wsRevAnulados.Range("F3:F" & lastRowF).RemoveDuplicates Columns:=1, Header:=xlNo
    
    wsVenta2.AutoFilterMode = False
    
    'FORMULAS DOCS. ANULADOS REFERENCIA
    lastRowF = wsRevAnulados.Cells(wsRevAnulados.Rows.Count, "F").End(xlUp).Row
    wsRevAnulados.Range("G3:G" & lastRowF).Formula = "=IFERROR(VLOOKUP(F3,'Venta 1'!B:V,21,0),VLOOKUP(F3,'Venta 2'!B:V,21,0))"
    wsRevAnulados.Range("G3:G" & lastRowF).Value = wsRevAnulados.Range("G3:G" & lastRowF).Value
    
    wsRevAnulados.Range("H3:H" & lastRowF).Formula = "=SUMIF('Venta 1'!B:B,F3,'Venta 1'!Y:Y) + SUMIF('Venta 2'!B:B,F3,'Venta 2'!Y:Y)"
    wsRevAnulados.Range("H3:H" & lastRowF).Value = wsRevAnulados.Range("H3:H" & lastRowF).Value
    
    'APLICAR FILTRO EN COLUMNA CLASIFICACION ANULADOS
    wsVenta1.Range("A3:AO3").AutoFilter Field:=24, Criteria1:="<>"
    Set rngVisible = wsVenta1.Range("B4:B" & lastRowG1).SpecialCells(xlCellTypeVisible)
    
    rngVisible.Copy
    wsRevAnulados.Range("K3").PasteSpecial Paste:=xlPasteValues
    
    lastRowK = wsRevAnulados.Cells(wsRevAnulados.Rows.Count, "K").End(xlUp).Row
    wsRevAnulados.Range("K3:K" & lastRowK).RemoveDuplicates Columns:=1, Header:=xlNo
    
    wsVenta1.AutoFilterMode = False
    
    wsVenta2.Range("A3:AO3").AutoFilter Field:=24, Criteria1:="<>"
    lastRowK = wsRevAnulados.Cells(wsRevAnulados.Rows.Count, "K").End(xlUp).Row + 1
     
    On Error Resume Next
    Set rngVisible = wsVenta2.Range("B4:B" & lastRowG2).SpecialCells(xlCellTypeVisible)
    On Error GoTo 0
     
    If Not rngVisible Is Nothing Then
        rngVisible.Copy
        wsRevAnulados.Cells(lastRowK, "K").PasteSpecial Paste:=xlPasteValues
        lastRowK = wsRevAnulados.Cells(wsRevAnulados.Rows.Count, "K").End(xlUp).Row
        wsRevAnulados.Range("K3:K" & lastRowK).RemoveDuplicates Columns:=1, Header:=xlNo
    End If
    
    wsVenta2.AutoFilterMode = False
    
    'FORMULAS DOCS. ANULADOS SAP
    lastRowK = wsRevAnulados.Cells(wsRevAnulados.Rows.Count, "K").End(xlUp).Row
    
    wsRevAnulados.Range("L3:L" & lastRowK).Formula = "=IFERROR(VLOOKUP(K3,'Venta 1'!B:V,21,0),VLOOKUP(K3,'Venta 2'!B:V,21,0))"
    wsRevAnulados.Range("L3:L" & lastRowK).Value = wsRevAnulados.Range("L3:L" & lastRowK).Value
    
    wsRevAnulados.Range("M3:M" & lastRowK).Formula = "=SUMIF('Venta 1'!B:B,K3,'Venta 1'!Y:Y) + SUMIF('Venta 2'!B:B,K3,'Venta 2'!Y:Y)"
    wsRevAnulados.Range("M3:M" & lastRowK).Value = wsRevAnulados.Range("M3:M" & lastRowK).Value
    
    wsRevAnulados.Range("N3:N" & lastRowK).Formula = "=MID(L3,4,2) & "" - "" & RIGHT(L3,4)"
    wsRevAnulados.Range("N3:N" & lastRowK).Value = wsRevAnulados.Range("N3:N" & lastRowK).Value


    'FORMULAS DE CLASIFICACION - VENTAS 1 Y 2
    wsVenta1.Range("AA4:AA" & lastRowG1).Formula = "=IF(X4<>"""",""Anulado"",IF(I4=""IP"",""Pago Mes Anterior"",IF(VLOOKUP(G4,'Rev Anulados'!A:C,3,0)=""Anulado"",""Anulado"",""Movimiento Del Mes"")))"
    wsVenta1.Range("AA4:AA" & lastRowG1).Value = wsVenta1.Range("AA4:AA" & lastRowG1).Value
        
    wsVenta2.Range("AA4:AA" & lastRowG2).Formula = "=IF(X4<>"""",""Anulado"",IF(I4=""IP"",""Pago Mes Anterior"",IF(VLOOKUP(G4,'Rev Anulados'!A:C,3,0)=""Anulado"",""Anulado"",""Movimiento Del Mes"")))"
    wsVenta2.Range("AA4:AA" & lastRowG2).Value = wsVenta2.Range("AA4:AA" & lastRowG2).Value

End Sub


Sub FiltrarYCopiarDatos()
    Dim wb As Workbook
    Dim wsOrigen As Worksheet
    Dim wsContado As Worksheet
    Dim wsCredito As Worksheet
    Dim rangoFiltro As Range
    Dim rangoDatos As Range
    Dim rangoContado As Range
    Dim rangoCredito As Range
    
    ' Establecer el libro de trabajo activo
    Set wb = ActiveWorkbook
    
    ' Establecer las hojas de trabajo
    Set wsOrigen = wb.Worksheets("21410100")
    Set wsContado = wb.Worksheets("Contado")
    Set wsCredito = wb.Worksheets("Credito")
    
    ' Establecer el rango de filtro y datos
    Set rangoFiltro = wsOrigen.Range("A8:AK8")
    Set rangoDatos = wsOrigen.Range("A9:AK" & wsOrigen.Cells(wsOrigen.Rows.Count, "A").End(xlUp).Row)
    
    ' Aplicar filtro por "Contado" en la columna AF (campo 32)
    rangoFiltro.AutoFilter Field:=32, Criteria1:="Contado"
    
    ' Copiar datos filtrados a la hoja "Contado" desde la celda A9
    Set rangoContado = rangoDatos.SpecialCells(xlCellTypeVisible)
    rangoContado.Copy Destination:=wsContado.Range("A9")
    
    ' Quitar filtro y aplicar filtro por "Credito" en la columna AF (campo 32)
    rangoFiltro.AutoFilter Field:=32
    rangoFiltro.AutoFilter Field:=32, Criteria1:="Credito"
    
    ' Copiar datos filtrados a la hoja "Credito" desde la celda A9
    Set rangoCredito = rangoDatos.SpecialCells(xlCellTypeVisible)
    rangoCredito.Copy Destination:=wsCredito.Range("A9")
    
    ' Quitar el filtro
    rangoFiltro.AutoFilter
End Sub


Private Function clientesVenta()
    
    Dim x As Integer
    Dim ultimaFila As Long
    Dim sht As String
    
    For x = 1 To 2
        If x = 1 Then
            sht = "Venta 1"
        Else
            sht = "Venta 2"
        End If
        
        Sheets("DM cuenta CP").Select
        
        Range("A2:C" & Range("A2").End(xlDown).Row).ClearContents
        
        ' Copiar información desde la hoja "Venta"
        Sheets(sht).Range("B4:B" & Sheets(sht).Cells(Rows.Count, "B").End(xlUp).Row).Copy
        
        ' Pegar información en la hoja "DM cuenta CP"
        Sheets("DM cuenta CP").Range("A2").PasteSpecial Paste:=xlPasteValues
        
        Sheets(sht).Range("E4:E" & Sheets(sht).Cells(Rows.Count, "E").End(xlUp).Row).Copy
        
        ' Pegar información en la hoja "DM cuenta CP"
        Sheets("DM cuenta CP").Range("B2").PasteSpecial Paste:=xlPasteValues
        
        'colocamos formula para saber los caracteres de la cuenta CP.
        ultimaFila = Sheets("DM cuenta CP").Cells(Rows.Count, "A").End(xlUp).Row
        With Sheets("DM cuenta CP").Range("C2:C" & ultimaFila)
        .Formula = "=LEN('DM cuenta CP'!$B2)"
        .Value = .Value ' Copiar y pegar los valores
        End With
        
        ' Aplicar filtro
        Sheets("DM cuenta CP").Select
        With Sheets("DM cuenta CP").Range("A1:C" & Sheets("DM cuenta CP").Cells(Rows.Count, "C").End(xlUp).Row)
            .AutoFilter Field:=3, Criteria1:=">=8"
            If Application.WorksheetFunction.Subtotal(3, .Columns(3)) > 1 Then
                .Offset(1, 0).EntireRow.Delete
            End If
            .AutoFilter
        End With
        
        'Aplicamos formula para determinar la columna AC de clientes
        
        ultimaFila = Sheets(sht).Cells(Rows.Count, "A").End(xlUp).Row
        
        With Sheets(sht).Range("AE4:AE" & ultimaFila)
            .Formula = "=IFERROR(VLOOKUP(B4,'DM cuenta CP'!A:C,2,0),"""")"
            .Value = .Value ' Copiar y pegar los valores
        End With
    Next x
    
    ActiveWorkbook.Sheets("DM cuenta CP").Delete

End Function


Private Function replaceValues()
    
        With Range("L:L")
        Dim buscar As Range
        Set buscar = .Find(What:="#NAME?", LookIn:=xlValues)
        
        If Not buscar Is Nothing Then
            Do
                buscar.Value = ""
                Set buscar = .FindNext(buscar)
            Loop While Not buscar Is Nothing
        End If
    End With
    
End Function


Private Function recorridoHojas(fName_Reporte As String, fName_Data As String) As Boolean
    
    Dim ws      As Worksheet
    Dim sht     As String
    
    For Each ws In ActiveWorkbook.Worksheets
        ws.Select
        If Not Range("A2").Value = "" Then
            recorridoHojas = True
            
            If ws.name = "Cuadre de Venta 1" Then
                sht = "Venta 1"
            ElseIf ws.name = "Cuadre de Venta 2" Then
                sht = "Venta 2"
            ElseIf ws.name = "Cuadre de Venta 3" Then
                sht = "Venta 3"
            ElseIf ws.name = "Cuadre de Venta 4" Then
                sht = "Venta 4"
            End If
            
            Range("A2:Z" & Range("A2").End(xlDown).Row).Copy
            Windows(fName_Reporte).Activate
            ActiveWorkbook.Sheets(sht).Select
            
            If Range("A4").Value <> "" Then
                Range("A" & Cells(Rows.Count, "A").End(xlUp).Row).Offset(1, 0).PasteSpecial xlPasteValues
            Else
                Range("A4").PasteSpecial xlPasteValues
            End If
            
            
        ElseIf recorridoHojas Then
            recorridoHojas = True
        Else: recorridoHojas = False
        
        End If
        Windows(fName_Data).Activate
    Next ws

End Function

