VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "carga7_LibroVenta_Anulados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Dim c5 As New carga5_dt21410100

Sub FiltrarDatos()
        
        'APLICAMOS FORMULAS Y ORDENAMOS DOCUMENTOS
        '----metodo para aplicar formulas correspondientes PARA VENTA
        ActiveWorkbook.Sheets("Venta 1").Select
        c5.aplicarFormulasVenta

        '----metodo para aplicar formulas correspondientes PARA IVA
        ActiveWorkbook.Sheets("21410100").Select
        c5.orderDataIVA
        c5.aplicarFormulasIVA
   '----------------------
    
    Dim ws As Worksheet
    Dim wsD1 As Worksheet
    Dim wsD2 As Worksheet
    Dim rng As Range
    Dim lastRow As Long
    Dim x As Integer
    
        
            Set wsD1 = ActiveWorkbook.Worksheets("Anulados")
            Set wsD2 = ActiveWorkbook.Worksheets("Libro Ventas")
            
            For x = 1 To 2
            
                ' Establecer la hoja de trabajo
                If x = 1 Then
                Set ws = ActiveWorkbook.Worksheets("Venta 1")
                Else: Set ws = ActiveWorkbook.Worksheets("Venta 2")
                End If
        
                If Not ws.Range("A4").Value = "" Then
        
                    ws.Select
            
                    ' Encontrar la última fila con datos
                    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
            
                    ' Establecer el rango para aplicar el filtro
                    Set rng = ws.Range("A3:AM" & lastRow)
            
                    ' Aplicar filtro Anulados
                    rng.AutoFilter Field:=27, Criteria1:="=Anulado", Operator:=xlFilterValues
                    ' Verificar si hay datos después de aplicar el filtro
                    If rng.SpecialCells(xlCellTypeVisible).Count > 39 Then
                        rng.AutoFilter Field:=37, Criteria1:="=Consumidor Final", Operator:=xlFilterValues
            
                        If rng.SpecialCells(xlCellTypeVisible).Count > 39 Then
                            'copiamos la info. para la Libro Ventas - tabla de Consumidores
                            ws.Range("B4:B" & lastRow).SpecialCells(xlCellTypeVisible).Copy
                            wsD1.Select
            
                            If x = 1 Then
                            wsD1.Range("AT10").PasteSpecial xlPasteValues
                            ElseIf Not wsD1.Range("AT10").Value = "" Then
                                wsD1.Range("AS10").PasteSpecial xlPasteValues
                            Else
                                wsD1.Range("AT10").PasteSpecial xlPasteValues
                            End If
                                                       
                        End If
                        
                    End If
                    ws.Select
                    ws.AutoFilterMode = False
                End If
                
                If x = 2 Then
                    wsD1.Select
                    If Not Range("AT10").Value = "" Or Not Range("AS10").Value = "" Then
                        Call EliminarDuplicadosYCopiarValores("ANULADO-CONSUMIDORES", "Anulados")
                        Call EliminarFilas("ANULADO-CONSUMIDORES", "Anulados")
                        Call aplicarFormulas("ANULADO-CONSUMIDORES")
                    End If
                End If
                
            Next x
                
            '------------------------------------------------------------------------------------------------
            For x = 1 To 2
            
                ' Establecer la hoja de trabajo
                If x = 1 Then
                Set ws = ActiveWorkbook.Worksheets("Venta 1")
                Else: Set ws = ActiveWorkbook.Worksheets("Venta 2")
                End If
        
                If Not ws.Range("A4").Value = "" Then
        
                    ws.Select
            
                    ' Encontrar la última fila con datos
                    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
            
                    ' Establecer el rango para aplicar el filtro
                    Set rng = ws.Range("A3:AM" & lastRow)
            
                    ' Aplicar filtro Anulados
                    rng.AutoFilter Field:=27, Criteria1:="=Anulado", Operator:=xlFilterValues
                    ' Verificar si hay datos después de aplicar el filtro
                    If rng.SpecialCells(xlCellTypeVisible).Count > 39 Then
                        rng.AutoFilter Field:=37, Criteria1:="=Contribuyente", Criteria2:="=Revisar", Operator:=xlOr
            
                        If rng.SpecialCells(xlCellTypeVisible).Count > 39 Then
                            'copiamos la info. para la Libro Ventas - tabla de Consumidores
                            ws.Range("B4:B" & lastRow).SpecialCells(xlCellTypeVisible).Copy
                            wsD1.Select
            
                            If x = 1 Then
                            wsD1.Range("AT10").PasteSpecial xlPasteValues
                            ElseIf Not wsD1.Range("AT10").Value = "" Then
                                wsD1.Range("AS10").PasteSpecial xlPasteValues
                            Else
                                wsD1.Range("AT10").PasteSpecial xlPasteValues
                            End If
                                                       
                        End If
                        
                    End If
                    ws.Select
                    ws.AutoFilterMode = False
                End If
                
                If x = 2 Then
                    wsD1.Select
                    If Not Range("AT10").Value = "" Or Not Range("AS10").Value = "" Then
                        Call EliminarDuplicadosYCopiarValores("ANULADO-CONTRIBUYENTE", "Anulados")
                        Call EliminarFilas("ANULADO-CONTRIBUYENTE", "Anulados")
                        Call aplicarFormulas("ANULADO-CONTRIBUYENTE")
                    End If
                End If
                
            Next x

'            '------------------------------------------------------------------------------------------------

            For x = 1 To 2
            
                ' Establecer la hoja de trabajo
                If x = 1 Then
                Set ws = ActiveWorkbook.Worksheets("Venta 1")
                Else: Set ws = ActiveWorkbook.Worksheets("Venta 2")
                End If
        
                If Not ws.Range("A4").Value = "" Then
        
                    ws.Select
            
                    ' Encontrar la última fila con datos
                    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
            
                    ' Establecer el rango para aplicar el filtro
                    Set rng = ws.Range("A3:AM" & lastRow)
            
                    ' Aplicar filtro Anulados
                    rng.AutoFilter Field:=27, Criteria1:="=Movimiento Del Mes", Operator:=xlFilterValues
                    ' Verificar si hay datos después de aplicar el filtro
                    If rng.SpecialCells(xlCellTypeVisible).Count > 39 Then
                        rng.AutoFilter Field:=37, Criteria1:="=Consumidor Final", Operator:=xlFilterValues
            
                        If rng.SpecialCells(xlCellTypeVisible).Count > 39 Then
                            'copiamos la info. para la Libro Ventas - tabla de Consumidores
                            ws.Range("B4:B" & lastRow).SpecialCells(xlCellTypeVisible).Copy
                            wsD2.Select
                                       
                            If x = 1 Then
                            wsD2.Range("AT10").PasteSpecial xlPasteValues
                            ElseIf Not wsD2.Range("AT10").Value = "" Then
                                wsD2.Range("AS10").PasteSpecial xlPasteValues
                            Else
                                wsD2.Range("AT10").PasteSpecial xlPasteValues
                            End If
                                                       
                        End If
                        
                    End If
                    ws.Select
                    ws.AutoFilterMode = False
                End If
                
                If x = 2 Then
                    wsD2.Select
                    If Not Range("AT10").Value = "" Or Not Range("AS10").Value = "" Then
                        Call EliminarDuplicadosYCopiarValores("VENTA-CONSUMIDORES", "Libro Ventas")
                        Call EliminarFilas("VENTA-CONSUMIDORES", "Libro Ventas")
                        Call aplicarFormulas("VENTA-CONSUMIDORES")
                    End If
                End If
                
            Next x

'            '------------------------------------------------------------------------------------------------

            For x = 1 To 2
            
                ' Establecer la hoja de trabajo
                If x = 1 Then
                Set ws = ActiveWorkbook.Worksheets("Venta 1")
                Else: Set ws = ActiveWorkbook.Worksheets("Venta 2")
                End If
        
                If Not ws.Range("A4").Value = "" Then
        
                    ws.Select
            
                    ' Encontrar la última fila con datos
                    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
            
                    ' Establecer el rango para aplicar el filtro
                    Set rng = ws.Range("A3:AM" & lastRow)
            
                    ' Aplicar filtro Anulados
                    rng.AutoFilter Field:=27, Criteria1:="=Movimiento Del Mes", Operator:=xlFilterValues
                    ' Verificar si hay datos después de aplicar el filtro
                    If rng.SpecialCells(xlCellTypeVisible).Count > 39 Then
                        rng.AutoFilter Field:=37, Criteria1:="=Contribuyente", Operator:=xlFilterValues
            
                        If rng.SpecialCells(xlCellTypeVisible).Count > 39 Then
                            'copiamos la info. para la Libro Ventas - tabla de Consumidores
                            ws.Range("B4:B" & lastRow).SpecialCells(xlCellTypeVisible).Copy
                            wsD2.Select
            
                            If x = 1 Then
                            wsD2.Range("AT10").PasteSpecial xlPasteValues
                            ElseIf Not wsD2.Range("AT10").Value = "" Then
                                wsD2.Range("AS10").PasteSpecial xlPasteValues
                            Else
                                wsD2.Range("AT10").PasteSpecial xlPasteValues
                            End If
                                                       
                        End If
                        
                    End If
                    ws.Select
                    ws.AutoFilterMode = False
                End If
                
                If x = 2 Then
                    wsD2.Select
                    If Not Range("AT10").Value = "" Or Not Range("AS10").Value = "" Then
                        Call EliminarDuplicadosYCopiarValores("VENTA-CONTRIBUYENTES", "Libro Ventas")
                        Call EliminarFilas("VENTA-CONTRIBUYENTES", "Libro Ventas")
                        Call aplicarFormulas("VENTA-CONTRIBUYENTES")
                    End If
                End If
                
            Next x

'            '------------------------------------------------------------------------------------------------

Debug.Print "realizada la carga del libro de Ventas y Anulados..."
    
End Sub

Private Sub EliminarFilas(menu As String, shtName As String)

    Dim ultimaFila As Long
    Dim fila As Long
    Dim ws As Worksheet
    
    Set ws = ActiveWorkbook.Worksheets(shtName)
    

    Select Case menu
    
        Case "ANULADO-CONSUMIDORES":
            ultimaFila = ws.Range("W10").End(xlDown).Row
            Range("V" & ultimaFila + 1 & ":AH" & 23028).Delete Shift:=xlUp
        
        Case "ANULADO-CONTRIBUYENTE":
            ultimaFila = ws.Range("B10").End(xlDown).Row
            Range("A" & ultimaFila + 1 & ":T" & 34269).Delete Shift:=xlUp
        
        Case "VENTA-CONSUMIDORES":
            ultimaFila = ws.Range("AA10").End(xlDown).Row
            Range("Z" & ultimaFila + 1 & ":AP" & 942419).Delete Shift:=xlUp
        
        Case "VENTA-CONTRIBUYENTES":
            ultimaFila = ws.Range("B10").End(xlDown).Row
            Range("A" & ultimaFila + 1 & ":X" & 232771).Delete Shift:=xlUp
    
    End Select

 
    
    
End Sub


Sub EliminarDuplicadosYCopiarValores(menu As String, shtName As String)
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim lastRow2 As Long
    Dim rng As Range
    Dim rng2 As Range

    ' Establecer la hoja de trabajo
    Set ws = ActiveWorkbook.Worksheets(shtName)

    ' Encontrar la última fila con datos en la COLUMNA AT y AS
    lastRow2 = ws.Cells(ws.Rows.Count, "AS").End(xlUp).Row
    lastRow = ws.Cells(ws.Rows.Count, "AT").End(xlUp).Row

    Set rng = ws.Range("AT10:AT" & lastRow)
    Set rng2 = ws.Range("AS10:AS" & lastRow)

    ' Eliminar los valores duplicados
    If ws.Range("AT10").Value <> "" Then
       rng.RemoveDuplicates Columns:=1, Header:=xlNo
    End If
    
    If ws.Range("AS10").Value <> "" Then
       rng2.RemoveDuplicates Columns:=1, Header:=xlNo
    End If
    
    

    ' Encontrar la última fila con datos en las columna AT y AS después de eliminar duplicados
    lastRow2 = ws.Cells(ws.Rows.Count, "AS").End(xlUp).Row
    lastRow = ws.Cells(ws.Rows.Count, "AT").End(xlUp).Row

    ' Establecer el nuevo rango después de eliminar duplicados
    Set rng = ws.Range("AT10:AT" & lastRow)
    Set rng2 = ws.Range("AS10:AS" & lastRow2)
    
    'Movemos los datos del Rango AS a la columna AT
    If ws.Range("AS10").Value <> "" Then
       
       If lastRow2 = lastRow Then
        ws.Range("AS10").Copy
        ws.Range("AT10").Offset(1, 0).PasteSpecial xlPasteValues
        ws.Range("AS10").Clear
       Else
       
        ws.Range("AS10:AS" & Range("AS10").End(xlDown).Row).Copy
         ws.Range("AT10").End(xlDown).Offset(1, 0).PasteSpecial xlPasteValues
         rng2.Clear
         
         rng.RemoveDuplicates Columns:=1, Header:=xlNo
         lastRow = ws.Cells(ws.Rows.Count, "AT").End(xlUp).Row
         Set rng = ws.Range("AT10:AT" & lastRow)
         
        End If
        
         rng.RemoveDuplicates Columns:=1, Header:=xlNo
         lastRow = ws.Cells(ws.Rows.Count, "AT").End(xlUp).Row
         Set rng = ws.Range("AT10:AT" & lastRow)
        
    End If
    
    
    

    Select Case menu

        Case "ANULADO-CONSUMIDORES":
            ws.Range("W10:W" & lastRow).Value = rng.Value
            rng.Clear

        Case "ANULADO-CONTRIBUYENTE":
            ws.Range("B10:B" & lastRow).Value = rng.Value
            rng.Clear

        Case "VENTA-CONSUMIDORES":
            ws.Range("AA10:AA" & lastRow).Value = rng.Value
            rng.Clear

        Case "VENTA-CONTRIBUYENTES":
            ws.Range("B10:B" & lastRow).Value = rng.Value
            rng.Clear

    End Select
    
End Sub


Private Function aplicarFormulas(menu As String)
    
    Dim SHEETNAME As String
    Dim ultimaFila As Long
    
    Select Case menu
    
        Case "ANULADO-CONSUMIDORES":
            SHEETNAME = "Anulados"
            
            If Sheets(SHEETNAME).Range("W11").Value = "" Then
                ultimaFila = 10
            Else
                ultimaFila = Sheets(SHEETNAME).Range("W10").End(xlDown).Row
            End If
            
            
            '1. FORMULA X:
            With Sheets(SHEETNAME).Range("X10:X" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(W10,'Venta 1'!B:AJ,21,0),VLOOKUP(W10,'Venta 2'!B:Z,21,0)),VLOOKUP(W10,'21410100'!B:V,21,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
                
            '2. FORMULA Y:
            With Sheets(SHEETNAME).Range("Y10:Y" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(W10,'Venta 1'!B:AJ,6,0),VLOOKUP(W10,'Venta 2'!B:Z,6,0)),VLOOKUP(W10,'21410100'!B:G,6,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '3. FORMULA Z:
            With Sheets(SHEETNAME).Range("Z10:Z" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(W10,'Venta 1'!B:AK,30,0),VLOOKUP(W10,'Venta 2'!B:AK,30,0)),VLOOKUP(W10,'21410100'!B:AL,26,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '4. FORMULA AA:
            With Sheets(SHEETNAME).Range("AA10:AA" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(W10,'Venta 1'!B:AK,31,0),VLOOKUP(W10,'Venta 2'!B:AK,31,0)),VLOOKUP(W10,'21410100'!B:AL,27,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '5. FORMULA AB:
            With Sheets(SHEETNAME).Range("AB10:AB" & ultimaFila)
                .Formula = "=IF(IFERROR(IFERROR(VLOOKUP(W10,'Venta 1'!B:P,15,0),VLOOKUP(W10,'Venta 2'!B:P,15,0)),"""")=0,"""",IFERROR(IFERROR(VLOOKUP(W10,'Venta 1'!B:P,15,0),VLOOKUP(W10,'Venta 2'!B:P,15,0)),""""))"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '6. FORMULA AD:
            With Sheets(SHEETNAME).Range("AD10:AD" & ultimaFila)
                .Formula = "=(SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,Anulados!W10,'Venta 1'!AD:AD,""Exenta"",'Venta 1'!AC:AC,""Local"")+SUMIFS('Venta 2'!Y:Y,'Venta 2'!B:B,Anulados!W10,'Venta 2'!AD:AD,""Exenta"",'Venta 2'!AC:AC,""Local""))*-1"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '7. FORMULA AE:
            With Sheets(SHEETNAME).Range("AE10:AE" & ultimaFila)
                .Formula = "=(SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,Anulados!W10,'Venta 1'!AA:AA,""Anulado"")+SUMIFS('Venta 2'!Y:Y,'Venta 2'!B:B,Anulados!W10,'Venta 2'!AA:AA,""Anulado""))*-1"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '8. FORMULA AF:
            With Sheets(SHEETNAME).Range("AF10:AF" & ultimaFila)
                .Formula = "=(SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,Anulados!W10,'Venta 1'!AC:AC,""Exportacion"")+SUMIFS('Venta 2'!Y:Y,'Venta 2'!B:B,Anulados!W10,'Venta 2'!AC:AC,""Exportacion""))*-1"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '9. FORMULA AG:
            With Sheets(SHEETNAME).Range("AG10:AG" & ultimaFila)
                .Formula = "=SUM(AD10:AF10)"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '10. FORMULA AH:
            With Sheets(SHEETNAME).Range("AH10:AH" & ultimaFila)
                .Formula = "=IFERROR(VLOOKUP(W10,'Venta 1'!B:AM,38,0),"""")"
                .Value = .Value ' Copiar y pegar los valores
            End With
        '-----------------------------
            
        Case "ANULADO-CONTRIBUYENTE":
            SHEETNAME = "Anulados"
            
            If Sheets(SHEETNAME).Range("B11").Value = "" Then
                ultimaFila = 10
            Else
                ultimaFila = Sheets(SHEETNAME).Range("B10").End(xlDown).Row
            End If
            
            '1. FORMULA: =IFERROR(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:AJ,21,0),VLOOKUP(B10,'Venta 2'!B:Z,21,0)),VLOOKUP(B10,'21410100'!B:V,21,0)),""Revisar"")
            With Sheets(SHEETNAME).Range("C10:C" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:AJ,21,0),VLOOKUP(B10,'Venta 2'!B:Z,21,0)),VLOOKUP(B10,'21410100'!B:V,21,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
                
            '2. FORMULA: =IFERROR(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:AJ,6,0),VLOOKUP(B10,'Venta 2'!B:Z,6,0)),VLOOKUP(B10,'21410100'!B:G,6,0)),""Revisar"")
            With Sheets(SHEETNAME).Range("D10:D" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:AJ,6,0),VLOOKUP(B10,'Venta 2'!B:Z,6,0)),VLOOKUP(B10,'21410100'!B:G,6,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '3. FORMULA: =IFERROR(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:AK,31,0),VLOOKUP(B10,'Venta 2'!B:AK,31,0)),VLOOKUP(B10,'21410100'!B:AL,27,0)),""Revisar"")
            With Sheets(SHEETNAME).Range("E10:E" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:AK,31,0),VLOOKUP(B10,'Venta 2'!B:AK,31,0)),VLOOKUP(B10,'21410100'!B:AL,27,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '4. FORMULA: =IFERROR(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:AK,32,0),VLOOKUP(B10,'Venta 2'!B:AK,32,0)),VLOOKUP(B10,'21410100'!B:AL,28,0)),""Revisar"")
            With Sheets(SHEETNAME).Range("F10:F" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:AK,32,0),VLOOKUP(B10,'Venta 2'!B:AK,32,0)),VLOOKUP(B10,'21410100'!B:AL,28,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '5. FORMULA: =IFERROR(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:AK,33,0),VLOOKUP(B10,'Venta 2'!B:AK,33,0)),VLOOKUP(B10,'21410100'!B:AL,29,0)),""Revisar"")
            With Sheets(SHEETNAME).Range("G10:G" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:AK,33,0),VLOOKUP(B10,'Venta 2'!B:AK,33,0)),VLOOKUP(B10,'21410100'!B:AL,29,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '6. FORMULA: =SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,Anulados!B10,'Venta 1'!AD:AD,""Exenta"")+SUMIFS('Venta 2'!Y:Y,'Venta 2'!B:B,Anulados!B10,'Venta 2'!AD:AD,""Exenta"")
            With Sheets(SHEETNAME).Range("H10:H" & ultimaFila)
                .Formula = "=SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,Anulados!B10,'Venta 1'!AD:AD,""Exenta"")+SUMIFS('Venta 2'!Y:Y,'Venta 2'!B:B,Anulados!B10,'Venta 2'!AD:AD,""Exenta"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '7. FORMULA: =SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,Anulados!B10,'Venta 1'!AC:AC,""Exportacion"")*-1+SUMIFS('Venta 2'!Y:Y,'Venta 1'!B:B,Anulados!B10,'Venta 2'!AC:AC,""Exportacion"")*-1
            With Sheets(SHEETNAME).Range("I10:I" & ultimaFila)
                .Formula = "=SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,Anulados!B10,'Venta 1'!AC:AC,""Exportacion"")*-1+SUMIFS('Venta 2'!Y:Y,'Venta 1'!B:B,Anulados!B10,'Venta 2'!AC:AC,""Exportacion"")*-1"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '8. FORMULA: =(SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,Anulados!B10,'Venta 1'!AA:AA,""Anulado"")+SUMIFS('Venta 2'!Y:Y,'Venta 2'!B:B,Anulados!B10,'Venta 2'!AA:AA,""Anulado""))*-1
            With Sheets(SHEETNAME).Range("J10:J" & ultimaFila)
                .Formula = "=(SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,Anulados!B10,'Venta 1'!AA:AA,""Anulado"")+SUMIFS('Venta 2'!Y:Y,'Venta 2'!B:B,Anulados!B10,'Venta 2'!AA:AA,""Anulado""))*-1"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '9. FORMULA: =(SUMIFS('Venta 1'!AI:AI,'Venta 1'!B:B,Anulados!B10)+SUMIFS('Venta 2'!AI:AI,'Venta 2'!B:B,Anulados!B10))*-1
            With Sheets(SHEETNAME).Range("K10:K" & ultimaFila)
                .Formula = "=(SUMIFS('Venta 1'!AI:AI,'Venta 1'!B:B,Anulados!B10)+SUMIFS('Venta 2'!AI:AI,'Venta 2'!B:B,Anulados!B10))*-1"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '10. FORMULA: =IF($A$3=""MARIPOSA EL SALVADOR"",0,SUMIFS('Venta 1'!AJ:AJ,'Venta 1'!B:B,Anulados!B10)+SUMIFS('Venta 2'!AJ:AJ,'Venta 2'!B:B,Anulados!B10))
            With Sheets(SHEETNAME).Range("L10:L" & ultimaFila)
                .Formula = "=IF($A$3=""MARIPOSA EL SALVADOR"",0,SUMIFS('Venta 1'!AJ:AJ,'Venta 1'!B:B,Anulados!B10)+SUMIFS('Venta 2'!AJ:AJ,'Venta 2'!B:B,Anulados!B10))"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '11. FORMULA: =IF($A$3=""MARIPOSA EL SALVADOR"",SUMIFS('Venta 1'!AJ:AJ,'Venta 1'!B:B,Anulados!B10)*-1+SUMIFS('Venta 2'!AJ:AJ,'Venta 2'!B:B,Anulados!B10)*-1,0)
            With Sheets(SHEETNAME).Range("M10:M" & ultimaFila)
                .Formula = "=IF($A$3=""MARIPOSA EL SALVADOR"",SUMIFS('Venta 1'!AJ:AJ,'Venta 1'!B:B,Anulados!B10)*-1+SUMIFS('Venta 2'!AJ:AJ,'Venta 2'!B:B,Anulados!B10)*-1,0)"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '12. FORMULA: =""0""
            With Sheets(SHEETNAME).Range("N10:N" & ultimaFila)
                .Formula = "=""0"""
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '13. FORMULA: =""0""
            With Sheets(SHEETNAME).Range("O10:O" & ultimaFila)
                .Formula = "=""0"""
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '14. FORMULA: =""0""
            With Sheets(SHEETNAME).Range("P10:P" & ultimaFila)
                .Formula = "=""0"""
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '15. FORMULA:=SUM(H10:P10)
            With Sheets(SHEETNAME).Range("Q10:Q" & ultimaFila)
                .Formula = "=SUM(H10:P10)"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '16. FORMULA: =IF(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:P,15,0),VLOOKUP(B10,'Venta 2'!B:P,15,0)),"""")=0,"""",IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:P,15,0),VLOOKUP(B10,'Venta 2'!B:P,15,0)),""""))
            With Sheets(SHEETNAME).Range("R10:R" & ultimaFila)
                .Formula = "=IF(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:P,15,0),VLOOKUP(B10,'Venta 2'!B:P,15,0)),"""")=0,"""",IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:P,15,0),VLOOKUP(B10,'Venta 2'!B:P,15,0)),""""))"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '17. FORMULA: =IFERROR(VLOOKUP(B10,'Venta 1'!B:AM,38,0),"""")
            With Sheets(SHEETNAME).Range("S10:S" & ultimaFila)
                .Formula = "=IFERROR(VLOOKUP(B10,'Venta 1'!B:AM,38,0),"""")"
                .Value = .Value ' Copiar y pegar los valores
            End With
        '-----------------------------
        Case "VENTA-CONSUMIDORES":
            SHEETNAME = "Libro Ventas"
            
            If Sheets(SHEETNAME).Range("AA11").Value = "" Then
                ultimaFila = 10
            Else
                ultimaFila = Sheets(SHEETNAME).Range("AA10").End(xlDown).Row
            End If
            
            
            '1. FORMULA AB
            With Sheets(SHEETNAME).Range("AB10:AB" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(AA10,'Venta 1'!B:AJ,21,0),VLOOKUP(AA10,'Venta 2'!B:Z,21,0)),VLOOKUP(AA10,'21410100'!B:V,21,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '2. FORMULA AC
            With Sheets(SHEETNAME).Range("AC10:AC" & ultimaFila)
                .Formula = "=IFERROR(VLOOKUP(AA10,'Monitor'!C:H,2,FALSE),"""")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '3. FORMULA AD
            With Sheets(SHEETNAME).Range("AD10:AD" & ultimaFila)
                .Formula = "=IFERROR(VLOOKUP(AA10,'Monitor'!C:H,3,FALSE),"""")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '4. FORMULA AE
            With Sheets(SHEETNAME).Range("AE10:AE" & ultimaFila)
                .Formula = "=IFERROR(VLOOKUP(AA10,'Monitor'!C:H,4,FALSE),"""")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '5. FORMULA AF
            With Sheets(SHEETNAME).Range("AF10:AF" & ultimaFila)
                .Formula = "=IFERROR(VLOOKUP(AA10,'Monitor'!C:H,5,FALSE),"""")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '6. FORMULA AG
            With Sheets(SHEETNAME).Range("AG10:AG" & ultimaFila)
                .Formula = "=IFERROR(VLOOKUP(AA10,'Monitor'!C:H,6,FALSE),"""")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            ''
                
            '7. FORMULA AH
            With Sheets(SHEETNAME).Range("AH10:AH" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(AA10,'Venta 1'!B:AK,30,0),VLOOKUP(AA10,'Venta 2'!B:AK,30,0)),VLOOKUP(AA10,'21410100'!B:AL,26,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '8. FORMULA AI
            With Sheets(SHEETNAME).Range("AI10:AI" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(AA10,'Venta 1'!B:AK,31,0),VLOOKUP(AA10,'Venta 2'!B:AK,31,0)),VLOOKUP(AA10,'21410100'!B:AL,27,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '9. FORMULA AJ
            With Sheets(SHEETNAME).Range("AJ10:AJ" & ultimaFila)
                .Formula = "=IF(IFERROR(IFERROR(VLOOKUP(AA10,'Venta 1'!B:P,15,0),VLOOKUP(AA10,'Venta 2'!B:P,15,0)),"""")=0,"""",IFERROR(IFERROR(VLOOKUP(AA10,'Venta 1'!B:P,15,0),VLOOKUP(AA10,'Venta 2'!B:P,15,0)),""""))"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '10. FORMULA AK
            With Sheets(SHEETNAME).Range("AK10:AK" & ultimaFila)
                .Formula = "=""0"""
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '11. FORMULA AL
            With Sheets(SHEETNAME).Range("AL10:AL" & ultimaFila)
                .Formula = "=(SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,'Libro Ventas'!AA10,'Venta 1'!AD:AD,""Exenta"",'Venta 1'!AC:AC,""Local"")+SUMIFS('Venta 2'!Y:Y,'Venta 2'!B:B,'Libro Ventas'!AA10,'Venta 2'!AD:AD,""Exenta"",'Venta 2'!AC:AC,""Local""))*-1"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '12. FORMULA AM
            With Sheets(SHEETNAME).Range("AM10:AM" & ultimaFila)
                .Formula = "=(SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,'Libro Ventas'!AA10,'Venta 1'!AD:AD,""Gravada"",'Venta 1'!AC:AC,""Local"")+SUMIFS('Venta 2'!Y:Y,'Venta 2'!B:B,'Libro Ventas'!AA10,'Venta 2'!AD:AD,""Gravada"",'Venta 2'!AC:AC,""Local""))*-1"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '13. FORMULA AN
            With Sheets(SHEETNAME).Range("AN10:AN" & ultimaFila)
                .Formula = "=(SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,'Libro Ventas'!AA10,'Venta 1'!AC:AC,""Exportacion"")+SUMIFS('Venta 2'!Y:Y,'Venta 2'!B:B,'Libro Ventas'!AA10,'Venta 2'!AC:AC,""Exportacion""))*-1"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '14. FORMULA AO
            With Sheets(SHEETNAME).Range("AO10:AO" & ultimaFila)
                .Formula = "=SUM(AL10:AN10)"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '15. FORMULA AP
            With Sheets(SHEETNAME).Range("AP10:AP" & ultimaFila)
                .Formula = "=IFERROR(VLOOKUP(AA10,'Venta 1'!B:AM,38,0),IFERROR(VLOOKUP(AA10,'Venta 2'!B:AM,38,0),""""))"
                .Value = .Value ' Copiar y pegar los valores
            End With
        '-----------------------------
        
        Case "VENTA-CONTRIBUYENTES":
            SHEETNAME = "Libro Ventas"
            
            If Sheets(SHEETNAME).Range("B11").Value = "" Then
                ultimaFila = 10
            Else
                ultimaFila = Sheets(SHEETNAME).Range("B10").End(xlDown).Row
            End If
            
            
            '1. FORMULA C
            With Sheets(SHEETNAME).Range("C10:C" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:AJ,21,0),VLOOKUP(B10,'Venta 2'!B:Z,21,0)),VLOOKUP(B10,'21410100'!B:V,21,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            ''
            '2. FORMULA D
            With Sheets(SHEETNAME).Range("D10:D" & ultimaFila)
                .Formula = "=IFERROR(VLOOKUP(B10,'Monitor'!C:H,2,FALSE),"""")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '3. FORMULA E
            With Sheets(SHEETNAME).Range("E10:E" & ultimaFila)
                .Formula = "=IFERROR(VLOOKUP(B10,'Monitor'!C:H,3,FALSE),"""")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '4. FORMULA F
            With Sheets(SHEETNAME).Range("F10:F" & ultimaFila)
                .Formula = "=IFERROR(VLOOKUP(B10,'Monitor'!C:H,4,FALSE),"""")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '5. FORMULA G
            With Sheets(SHEETNAME).Range("G10:G" & ultimaFila)
                .Formula = "=IFERROR(VLOOKUP(B10,'Monitor'!C:H,5,FALSE),"""")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '6. FORMULA H
            With Sheets(SHEETNAME).Range("H10:H" & ultimaFila)
                .Formula = "=IFERROR(VLOOKUP(B10,'Monitor'!C:H,6,FALSE),"""")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            ''
            '7. FORMULA I:
            With Sheets(SHEETNAME).Range("I10:I" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:AK,31,0),VLOOKUP(B10,'Venta 2'!B:AK,31,0)),VLOOKUP(B10,'21410100'!B:AL,27,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '8. FORMULA J:
            With Sheets(SHEETNAME).Range("J10:J" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:AK,32,0),VLOOKUP(B10,'Venta 2'!B:AK,32,0)),VLOOKUP(B10,'21410100'!B:AL,28,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '9. FORMULA K:
            With Sheets(SHEETNAME).Range("K10:K" & ultimaFila)
                .Formula = "=IFERROR(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:AK,33,0),VLOOKUP(B10,'Venta 2'!B:AK,33,0)),VLOOKUP(B10,'21410100'!B:AL,29,0)),""Revisar"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '10. FORMULA: L
            With Sheets(SHEETNAME).Range("L10:L" & ultimaFila)
                .Formula = "=SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,'Libro Ventas'!B10,'Venta 1'!AD:AD,""Exenta"")+SUMIFS('Venta 2'!Y:Y,'Venta 2'!B:B,'Libro Ventas'!B10,'Venta 2'!AD:AD,""Exenta"")"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '11. FORMULA M:
            With Sheets(SHEETNAME).Range("M10:M" & ultimaFila)
                .Formula = "=SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,'Libro Ventas'!B10,'Venta 1'!AC:AC,""Exportacion"")*-1+SUMIFS('Venta 2'!Y:Y,'Venta 1'!B:B,'Libro Ventas'!B10,'Venta 2'!AC:AC,""Exportacion"")*-1"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '12. FORMULA N:
            With Sheets(SHEETNAME).Range("N10:N" & ultimaFila)
                .Formula = "=SUMIFS('Venta 1'!Y:Y,'Venta 1'!B:B,'Libro Ventas'!B10,'Venta 1'!AC:AC,""Local"")*-1+SUMIFS('Venta 2'!Y:Y,'Venta 2'!B:B,'Libro Ventas'!B10,'Venta 2'!AC:AC,""Local"")*-1"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '13. FORMULA O:
            With Sheets(SHEETNAME).Range("O10:O" & ultimaFila)
                .Formula = "=(SUMIFS('Venta 1'!AI:AI,'Venta 1'!B:B,'Libro Ventas'!B10)+SUMIFS('Venta 2'!AI:AI,'Venta 2'!B:B,'Libro Ventas'!B10))*-1"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '14. FORMULA P:
            With Sheets(SHEETNAME).Range("P10:P" & ultimaFila)
                .Formula = "=IF(N10=0,0,IF(IFERROR(VLOOKUP(B10,'21411600'!D:D,1,0),0)<>0,N10*0.01)*-1)"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '15. FORMULA Q:
            With Sheets(SHEETNAME).Range("Q10:Q" & ultimaFila)
                .Formula = "=IF($A$3=""MARIPOSA EL SALVADOR"",SUMIFS('Venta 1'!AJ:AJ,'Venta 1'!B:B,'Libro Ventas'!B10)*-1+SUMIFS('Venta 2'!AJ:AJ,'Venta 2'!B:B,'Libro Ventas'!B10)*-1,0)"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '16. FORMULA R:
            With Sheets(SHEETNAME).Range("R10:R" & ultimaFila)
                .Formula = "=""0"""
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '17. FORMULA S:
            With Sheets(SHEETNAME).Range("S10:S" & ultimaFila)
                .Formula = "=""0"""
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '18. FORMULA T:
            With Sheets(SHEETNAME).Range("T10:T" & ultimaFila)
                .Formula = "=""0"""
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '19. FORMULA U:
            With Sheets(SHEETNAME).Range("U10:U" & ultimaFila)
                .Formula = "=SUM(L10:T10)"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '20. FORMULA V:
            With Sheets(SHEETNAME).Range("V10:V" & ultimaFila)
                .Formula = "=IF(IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:P,15,0),VLOOKUP(B10,'Venta 2'!B:P,15,0)),"""")=0,"""",IFERROR(IFERROR(VLOOKUP(B10,'Venta 1'!B:P,15,0),VLOOKUP(B10,'Venta 2'!B:P,15,0)),""""))"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
            '21. FORMULA W:
            With Sheets(SHEETNAME).Range("W10:W" & ultimaFila)
                .Formula = "=IFERROR(VLOOKUP(B10,'Venta 1'!B:AM,38,0),IFERROR(VLOOKUP(B10,'Venta 2'!B:AM,38,0),""""))"
                .Value = .Value ' Copiar y pegar los valores
            End With
            
'            '22. FORMULA X:
'            With Sheets(SHEETNAME).Range("X10:X" & ultimaFila)
'                .Formula "=""0"""
'                .Value = .Value ' Copiar y pegar los valores
'            End With
              
    End Select
    
End Function
