VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "rep_LibroVentas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
 Sub CrearNuevoLibroYCopiaHojas(ruta As String, fName As String)
    Dim newWorkbook As Workbook
    Dim currentWorkbook As Workbook
    Dim ws As Worksheet
    Dim folder As String
    Dim file As String
    Dim filePath As String
    
    ' Establecer la ruta del archivo
    folder = ruta
    file = fName
    filePath = folder & file

    ' Establecer el libro de trabajo actual
    Set currentWorkbook = ActiveWorkbook

    ' Crear un nuevo libro de trabajo
    Set newWorkbook = Application.Workbooks.Add

    ' Recorre las hojas de trabajo en el libro de trabajo actual
    For Each ws In currentWorkbook.Sheets
        ' Copia las hojas específicas al nuevo libro de trabajo
        If ws.name = "Libro Ventas" Or ws.name = "Anulados" Or ws.name = "Venta 1" Or ws.name = "Venta 2" Then
            ws.Copy after:=newWorkbook.Sheets(newWorkbook.Sheets.Count)
        End If
    Next ws
    
    ' Recorre las hojas de trabajo en el nuevo libro de trabajo
    For i = newWorkbook.Sheets.Count To 1 Step -1
        ' Si la hoja no es una de las copiadas, la elimina
        If newWorkbook.Sheets(i).name <> "Libro Ventas" And newWorkbook.Sheets(i).name <> "Anulados" And newWorkbook.Sheets(i).name <> "Venta 1" And newWorkbook.Sheets(i).name <> "Venta 2" Then
            newWorkbook.Sheets(i).Delete
        End If
    Next i

    ' Guarda y cierra el nuevo libro de trabajo
    With newWorkbook
        .SaveAs fileName:=filePath, FileFormat:=50 ' 50 corresponde a .xlsb
        .Close
    End With
    
    Debug.Print "Se guardo correctamente el reporte de Libro Ventas..."

End Sub


