VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsGenerarReporte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Function RutaExiste(ruta) As Boolean
    Dim objFSO As Object
    
    ' Crear el objeto FileSystemObject
    Set objFSO = CreateObject("Scripting.FileSystemObject")
    
    ' Verificar si la ruta existe
    RutaExiste = objFSO.FolderExists(ruta)
    
    ' Limpiar el objeto
    Set objFSO = Nothing
End Function

Function ValidarCrearRutaSecuencial(ruta, tipoReporte) As String
    Dim objFSO As Object
   
    ' Crear el objeto FileSystemObject
    Set objFSO = CreateObject("Scripting.FileSystemObject")
    
    Select Case tipoReporte
        Case "Cuadre de Venta":
            ' Construir y validar la ruta de Cuadre de Venta
            ruta = ruta & tipoReporte & "\"
            If Not objFSO.FolderExists(ruta) Then
                objFSO.CreateFolder ruta
            End If
        Case "IVA General":
            ' Construir y validar la ruta de IVA General
            ruta = ruta & tipoReporte & "\"
            If Not objFSO.FolderExists(ruta) Then
                objFSO.CreateFolder ruta
            End If
    End Select
    
    ' Devolver la ruta
    ValidarCrearRutaSecuencial = ruta
    
    ' Limpiar el objeto
    Set objFSO = Nothing
End Function

    Function GuardarLibro(Carpeta, NombreArchivo)
        Dim RutaCompleta As String
        
        ' Construir la ruta completa del archivo
        RutaCompleta = Carpeta & NombreArchivo
        
        ActiveWorkbook.SaveAs fileName:=RutaCompleta, FileFormat:=50 ' 50 corresponde a .xlsb
        
        Debug.Print "Se guardo el reporte: " & RutaCompleta
          
        Exit Function
        
    End Function


