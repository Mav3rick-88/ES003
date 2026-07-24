VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsWorkbooksProperties"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Function open_workbook(folder As String, file As String)
    Workbooks.Open fileName:=folder & file
End Function

'=========================================================
' clsWorkbooksProperties
'=========================================================

' Devuelve True si existe el archivo en la ruta (folder + file)
Public Function FileExists(ByVal folder As String, ByVal file As String) As Boolean
    Dim fullPath As String
    fullPath = BuildPath(folder, file)
    FileExists = (Len(Dir(fullPath, vbNormal)) > 0)
End Function

' (Opcional) Devuelve True si existe el archivo usando ruta completa
Public Function FileExistsFullPath(ByVal fullPath As String) As Boolean
    FileExistsFullPath = (Len(Dir(fullPath, vbNormal)) > 0)
End Function

'----------------------- Helpers -------------------------
' Asegura que la carpeta termine con separador y compone la ruta
Private Function BuildPath(ByVal folder As String, ByVal file As String) As String
    If Len(folder) > 0 Then
        If Right$(folder, 1) <> Application.PathSeparator Then
            folder = folder & Application.PathSeparator
        End If
    End If
    BuildPath = folder & file
End Function


Function close_workbook(fileName As String)
     Windows(fileName).Activate
     Windows(fileName).Close
End Function

