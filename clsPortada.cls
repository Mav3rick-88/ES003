VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsPortada"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Function portada(periodo As String, Pais As String, vencimiento As Variant)

    Dim SHEETNAME As String
    SHEETNAME = "Portada"
    
    Sheets(SHEETNAME).Select
    
    Sheets(SHEETNAME).Range("periodo").Value = periodo
    Sheets(SHEETNAME).Range("pais").Value = Pais
    Range("vecimiento") = vencimiento
    Range("vecimiento").NumberFormat = "[$-x-sysdate]dddd, mmmm dd, yyyy"
    
End Function

