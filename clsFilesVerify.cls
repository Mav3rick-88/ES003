VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsFilesVerify"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Function FileExists(FPath) As Boolean
    Dim fName  As String
    fName = Dir(FPath)
    If fName <> "" Then FileExists = True _
       Else: FileExists = False
End Function


Function pathExists() As Boolean
    pathExists = True
    
    Dim wholePathsArray() As String
    wholePathsArray = arrayConstructor()
    
    Dim pathToVerify As Variant
    Dim noErrors As Integer
    
    noErrors = 0
        
    For Each pathToVerify In wholePathsArray
        If Not FileExists(pathToVerify) Then
            pathExists = False
            
            noErrors = noErrors + 1
            
            Debug.Print "Error de archivo No. " & noErrors
            Debug.Print "la ruta: '" & pathToVerify & "' no existe..."
            Debug.Print "Para continuar con la ejecucion asegura que exista el archivo de la ruta especificada."
            Debug.Print
        End If
    Next pathToVerify
       
End Function

Private Function arrayConstructor() As String()
    
    Dim ct As New clsConstructor
    ct.contructor
    
    'definimos array para almacenar todas las rutas que vamos a utilizar en el proyecto.
    Dim arrayOfPaths(1 To 12) As String
    
    'asignamos en cada espacio del array las rutas a utilizar
    arrayOfPaths(1) = ct.fdTemplates & ct.fnTemp_CalculoIVA
    
    arrayOfPaths(2) = ct.fdPrincipal & ct.fn_CuadreVentas
        
    arrayOfPaths(3) = ct.fdLibroCompras & ct.fn_LibroCompras
    
    arrayOfPaths(4) = ct.fdData & ct.fn_BalanceAC
    arrayOfPaths(5) = ct.fdData & ct.fn_Deudores
'    arrayOfPaths(6) = ct.fdData & ct.fn_21410100
    
    arrayOfPaths(6) = ct.fdIntegraciones & ct.fn_PERCEPCION_IVA
    arrayOfPaths(7) = ct.fdIntegraciones & ct.fn_FACTURAS_ESPECIALES
    arrayOfPaths(8) = ct.fdIntegraciones & ct.fn_IVA_CREDITO_RETENCIONES
    arrayOfPaths(9) = ct.fdIntegraciones & ct.fn_IVA_CREDITO_FISCAL
    arrayOfPaths(10) = ct.fdIntegraciones & ct.fn_IVA_SERVICIOS
    arrayOfPaths(11) = ct.fdIntegraciones & ct.fn_IVA_IMPORTACIONES
    arrayOfPaths(12) = ct.fdIntegraciones & ct.fn_IVA_CORRIENTE

    
    'retornamos el array a esta funcion
    arrayConstructor = arrayOfPaths()
    
End Function


