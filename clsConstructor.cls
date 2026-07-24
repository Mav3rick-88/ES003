VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsConstructor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'//----VARIABLES A NIVEL MODULAR.
Option Explicit
Dim nmMacro, shtMacro As String

'fecha
Public dtFullDate   As String
Public dtVenciDate As Date
Public dtDay_dd     As String
Public dtMonth_Text As String
Public dtMonth_M   As String
Public dtMonth_MM  As String
Public dtYear_yyyy    As String

'sociedad
Public scSociety As String
Public scCountry    As String
Public scNameSociety  As String
Public scCurrency  As String 'moneda del la sociedad

'plantillas
Public fdTemplates As String
Public fnTemp_CalculoIVA As String

'CuadreVenta
Public fdPrincipal As String
Public fn_CuadreVentas As String

'Libro de Compras
Public fdLibroCompras As String
Public fn_LibroCompras As String

'data
Public fdData As String
Public fn_BalanceAC As String
Public fn_Deudores As String
Public fn_21410100 As String
Public fn_FdeudoresPA As String
Public fn_FdeudoresPC As String
Public fn_Monitor As String

'Integraciones
Public fdIntegraciones As String
Public fn_PERCEPCION_IVA As String
Public fn_FACTURAS_ESPECIALES As String
Public fn_IVA_CREDITO_RETENCIONES As String
Public fn_IVA_CREDITO_FISCAL As String
Public fn_IVA_SERVICIOS As String
Public fn_IVA_IMPORTACIONES As String
Public fn_IVA_CORRIENTE As String
Public fn_IVA_DEBITO As String

'IVA General
Public fd_IVA_General As String
Public rep_IVA_General As String
Public rep_LibroVentas As String
Public rep_InfAnulados As String


Public Sub contructor()
    '----//
    shtMacro = "settings"
    Windows("Macro - Reportes S003 vS4.xlsm").Activate
    Sheets(shtMacro).Select
    
    Call MyUserPath
    Call myMacroName
    
    nmMacro = Sheets(shtMacro).Range("nameMacro").Value
    
    '//----FECHAS
    dtFullDate = Sheets(shtMacro).Range("fullDate").Value
    dtVenciDate = DateSerial(CInt(Year(Replace(dtFullDate, ".", "/"))), CInt(Month(Replace(dtFullDate, ".", "/"))) + 1, 12)
    dtDay_dd = Sheets(shtMacro).Range("day_dd").Value
    dtMonth_Text = Sheets(shtMacro).Range("month_mmmm").Value
    dtMonth_M = Sheets(shtMacro).Range("month_m").Value
    dtMonth_MM = Sheets(shtMacro).Range("month_mm").Value
    dtYear_yyyy = Sheets(shtMacro).Range("year_yyyy").Value
    '-------------------------------------------------------
    
    '//----SOCIEDAD
    scSociety = Sheets(shtMacro).Range("soc").Value
    scCountry = Sheets(shtMacro).Range("pais_soc").Value
    scNameSociety = Sheets(shtMacro).Range("name_soc").Value
    scCurrency = Sheets(shtMacro).Range("moneda").Value
    '-------------------------------------------------------
    
    '//------------------RUTAS Y ARCHIVOS-------------------
    '//----PLANTILLAS
    fdTemplates = Sheets(shtMacro).Range("folder_Plantillas").Value
    fnTemp_CalculoIVA = Sheets(shtMacro).Range("plantilla_CalculoIVA").Value
    
    '//----CUADRE DE VENTA
    fdPrincipal = Sheets(shtMacro).Range("folder_Principal").Value
    fn_CuadreVentas = Sheets(shtMacro).Range("archivo_CuadreVenta").Value
    
    '//----LIBRO COMPRAS
    fdLibroCompras = Sheets(shtMacro).Range("folder_LibroCompras").Value
    fn_LibroCompras = Sheets(shtMacro).Range("archivo_LibroCompras").Value
    
    '//----DATA
    fdData = Sheets(shtMacro).Range("folder_Data").Value
    fn_BalanceAC = Sheets(shtMacro).Range("data_BalanceAC").Value
    fn_Deudores = Sheets(shtMacro).Range("data_Deduores").Value
    fn_21410100 = Sheets(shtMacro).Range("data_21410100").Value
    fn_FdeudoresPA = Sheets(shtMacro).Range("data_FacturasD_PA").Value
    fn_FdeudoresPC = Sheets(shtMacro).Range("data_FacturasDPC").Value
    fn_Monitor = Sheets(shtMacro).Range("data_Monitor").Value
    
    '//----INTEGRACIONES
    fdIntegraciones = Sheets(shtMacro).Range("data_Integraciones").Value
    fn_PERCEPCION_IVA = Sheets(shtMacro).Range("int_21411600").Value
    fn_FACTURAS_ESPECIALES = Sheets(shtMacro).Range("int_21410700").Value
    fn_IVA_CREDITO_RETENCIONES = Sheets(shtMacro).Range("int_13210500").Value
    fn_IVA_CREDITO_FISCAL = Sheets(shtMacro).Range("int_13210400").Value
    fn_IVA_SERVICIOS = Sheets(shtMacro).Range("int_13210300").Value
    fn_IVA_IMPORTACIONES = Sheets(shtMacro).Range("int_13210200").Value
    fn_IVA_CORRIENTE = Sheets(shtMacro).Range("int_13210100").Value
    fn_IVA_DEBITO = Sheets(shtMacro).Range("int_21410100").Value
    
    '//----REPORTES IVA GENERAL
    fd_IVA_General = Sheets(shtMacro).Range("folder_IvaGeneral").Value
    rep_IVA_General = Sheets(shtMacro).Range("reporte_IvaGeneral").Value
    rep_LibroVentas = Sheets(shtMacro).Range("reporte_LibroVentas").Value
    rep_InfAnulados = Sheets(shtMacro).Range("rep_anulados").Value
    
End Sub

Private Sub myMacroName()                                 'pega nombre de mi macro master en una celda
    Range("nameMacro").Value = ActiveWorkbook.name
End Sub

Private Sub MyUserPath()                                  'pega la ruta del usuario en una celda
    Range("pathUsuario").Value = Environ("USERPROFILE")
End Sub

