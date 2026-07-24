Attribute VB_Name = "Main"

Option Explicit
Sub mainReporte()

    Dim Inicio As Date
    Inicio = Now()
    
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    
    Dim verify  As New clsFilesVerify 'crearmos el objeto verify
    
    'entramos a la clase del objeto verify para validar todos los archivos que se utilizaran en la ejecucion
    If Not verify.pathExists Then
        GoTo errorVerifyFiles:
    End If
    
    '----definimos la clase constructor para las variables
    Dim ct As New clsConstructor
    Dim wk As New clsWorkbooksProperties
    Dim sv As New clsGenerarReporte
    Dim pt As New clsPortada
    Dim lv As New rep_LibroVentas
    
    Dim c1 As New carga1_BalanceAC
    Dim c2 As New carga2_Deudores
    Dim c3 As New carga3_Venta
    Dim c4 As New carga4_LibroCompras
    Dim c5 As New carga5_dt21410100
    Dim c6 As New carga6_Integraciones
    Dim c7 As New carga7_LibroVenta_Anulados
    Dim c8 As New carga8_Monitor
    Dim c9 As New carga9_FacturasDeudores
        
    '----metodo constructor
    ct.contructor

    '----metodos para realizar reporte de calculo de IVA general

    '----metodo para generar el archivo de reporte para ir guardando cambios y liberando espacio de memoria.
    Call wk.open_workbook(ct.fdTemplates, ct.fnTemp_CalculoIVA)

    If Not sv.RutaExiste(ct.fd_IVA_General) Then
        Call sv.ValidarCrearRutaSecuencial(ct.fdPrincipal, "IVA General")
        Call sv.GuardarLibro(ct.fd_IVA_General, ct.rep_IVA_General)
    Else
        Call sv.GuardarLibro(ct.fd_IVA_General, ct.rep_IVA_General)
    End If
    
    '----metodo parar cargar BALANCE AC
    Call c1.carga(ct.fdData, ct.fn_BalanceAC, ct.rep_IVA_General)

    '----metodo parar cargar DEUDORES
    Call c2.carga(ct.fdData, ct.fn_Deudores, ct.rep_IVA_General)

    '----metodo parar cargar VENTA
    Call c3.carga(ct.fdPrincipal, ct.fn_CuadreVentas, ct.fdData, ct.fn_21410100, ct.fdLibroCompras, ct.fn_LibroCompras, ct.rep_IVA_General, ct.fd_IVA_General, ct.rep_InfAnulados)

    '----metodo parar cargar LIBRO DE COMPRAS
    Call c4.carga(ct.fdLibroCompras, ct.fn_LibroCompras, ct.rep_IVA_General)

    '----metodo parar cargar data CUENTA 21410100
    Call c5.carga(ct.fdData, ct.fn_21410100, ct.rep_IVA_General)

    '----metodo parar cargar LAS INTEGRACIONES.
    Call c6.carga(ct.fdIntegraciones, ct.fn_PERCEPCION_IVA, ct.fn_FACTURAS_ESPECIALES, ct.fn_IVA_DEBITO, ct.fn_IVA_CREDITO_RETENCIONES, ct.fn_IVA_CREDITO_FISCAL, ct.fn_IVA_SERVICIOS, ct.fn_IVA_IMPORTACIONES, ct.fn_IVA_CORRIENTE, ct.rep_IVA_General)

    '----metodo para cargar FACTURAS DEUDORES
    Call c9.carga(ct.fdData, ct.fn_FdeudoresPA, ct.fn_FdeudoresPC, ct.rep_IVA_General)

    '----metodo para cargar REPORTE MONITOR
    Call c8.carga(ct.fdData, ct.fn_Monitor, ct.rep_IVA_General)

    '----metodo para realizar la carga de Libro Ventas y Anulados
    c7.FiltrarDatos
    
    '---borramos las hojas que no son necesarias
        ActiveWorkbook.Sheets("Monitor").Delete
        ActiveWorkbook.Sheets("Fact").Delete
'        ActiveWorkbook.Sheets("Rev Anulados").Delete
    
    '----metodo para realizar el reporte de libro de ventas
    Call lv.CrearNuevoLibroYCopiaHojas(ct.fd_IVA_General, ct.rep_LibroVentas)
    
    '----metodo para actualizar la portada del reporte
    Call pt.portada((StrConv(ct.dtMonth_Text, vbProperCase) & " " & ct.dtYear_yyyy), (StrConv(ct.scCountry, vbProperCase)), ct.dtVenciDate)

    '----cerramos el reporte y finzalizamos el proceso
    Application.ActiveWorkbook.Save
    Call wk.close_workbook(ct.rep_IVA_General)
    
    Debug.Print
            
errorVerifyFiles:

    Dim Fin    As Date
    Fin = Now()
    Dim tiempoEjecucion As String
    tiempoEjecucion = Format((Inicio - Fin), "HH:MM:SS")
    Debug.Print "Tiempo de ejecucion: ", tiempoEjecucion
    Exit Sub
    
    
End Sub







