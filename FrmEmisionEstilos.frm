VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmEmisionEstilos 
   Caption         =   "Estilos Por Cliente Completos y Cotizados"
   ClientHeight    =   5730
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11565
   LinkTopic       =   "Form1"
   ScaleHeight     =   5730
   ScaleWidth      =   11565
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraPrecioVentaProm 
      Caption         =   "Seleccionar"
      Height          =   1665
      Left            =   3600
      TabIndex        =   2
      Top             =   2160
      Visible         =   0   'False
      Width           =   4140
      Begin VB.CheckBox chkPrecioVentaProm 
         Caption         =   "Mostrar Precio de Venta Promedio"
         Height          =   240
         Left            =   405
         TabIndex        =   4
         Top             =   495
         Width           =   2790
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   795
         TabIndex        =   3
         Top             =   870
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmEmisionEstilos.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin GridEX20.GridEX DG_EstCli 
      Height          =   4290
      Left            =   0
      TabIndex        =   0
      Top             =   240
      Width           =   11040
      _ExtentX        =   19473
      _ExtentY        =   7567
      Version         =   "2.0"
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   1
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmEmisionEstilos.frx":0097
      Column(2)       =   "FrmEmisionEstilos.frx":015F
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmEmisionEstilos.frx":0203
      FormatStyle(2)  =   "FrmEmisionEstilos.frx":033B
      FormatStyle(3)  =   "FrmEmisionEstilos.frx":03EB
      FormatStyle(4)  =   "FrmEmisionEstilos.frx":049F
      FormatStyle(5)  =   "FrmEmisionEstilos.frx":0577
      FormatStyle(6)  =   "FrmEmisionEstilos.frx":062F
      FormatStyle(7)  =   "FrmEmisionEstilos.frx":070F
      FormatStyle(8)  =   "FrmEmisionEstilos.frx":07BB
      ImageCount      =   0
      PrinterProperties=   "FrmEmisionEstilos.frx":086B
   End
   Begin FunctionsButtons.FunctButt FuncButt1 
      Height          =   675
      Left            =   120
      TabIndex        =   1
      Top             =   4800
      Width           =   11115
      _ExtentX        =   19606
      _ExtentY        =   1191
      Custom          =   $"FrmEmisionEstilos.frx":0A43
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1080
      ControlHeigth   =   650
      ControlSeparator=   30
   End
End
Attribute VB_Name = "FrmEmisionEstilos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public anio As String
Public mes As String
Public opcion As String


Private Sub CambiarPrecioVentaPromedio()
On Error GoTo errx
Dim sSql As String
Dim vResp As Variant

vResp = MsgBox("Confirma Cambio", vbYesNo, "Mensaje")
If vResp = vbNo Then
    Me.fraPrecioVentaProm.Visible = False
    Exit Sub
End If

sSql = "COSTOS_CAMBIA_MOSTRAR_PRECIO_FOB_PROMEDIO '$','$','$'"
sSql = VBsprintf(sSql, DG_EstCli.Value(DG_EstCli.Columns("COD_CLIENTE").Index), DG_EstCli.Value(DG_EstCli.Columns("COD_TEMCLI").Index), DG_EstCli.Value(DG_EstCli.Columns("EST_CLIENTE").Index))

ExecuteCommandSQL cCONNECT, sSql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Me.fraPrecioVentaProm.Visible = False

cargarEstilosCotizacion

Exit Sub
errx:
    errores err.Number
    
End Sub


Public Sub cargarEstilosCotizacion()
On Error GoTo errx
Dim strSQL As String

    If opcion = "1" Then
    
    strSQL = "EXEC GERENCIAL_CLIENTES_TEMPORADAS_ESTILOS_COSTOS_EMISION_ENTREGA_GERENCIA 's','n','" & anio & "','" & mes & "'"

    Else
    
    strSQL = "EXEC GERENCIAL_CLIENTES_TEMPORADAS_ESTILOS_COSTOS_EMISION_ENTREGA_GERENCIA 's','s','" & anio & "','" & mes & "'"

    End If
    
    
    Set DG_EstCli.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    DG_EstCli.FrozenColumns = 4
    
    
Exit Sub

errx:
    errores err.Number
End Sub


Private Sub FuncButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Select Case ActionName
        Case "CAMBIOESTADO"
            CambiodeEstado
        Case "IMPRIMIR"
            If DG_EstCli.RowCount = 0 Then Exit Sub
            Load frmCotizacionesAlternativas
            Set frmCotizacionesAlternativas.oParent = Me
            frmCotizacionesAlternativas.sCod_Cliente = DG_EstCli.Value(DG_EstCli.Columns("COD_CLIENTE").Index)
            frmCotizacionesAlternativas.sCod_Temcli = DG_EstCli.Value(DG_EstCli.Columns("COD_TEMCLI").Index)
            frmCotizacionesAlternativas.sCod_EstCli = DG_EstCli.Value(DG_EstCli.Columns("EST_CLIENTE").Index)
            frmCotizacionesAlternativas.Buscar
            frmCotizacionesAlternativas.Show vbModal
            Set frmCotizacionesAlternativas = Nothing
            
        Case "PRENDAS"
            Reporte
            
        Case "VALORIZADO"
            Reporte1
            
        Case "STATUSREALIZADO"
            If DG_EstCli.RowCount = 0 Then Exit Sub
            CambiarStatusCosteoRealizado
            
        Case "STATUSREVISADO"
            If DG_EstCli.RowCount = 0 Then Exit Sub
            CambiarStatusCosteoRevisado
        Case "PRECIOVTAPROM"
            If DG_EstCli.RowCount = 0 Then Exit Sub
            
            If DG_EstCli.Value(DG_EstCli.Columns("Flg_Precio_FOB_Promedio").Index) = "S" Then
                Me.chkPrecioVentaProm.Value = "1"
            Else
                Me.chkPrecioVentaProm.Value = "0"
            End If
            Me.fraPrecioVentaProm.Visible = True
        Case "ANALDTELA"
            REPORTEATE
        Case "IMPAC"
            Reportes
        Case "SALIR"
            Unload Me
    End Select
End Sub



Private Sub CambiodeEstado()
On Error GoTo errx
Dim sSql As String
Dim vResp As Variant

vResp = MsgBox("Desea Cambiar Estado", vbYesNo, "Mensaje")
If vResp = vbNo Then Exit Sub

sSql = "UP_CAMBIA_ESTADO_Estilos_Cliente '$','$','$'"
sSql = VBsprintf(sSql, DG_EstCli.Value(DG_EstCli.Columns("cod_CLIENTE").Index), DG_EstCli.Value(DG_EstCli.Columns("COD_TEMCLI").Index), DG_EstCli.Value(DG_EstCli.Columns("EST_CLIENTE").Index))

ExecuteCommandSQL cCONNECT, sSql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

cargarEstilosCotizacion

Exit Sub
errx:

    errores err.Number
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "SALIR"
         Unload Me
        End Select
End Sub

Private Sub Reporte()
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim Rs As ADODB.Recordset
Dim sEmpresa As String

    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set Rs = CargarRecordSetDesconectado("Gerencia_Muestra_Resumen_Prendas_Cliente_Temporada '" & DG_EstCli.Value(DG_EstCli.Columns("COD_CLIENTE").Index) & "','" & DG_EstCli.Value(DG_EstCli.Columns("COD_TEMCLI").Index) & "'", cCONNECT)
    
    If Not (Rs.BOF And Rs.EOF) Then
      Ruta = App.Path & "\RptResumenPrendasClientes.xlt"
      Set oo = CreateObject("excel.application")
      oo.Workbooks.Open Ruta
      oo.Visible = True
      oo.DisplayAlerts = False
      
      oo.Run "reporte", Rs, DG_EstCli.Value(DG_EstCli.Columns("nom_cliente").Index), DG_EstCli.Value(DG_EstCli.Columns("temporada").Index), sEmpresa
      Set oo = Nothing
    Else
      MsgBox "No hay Registros q imprimir", vbInformation, "AVISO"
    End If
Exit Sub
hand:
    ErrorHandler err, "GeneraReportes"
    Set oo = Nothing
End Sub


Private Sub Reporte1()

On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim Rs As ADODB.Recordset
Dim sEmpresa As String

    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    
    Set Rs = CargarRecordSetDesconectado("Gerencia_Muestra_Resumen_Prendas_Cliente_Temporada_Costos '" & DG_EstCli.Value(DG_EstCli.Columns("COD_CLIENTE").Index) & "','" & DG_EstCli.Value(DG_EstCli.Columns("COD_TEMCLI").Index) & "'", cCONNECT)
    
    If Not (Rs.BOF And Rs.EOF) Then
      Ruta = App.Path & "\RptResumenPrendasXClienteTemporada.XLT"
      Set oo = CreateObject("excel.application")
      oo.Workbooks.Open Ruta
      oo.Visible = True
      oo.DisplayAlerts = False
      
      oo.Run "reporte", Rs, DG_EstCli.Value(DG_EstCli.Columns("nom_cliente").Index), DG_EstCli.Value(DG_EstCli.Columns("temporada").Index), sEmpresa
      Set oo = Nothing
    Else
      MsgBox "No hay Registros q imprimir", vbInformation, "AVISO"
    End If
Exit Sub
hand:
    ErrorHandler err, "GeneraReportes"
    Set oo = Nothing
End Sub



Private Sub CambiarStatusCosteoRealizado()
On Error GoTo errx
Dim sSql As String
Dim vResp As Variant

If DG_EstCli.Value(DG_EstCli.Columns("status_costeo").Index) = "P" Then
    vResp = MsgBox("Desea Cambiar Estado de Costeo a REALIZADO ", vbYesNo, "Mensaje")
Else
    vResp = MsgBox("Desea Cambiar Estado de Costeo a PENDIENTE ", vbYesNo, "Mensaje")
End If

If vResp = vbNo Then Exit Sub

sSql = "DBO.UP_CAMBIA_ESTADO_COSTEO_REALIZADO '$','$','$'"
sSql = VBsprintf(sSql, DG_EstCli.Value(DG_EstCli.Columns("COD_CLIENTE").Index), DG_EstCli.Value(DG_EstCli.Columns("COD_TEMCLI").Index), DG_EstCli.Value(DG_EstCli.Columns("EST_CLIENTE").Index))

ExecuteCommandSQL cCONNECT, sSql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

cargarEstilosCotizacion

Exit Sub
errx:

    errores err.Number
End Sub


Private Sub CambiarStatusCosteoRevisado()
On Error GoTo errx
Dim sSql As String
Dim vResp As Variant

If DG_EstCli.Value(DG_EstCli.Columns("status_costeo").Index) = "C" Then
    vResp = MsgBox("Desea Cambiar Estado de Costeo a REVISADO ", vbYesNo, "Mensaje")
Else
    vResp = MsgBox("Desea Cambiar Estado de Costeo a REALIZADO ", vbYesNo, "Mensaje")
End If

If vResp = vbNo Then Exit Sub

sSql = "DBO.UP_CAMBIA_ESTADO_COSTEO_REVISADO '$','$','$'"
sSql = VBsprintf(sSql, DG_EstCli.Value(DG_EstCli.Columns("COD_CLIENTE").Index), DG_EstCli.Value(DG_EstCli.Columns("COD_TEMCLI").Index), DG_EstCli.Value(DG_EstCli.Columns("EST_CLIENTE").Index))

ExecuteCommandSQL cCONNECT, sSql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

cargarEstilosCotizacion

Exit Sub
errx:

    errores err.Number
End Sub


Sub REPORTEATE()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
Dim sEmpresa As String

    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)


    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptAnalisisdeTela.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", DG_EstCli.Value(DG_EstCli.Columns("COD_CLIENTE").Index), DG_EstCli.Value(DG_EstCli.Columns("NOM_CLIENTE").Index), DG_EstCli.Value(DG_EstCli.Columns("COD_TEMCLI").Index), DG_EstCli.Value(DG_EstCli.Columns("TEMPORADA").Index), cCONNECT, sEmpresa
    Set oo = Nothing
    Exit Sub
    
    
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"

End Sub


Sub Reportes()
On Error GoTo errReporte
Dim oo As Object
Dim sRuta_Logo As String
Dim Adors1 As New ADODB.Recordset
 
Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\RtpEstiloXClienteCotizados.XLT"
oo.Visible = True
oo.DisplayAlerts = False

Set Adors1 = DG_EstCli.ADORecordset

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)


oo.Visible = True
oo.DisplayAlerts = False
oo.Run "reporte", Adors1, rutaLogo, anio, mes

Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            CambiarPrecioVentaPromedio
        Case "CANCELAR"
            Me.fraPrecioVentaProm.Visible = False
    End Select
End Sub
