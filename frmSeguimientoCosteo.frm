VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmSeguimientoCosteo 
   Caption         =   "Seguimiento de Costeo"
   ClientHeight    =   8760
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11610
   LinkTopic       =   "Form1"
   ScaleHeight     =   8760
   ScaleWidth      =   11610
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frame1 
      Caption         =   "Resumen Estilos Cerrados - Rango Fechas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   3960
      TabIndex        =   21
      Top             =   4320
      Visible         =   0   'False
      Width           =   3915
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   375
         Left            =   1680
         TabIndex        =   24
         Top             =   375
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         Format          =   89194497
         CurrentDate     =   41586
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   720
         TabIndex        =   26
         Top             =   1275
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmSeguimientoCosteo.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker DTPicker2 
         Height          =   375
         Left            =   1680
         TabIndex        =   25
         Top             =   810
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         Format          =   89194497
         CurrentDate     =   41586
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Inicio"
         Height          =   195
         Left            =   705
         TabIndex        =   23
         Top             =   450
         Width           =   870
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Fin"
         Height          =   195
         Left            =   705
         TabIndex        =   22
         Top             =   870
         Width           =   705
      End
   End
   Begin VB.Frame FraBuscar 
      Caption         =   "Buscar por:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   30
      TabIndex        =   5
      Top             =   -15
      Width           =   11535
      Begin VB.Frame fraAlcance 
         Caption         =   "Periodo de Alcance"
         Height          =   735
         Left            =   3480
         TabIndex        =   16
         Top             =   840
         Width           =   5295
         Begin VB.TextBox txtMesAl 
            Height          =   285
            Left            =   2520
            MaxLength       =   2
            TabIndex        =   20
            Top             =   300
            Width           =   855
         End
         Begin VB.TextBox txtAnioAl 
            Height          =   285
            Left            =   720
            MaxLength       =   4
            TabIndex        =   18
            Top             =   300
            Width           =   855
         End
         Begin VB.Label Label3 
            Caption         =   "Mes :"
            Height          =   255
            Left            =   2040
            TabIndex        =   19
            Top             =   360
            Width           =   615
         End
         Begin VB.Label Label1 
            Caption         =   "Año :"
            Height          =   255
            Left            =   240
            TabIndex        =   17
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.OptionButton optComCot 
         Caption         =   "Estilos Completos y Cotizados"
         Height          =   195
         Left            =   60
         TabIndex        =   15
         Top             =   1440
         Width           =   2955
      End
      Begin VB.OptionButton optEsCom 
         Caption         =   "Estilos Completos"
         Height          =   195
         Left            =   60
         TabIndex        =   14
         Top             =   1099
         Width           =   1875
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   840
         TabIndex        =   13
         Top             =   735
         Width           =   615
      End
      Begin VB.OptionButton optAno 
         Caption         =   "Año"
         Height          =   195
         Left            =   60
         TabIndex        =   12
         Top             =   780
         Width           =   690
      End
      Begin VB.OptionButton optCliente 
         Caption         =   "Cliente"
         Height          =   195
         Left            =   45
         TabIndex        =   11
         Top             =   360
         Value           =   -1  'True
         Width           =   795
      End
      Begin VB.CommandButton cmdBusCliente 
         Caption         =   "..."
         Height          =   285
         Left            =   1440
         TabIndex        =   1
         Tag             =   "..."
         Top             =   300
         Width           =   300
      End
      Begin VB.TextBox txtNom_TemCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   5820
         TabIndex        =   7
         Top             =   300
         Width           =   2205
      End
      Begin VB.TextBox txtDes_Cliente 
         Height          =   285
         Left            =   1680
         TabIndex        =   6
         Top             =   300
         Width           =   2325
      End
      Begin VB.CommandButton cmdBusca_Temporada 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   285
         Left            =   5580
         TabIndex        =   3
         Top             =   300
         Width           =   300
      End
      Begin VB.TextBox txtCod_TemCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   5085
         MaxLength       =   3
         TabIndex        =   2
         Top             =   300
         Width           =   495
      End
      Begin VB.TextBox txtAbr_Cliente 
         Height          =   285
         Left            =   840
         TabIndex        =   0
         Top             =   300
         Width           =   615
      End
      Begin FunctionsButtons.FunctButt FBBuscar 
         Height          =   495
         Left            =   9120
         TabIndex        =   4
         Top             =   255
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Temporada"
         Height          =   195
         Left            =   4140
         TabIndex        =   8
         Top             =   345
         Width           =   810
      End
   End
   Begin GridEX20.GridEX DG_EstCli 
      Height          =   6000
      Left            =   30
      TabIndex        =   9
      Top             =   1920
      Width           =   11520
      _ExtentX        =   20320
      _ExtentY        =   10583
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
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
      Column(1)       =   "frmSeguimientoCosteo.frx":0099
      Column(2)       =   "frmSeguimientoCosteo.frx":0161
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmSeguimientoCosteo.frx":0205
      FormatStyle(2)  =   "frmSeguimientoCosteo.frx":033D
      FormatStyle(3)  =   "frmSeguimientoCosteo.frx":03ED
      FormatStyle(4)  =   "frmSeguimientoCosteo.frx":04A1
      FormatStyle(5)  =   "frmSeguimientoCosteo.frx":0579
      FormatStyle(6)  =   "frmSeguimientoCosteo.frx":0631
      FormatStyle(7)  =   "frmSeguimientoCosteo.frx":0711
      FormatStyle(8)  =   "frmSeguimientoCosteo.frx":07BD
      ImageCount      =   0
      PrinterProperties=   "frmSeguimientoCosteo.frx":086D
   End
   Begin FunctionsButtons.FunctButt FuncButt1 
      Height          =   675
      Left            =   1560
      TabIndex        =   10
      Top             =   8040
      Width           =   8460
      _ExtentX        =   14923
      _ExtentY        =   1191
      Custom          =   $"frmSeguimientoCosteo.frx":0A45
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   2080
      ControlHeigth   =   650
      ControlSeparator=   30
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   330
      Top             =   8280
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmSeguimientoCosteo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL  As String
Public CODIGO As String
Public DESCRIPCION As String
Dim vCod_Cliente  As String

Private Sub cmdBusCliente_Click()
    Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    Set oTipo.oparent = Me
    oTipo.sQuery = "SELECT Abr_Cliente as Código, nom_cliente as Descripción FROM TG_Cliente ORDER BY Abr_Cliente"
    oTipo.Cargar_Datos
    oTipo.Show 1
    If CODIGO <> "" Then
        txtAbr_Cliente.Text = CODIGO
        txtDes_Cliente.Text = DESCRIPCION
        txtCod_TemCli.Enabled = True
        txtNom_TemCli.Enabled = True
        cmdBusca_Temporada.Enabled = True
        txtCod_TemCli.SetFocus
        CODIGO = ""
    End If
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Private Sub FBBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    CARGA_ESTILOS
    
    If optEsCom.Value = True Then
    
    If txtAnioAl.Text = "" Then
    MsgBox "Ingrese El Año", vbExclamation, "Mensaje"
    txtAnioAl.SetFocus
    Exit Sub
    End If
    
    If txtMesAl.Text = "" Then
    MsgBox "Ingrese El Mes", vbExclamation, "Mensaje"
    txtMesAl.SetFocus
    Exit Sub
    End If
    
        cargarEstiloCotizacion
    End If
    
    If optComCot.Value = True Then
    
    If txtAnioAl.Text = "" Then
    MsgBox "Ingrese El Año", vbExclamation, "Mensaje"
    txtAnioAl.SetFocus
    Exit Sub
    End If
    
    If txtMesAl.Text = "" Then
    MsgBox "Ingrese El Mes", vbExclamation, "Mensaje"
    txtMesAl.SetFocus
    Exit Sub
    End If
    
        cargarEstiloCotizacion
    End If
    
End Sub


Sub cargarEstiloCotizacion()
Dim opcion1 As String
If optEsCom.Value = True Then
opcion1 = "1"
End If

If optComCot.Value = True Then
opcion1 = "2"
End If


Load FrmEmisionEstilos
            FrmEmisionEstilos.Anio = txtAnioAl.Text
            FrmEmisionEstilos.MES = txtMesAl.Text
            FrmEmisionEstilos.opcion = opcion1
            FrmEmisionEstilos.cargarEstilosCotizacion
            FrmEmisionEstilos.Show vbModal
            Set FrmEmisionEstilos = Nothing
End Sub
Private Sub Form_Load()
    txtAno = Year(Date)
    fraAlcance.Visible = False
End Sub

Private Sub FuncButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "VERESTILOS"
            If DG_EstCli.RowCount = 0 Then Exit Sub
            Load frmShowCostosporEstilo
            frmShowCostosporEstilo.txtAbr_Cliente = DG_EstCli.Value(DG_EstCli.Columns("Abr_Cliente").Index)
            frmShowCostosporEstilo.txtDes_Cliente = DG_EstCli.Value(DG_EstCli.Columns("Nom_Cliente").Index)
            
            frmShowCostosporEstilo.txtCod_TemCli = DG_EstCli.Value(DG_EstCli.Columns("cod_Temcli").Index)
            frmShowCostosporEstilo.txtNom_TemCli = DG_EstCli.Value(DG_EstCli.Columns("Nom_Temcli").Index)
            frmShowCostosporEstilo.sCod_Cliente = Trim(DG_EstCli.Value(DG_EstCli.Columns("cod_cliente").Index))
            frmShowCostosporEstilo.sCod_TemCli = Trim(DG_EstCli.Value(DG_EstCli.Columns("cod_Temcli").Index))
        
            frmShowCostosporEstilo.CARGA_ESTCLI
            frmShowCostosporEstilo.Show vbModal
            Set frmShowCostosporEstilo = Nothing
            
        Case "IMPRIMIR"
            Reporte
            
        Case "RESUMENEC"
            frame1.Visible = True
            DTPicker1.Value = Date
            DTPicker2.Value = Date
            DTPicker1.SetFocus
                        
        Case "SALIR"
            Unload Me
            
    End Select
End Sub

Sub IMPRIMIR_RESCUMENEC()
On Error GoTo ErrorImpresion
    Dim oo As Object
     
    Dim Adors1 As New ADODB.Recordset
    Dim rutaLogo As String
    rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
    
    strSQL = " EXEC Gerencia_Muestra_Resumen_Prendas_Cliente_Temporada_Cerradas '" & DTPicker1.Value & "','" & DTPicker2.Value & "'"
    
    Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    If Adors1.RecordCount > 0 Then
        Set oo = CreateObject("Excel.Application")
            oo.Workbooks.Open vRuta & "\RptResumenEstilosCerrados.XLT"
            oo.Visible = True
            oo.displayalerts = False
            oo.Run "Reporte", Adors1, rutaLogo, DTPicker1.Value, DTPicker2.Value
        Set oo = Nothing
    Else
        MsgBox "No hay datos para mostrar"
    End If
Exit Sub
ErrorImpresion:
       Screen.MousePointer = vbNormal
        Set oo = Nothing
        MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub


Sub Reporte()
Dim strSQL As String
'On Error GoTo Errox
 
Dim oo As Object
Dim Ruta As String
Dim vRutaLogo As Variant
        Dim sRutaLogo As String
        Dim sTitulo As String
    
        strSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
        sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
        sRutaLogo = CStr(IIf(IsNull(sRutaLogo), "", sRutaLogo))
        
Ruta = ""

 
Ruta = vRuta & "\RptResumenEstMargenCont.XLT"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.displayalerts = False

oo.Run "reporte", DG_EstCli.Value(DG_EstCli.Columns("cod_cliente").Index), DG_EstCli.Value(DG_EstCli.Columns("COD_TEMCLI").Index), DG_EstCli.Value(DG_EstCli.Columns("ABR_CLIENTE").Index), cCONNECT, sRutaLogo, DG_EstCli.Value(DG_EstCli.Columns("NOM_CLIENTE").Index), DG_EstCli.Value(DG_EstCli.Columns("nom_temcli").Index)
Set oo = Nothing
Exit Sub

'Errox:
  '  MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub cmdBusca_Temporada_Click()
     Call BUSCA_TEMPORADA
     FBBuscar.SetFocus
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
            
        Case "IMPRIMIR"
            Call IMPRIMIR_RESCUMENEC
                        
        Case "CANCELAR"
            frame1.Visible = False
            
    End Select

End Sub

Private Sub optComCot_Click()
  fraAlcance.Visible = True
  txtAnioAl.SetFocus
End Sub

Private Sub optEsCom_Click()
    fraAlcance.Visible = True
    txtAnioAl.SetFocus
End Sub

Private Sub txtAnioAl_GotFocus()
SelectionText txtAnioAl
End Sub

Private Sub txtAnioAl_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtMesAl.SetFocus
End If
End Sub

Private Sub txtCod_TemCli_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_TemCli.Text) = "" Then
            Call BUSCA_TEMPORADA
        Else
            strSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'"
            strSQL = "SELECT Nom_TemCli FROM TG_TemCli WHERE Cod_Cliente='" & DevuelveCampo(strSQL, cCONNECT) & "' AND Cod_TemCli='" & txtCod_TemCli.Text & "'"
            txtNom_TemCli.Text = DevuelveCampo(strSQL, cCONNECT)
            
            
            FBBuscar.SetFocus
        End If
    End If
End Sub



Private Function VALIDA_CLIENTETEMPORADA() As Boolean
    VALIDA_CLIENTETEMPORADA = True
    
    If txtAbr_Cliente.Text = "" Or txtCod_TemCli.Text = "" Then
        Call MsgBox("Sirvase seleccionar un cliente y una temporada", vbExclamation)
        VALIDA_CLIENTETEMPORADA = False
        Exit Function
    Else
    
        strSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'"
        strSQL = "SELECT Cod_TemCli FROM TG_TemCli WHERE Cod_Cliente='" & DevuelveCampo(strSQL, cCONNECT) & "' AND Cod_TemCli='" & txtCod_TemCli & "'"
        
        If DevuelveCampo(strSQL, cCONNECT) = "" Then
            Call MsgBox("Los datos ingresados no son validos. Sirvase verificar", vbExclamation)
            VALIDA_CLIENTETEMPORADA = False
            Exit Function
        End If
    End If
    

    
End Function

Private Sub BUSCA_TEMPORADA()
    Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    Set oTipo.oparent = Me
    strSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'"
    oTipo.sQuery = "SELECT  Cod_TemCli as Código, Nom_TemCli as Descripción FROM TG_TemCli WHERE Cod_Cliente='" & DevuelveCampo(strSQL, cCONNECT) & "'"
    oTipo.Cargar_Datos
    oTipo.Show 1
    If CODIGO <> "" Then
        txtCod_TemCli.Text = CODIGO
        txtNom_TemCli.Text = DESCRIPCION
    End If
    Set oTipo = Nothing
    Set Rs = Nothing
    
    FBBuscar.SetFocus
End Sub



Public Sub CARGA_ESTILOS()
On Error GoTo errx
Dim vBookmark  As Variant

    vCod_Cliente = DevuelveCampo("SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'", cCONNECT)
        
    
    vBookmark = DG_EstCli.Row
    
    strSQL = "EXEC DBO.tg_muestra_clientes_temporadas_segun_ano '" & txtAno.Text & "','" & vCod_Cliente & "','" & txtCod_TemCli.Text & "','" & IIf(optAno.Value, "2", "1") & "'"
    Set DG_EstCli.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Call formato_grid
        
    DG_EstCli.Row = vBookmark
    
    If optCliente.Value Then
        FuncButt1_ActionClick 0, 0, "VERESTILOS"
        Call formato_grid
    End If
    
Exit Sub

errx:
    errores err.Number
End Sub


Sub formato_grid()
    DG_EstCli.Columns("Estilos_Costeados").Width = 1500
    DG_EstCli.Columns("Estilos_Revisados").Width = 1500
    DG_EstCli.Columns("cod_cliente").Visible = False
    DG_EstCli.Columns("ABR_CLIENTE").Width = 500
    DG_EstCli.Columns("COD_TEMCLI").Width = 600
    DG_EstCli.Columns("nom_temcli").Width = 1400
    DG_EstCli.Columns("NOM_CLIENTE").Width = 2500
    DG_EstCli.Columns("Estilos").Width = 1000
    DG_EstCli.Columns("Fecha_Despacho_Minima").Width = 1000
    DG_EstCli.Columns("Fecha_Despacho_Maxima").Width = 1000
    '''''''''DG_EstCli.Columns("FLG_STATUS_LIQUIDACION").Width = 800
    
    
    'DG_EstCli.Columns("FEC_CAMBIO_ESTADO_TEMPORADA").Width = 1000
    
'ABR_CLIENTE COD_TEMCLI nom_temcli                     NOM_CLIENTE                    Estilos     Estilos_Costeados Estilos_Revisados Fecha_Despacho_Minima                                  Fecha_Despacho_Maxima                                  cod_cliente
End Sub

Private Sub optAno_Click()
    txtAno.SetFocus
      fraAlcance.Visible = False
End Sub

Private Sub optcliente_Click()
    txtAbr_Cliente.SetFocus
    fraAlcance.Visible = False
End Sub

Private Sub txtAbr_Cliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtAbr_Cliente.Text) = "" Then
            cmdBusCliente_Click
        Else
            strSQL = "SELECT Nom_Cliente FROM TG_CLIENTE WHERE Abr_Cliente LIKE '" & Trim(txtAbr_Cliente.Text) & "%'"
            txtDes_Cliente.Text = DevuelveCampo(strSQL, cCONNECT)
            txtCod_TemCli.Enabled = True
            txtNom_TemCli.Enabled = True
            cmdBusca_Temporada.Enabled = True
            txtCod_TemCli.SetFocus
            
            
            
        End If
    End If
End Sub


Private Sub txtMesAl_GotFocus()
SelectionText txtMesAl
End Sub

Private Sub txtMesAl_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
FBBuscar.SetFocus
End If
End Sub
