VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmShowCostosporEstilo 
   Caption         =   "Costos por Estilo Cliente"
   ClientHeight    =   5985
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11940
   LinkTopic       =   "Form1"
   ScaleHeight     =   5985
   ScaleWidth      =   11940
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraPrecioVentaProm 
      Caption         =   "Seleccionar"
      Height          =   1665
      Left            =   3900
      TabIndex        =   12
      Top             =   3045
      Visible         =   0   'False
      Width           =   4140
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   795
         TabIndex        =   14
         Top             =   870
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmShowCostosporEstilo.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.CheckBox chkPrecioVentaProm 
         Caption         =   "Mostrar Precio de Venta Promedio"
         Height          =   240
         Left            =   405
         TabIndex        =   13
         Top             =   495
         Width           =   2790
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
      Height          =   855
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   11895
      Begin VB.TextBox txtAbr_Cliente 
         Height          =   285
         Left            =   840
         TabIndex        =   0
         Top             =   300
         Width           =   615
      End
      Begin VB.TextBox txtCod_TemCli 
         Height          =   285
         Left            =   5085
         MaxLength       =   3
         TabIndex        =   2
         Top             =   300
         Width           =   495
      End
      Begin VB.CommandButton cmdBusca_Temporada 
         Caption         =   "..."
         Height          =   285
         Left            =   5580
         TabIndex        =   3
         Top             =   300
         Width           =   300
      End
      Begin VB.TextBox txtDes_Cliente 
         Height          =   285
         Left            =   1680
         TabIndex        =   7
         Top             =   300
         Width           =   2325
      End
      Begin VB.TextBox txtNom_TemCli 
         Height          =   285
         Left            =   5820
         TabIndex        =   6
         Top             =   300
         Width           =   2205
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
      Begin FunctionsButtons.FunctButt FBBuscar 
         Height          =   495
         Left            =   8625
         TabIndex        =   4
         Top             =   240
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   345
         Width           =   480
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
      Height          =   4050
      Left            =   0
      TabIndex        =   10
      Top             =   900
      Width           =   11880
      _ExtentX        =   20955
      _ExtentY        =   7144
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
      Column(1)       =   "frmShowCostosporEstilo.frx":0097
      Column(2)       =   "frmShowCostosporEstilo.frx":015F
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowCostosporEstilo.frx":0203
      FormatStyle(2)  =   "frmShowCostosporEstilo.frx":033B
      FormatStyle(3)  =   "frmShowCostosporEstilo.frx":03EB
      FormatStyle(4)  =   "frmShowCostosporEstilo.frx":049F
      FormatStyle(5)  =   "frmShowCostosporEstilo.frx":0577
      FormatStyle(6)  =   "frmShowCostosporEstilo.frx":062F
      FormatStyle(7)  =   "frmShowCostosporEstilo.frx":070F
      FormatStyle(8)  =   "frmShowCostosporEstilo.frx":07BB
      ImageCount      =   0
      PrinterProperties=   "frmShowCostosporEstilo.frx":086B
   End
   Begin FunctionsButtons.FunctButt FuncButt1 
      Height          =   735
      Left            =   360
      TabIndex        =   11
      Top             =   5160
      Width           =   11175
      _ExtentX        =   19606
      _ExtentY        =   1191
      Custom          =   $"frmShowCostosporEstilo.frx":0A43
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1080
      ControlHeigth   =   650
      ControlSeparator=   30
   End
End
Attribute VB_Name = "frmShowCostosporEstilo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL  As String
Public CODIGO As String
Public DESCRIPCION As String
Dim vCod_Cliente  As String
Public sCod_Cliente As String
Public sCod_TemCli As String


Private Sub cmdBusCliente_Click()
    Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    Set oTipo.oParent = Me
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
    CARGA_ESTCLI
End Sub

Private Sub Form_Load()
    FuncButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
End Sub

Private Sub FuncButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "CAMBIOESTADO"
            CambiodeEstado
        Case "IMPRIMIR"
            If DG_EstCli.RowCount = 0 Then Exit Sub
            Load frmCotizacionesAlternativas
            Set frmCotizacionesAlternativas.oParent = Me
            frmCotizacionesAlternativas.sCod_Cliente = vCod_Cliente
            frmCotizacionesAlternativas.sCod_TemCli = txtCod_TemCli.Text
            frmCotizacionesAlternativas.sCod_EstCli = DG_EstCli.Value(DG_EstCli.Columns("COD_ESTCLI").Index)
            
            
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
            
            If DG_EstCli.Value(DG_EstCli.Columns("FLG_PRECIO_FOB_PROMEDIO").Index) = "S" Then
                Me.chkPrecioVentaProm.Value = "1"
            Else
                Me.chkPrecioVentaProm.Value = "0"
            End If
            Me.fraPrecioVentaProm.Visible = True
        Case "ANALDTELA"
            REPORTEATE
            
        Case "LIQPRENDAS"
            If DG_EstCli.RowCount = 0 Then Exit Sub
            Liquidación_Prendas
        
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
    Set Rs = CargarRecordSetDesconectado("Gerencia_Muestra_Resumen_Prendas_Cliente_Temporada '" & vCod_Cliente & "','" & txtCod_TemCli.Text & "'", cCONNECT)
    
    If Not (Rs.BOF And Rs.EOF) Then
      Ruta = App.Path & "\RptResumenPrendasClientes.xlt"
      Set oo = CreateObject("excel.application")
      oo.Workbooks.Open Ruta
      oo.Visible = True
      oo.displayalerts = False
      
      oo.Run "reporte", Rs, txtDes_Cliente, txtNom_TemCli, sEmpresa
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
    
    Set Rs = CargarRecordSetDesconectado("Gerencia_Muestra_Resumen_Prendas_Cliente_Temporada_Costos '" & vCod_Cliente & "','" & txtCod_TemCli.Text & "'", cCONNECT)
    
    If Not (Rs.BOF And Rs.EOF) Then
      Ruta = App.Path & "\RptResumenPrendasXClienteTemporada.XLT"
      Set oo = CreateObject("excel.application")
      oo.Workbooks.Open Ruta
      oo.Visible = True
      oo.displayalerts = False
      
      oo.Run "reporte", Rs, txtDes_Cliente, txtNom_TemCli, sEmpresa
      Set oo = Nothing
    Else
      MsgBox "No hay Registros q imprimir", vbInformation, "AVISO"
    End If
Exit Sub
hand:
    ErrorHandler err, "GeneraReportes"
    Set oo = Nothing
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            CambiarPrecioVentaPromedio
        Case "CANCELAR"
            Me.fraPrecioVentaProm.Visible = False
    End Select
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


Private Sub cmdBusca_Temporada_Click()
     Call BUSCA_TEMPORADA
     FBBuscar.SetFocus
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
    Set oTipo.oParent = Me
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



Public Sub CARGA_ESTCLI()
On Error GoTo errx
Dim vBookmark  As Variant

    vCod_Cliente = DevuelveCampo("SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'", cCONNECT)
    
    vBookmark = DG_EstCli.Row
    
    strSQL = "EXEC DBO.TG_Muestra_Estilos_Cliente '" & vCod_Cliente & "','" & txtCod_TemCli.Text & "'"
    Set DG_EstCli.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Call formato_grid
        
    DG_EstCli.Row = vBookmark
Exit Sub

errx:
    errores err.Number
End Sub


Sub formato_grid()
DG_EstCli.Columns("COD_ESTCLI").Width = 2000
DG_EstCli.Columns("DES_ESTCLI").Width = 3500
DG_EstCli.Columns("Prendas_Solicitadas").Width = 1000
DG_EstCli.Columns("Prendas_Despachadas").Width = 1000

DG_EstCli.Columns("Flg_Status_Temporada").Width = 700
DG_EstCli.Columns("FEC_CAMBIO_ESTADO_TEMPORADA").Width = 1000

DG_EstCli.Columns("COD_ESTCLI").Caption = "Código"
DG_EstCli.Columns("DES_ESTCLI").Caption = "Descripción"

DG_EstCli.Columns("Flg_Status_Temporada").Caption = "Estado"
DG_EstCli.Columns("FEC_CAMBIO_ESTADO_TEMPORADA").Caption = "Fecha Ult.Cambio Estado"
DG_EstCli.Columns("Prendas_Solicitadas").Caption = "Prendas Solicitadas"
DG_EstCli.Columns("Prendas_Despachadas").Caption = "Prendas Despachadas"

DG_EstCli.Columns("Flg_Status_Costeo").Width = 700

End Sub


Private Sub CambiodeEstado()
On Error GoTo errx
Dim sSQL As String
Dim vResp As Variant

vResp = MsgBox("Desea Cambiar Estado", vbYesNo, "Mensaje")
If vResp = vbNo Then Exit Sub

sSQL = "UP_CAMBIA_ESTADO_Estilos_Cliente '$','$','$'"
sSQL = VBsprintf(sSQL, vCod_Cliente, txtCod_TemCli, DG_EstCli.Value(DG_EstCli.Columns("cod_estcli").Index))

ExecuteCommandSQL cCONNECT, sSQL
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

CARGA_ESTCLI

Exit Sub
errx:

    errores err.Number
End Sub




Private Sub CambiarStatusCosteoRealizado()
On Error GoTo errx
Dim sSQL As String
Dim vResp As Variant

If DG_EstCli.Value(DG_EstCli.Columns("flg_status_costeo").Index) = "P" Then
    vResp = MsgBox("Desea Cambiar Estado de Costeo a REALIZADO ", vbYesNo, "Mensaje")
Else
    vResp = MsgBox("Desea Cambiar Estado de Costeo a PENDIENTE ", vbYesNo, "Mensaje")
End If

If vResp = vbNo Then Exit Sub

sSQL = "DBO.UP_CAMBIA_ESTADO_COSTEO_REALIZADO '$','$','$'"
sSQL = VBsprintf(sSQL, vCod_Cliente, txtCod_TemCli, DG_EstCli.Value(DG_EstCli.Columns("cod_estcli").Index))

ExecuteCommandSQL cCONNECT, sSQL
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

CARGA_ESTCLI

Exit Sub
errx:

    errores err.Number
End Sub


Private Sub CambiarStatusCosteoRevisado()
On Error GoTo errx
Dim sSQL As String
Dim vResp As Variant

If DG_EstCli.Value(DG_EstCli.Columns("flg_status_costeo").Index) = "C" Then
    vResp = MsgBox("Desea Cambiar Estado de Costeo a REVISADO ", vbYesNo, "Mensaje")
Else
    vResp = MsgBox("Desea Cambiar Estado de Costeo a REALIZADO ", vbYesNo, "Mensaje")
End If

If vResp = vbNo Then Exit Sub

sSQL = "DBO.UP_CAMBIA_ESTADO_COSTEO_REVISADO '$','$','$'"
sSQL = VBsprintf(sSQL, vCod_Cliente, txtCod_TemCli, DG_EstCli.Value(DG_EstCli.Columns("cod_estcli").Index))

ExecuteCommandSQL cCONNECT, sSQL
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

CARGA_ESTCLI

Exit Sub
errx:

    errores err.Number
End Sub


Private Sub CambiarPrecioVentaPromedio()
On Error GoTo errx
Dim sSQL As String
Dim vResp As Variant

vResp = MsgBox("Confirma Cambio", vbYesNo, "Mensaje")
If vResp = vbNo Then
    Me.fraPrecioVentaProm.Visible = False
    Exit Sub
End If

sSQL = "COSTOS_CAMBIA_MOSTRAR_PRECIO_FOB_PROMEDIO '$','$','$'"
sSQL = VBsprintf(sSQL, vCod_Cliente, txtCod_TemCli, DG_EstCli.Value(DG_EstCli.Columns("COD_ESTCLI").Index))

ExecuteCommandSQL cCONNECT, sSQL
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Me.fraPrecioVentaProm.Visible = False

CARGA_ESTCLI

Exit Sub
errx:
    errores err.Number
    
End Sub

Sub REPORTEATE()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
Dim sEmpresa As String

    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

    vCod_Cliente = DevuelveCampo("SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'", cCONNECT)

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptAnalisisdeTela.xlt"
    oo.Visible = True
    oo.displayalerts = False
    oo.Run "REPORTE", vCod_Cliente, txtDes_Cliente, Me.txtCod_TemCli, Me.txtNom_TemCli, cCONNECT, sEmpresa
    Set oo = Nothing
    Exit Sub
    
    
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"

End Sub

Private Sub Liquidación_Prendas()
On Error GoTo eRRActualizar
Dim strSQL As String
Dim Mensaje As String
    If Trim(DG_EstCli.Value(DG_EstCli.Columns("FLG_STATUS_LIQUIDACION").Index)) = "P" Then
        Mensaje = "Confirma Liquidación de Prendas?"
    Else
        Mensaje = "Confirma Reversión de Liquidación de Prendas?"
    End If

If MsgBox("" & Mensaje & "", vbYesNo, "Mensaje") = vbYes Then
    strSQL = "TG_MAN_STATUS_LIQUIDACION_PRENDAS '" & sCod_Cliente & "','" & sCod_TemCli & "','" & Trim(DG_EstCli.Value(DG_EstCli.Columns("COD_ESTCLI").Index)) & "','" & vusu & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    MsgBox "Se Actualizó su Estado Correctamante"
End If

CARGA_ESTCLI


Exit Sub
eRRActualizar:
    ErrorHandler err, "Liquidación de Prendas"
End Sub

