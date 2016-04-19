VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmFacturasServConfXClienteTemp 
   Caption         =   "Facturas Servicios Confeccion por Cliente/Temporada"
   ClientHeight    =   1560
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8730
   LinkTopic       =   "Form1"
   ScaleHeight     =   1560
   ScaleWidth      =   8730
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraClienteTemporada 
      Height          =   915
      Left            =   90
      TabIndex        =   0
      Top             =   0
      Width           =   8565
      Begin VB.CommandButton cmdBusCliente 
         Caption         =   "..."
         Height          =   285
         Left            =   1230
         TabIndex        =   6
         Tag             =   "..."
         Top             =   345
         Width           =   300
      End
      Begin VB.TextBox txtNom_TemCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   6150
         TabIndex        =   5
         Top             =   345
         Width           =   2205
      End
      Begin VB.TextBox txtDes_Cliente 
         Height          =   285
         Left            =   1470
         TabIndex        =   4
         Top             =   345
         Width           =   2325
      End
      Begin VB.CommandButton cmdBusca_Temporada 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   285
         Left            =   5910
         TabIndex        =   3
         Top             =   345
         Width           =   300
      End
      Begin VB.TextBox txtCod_TemCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   5430
         MaxLength       =   3
         TabIndex        =   2
         Top             =   345
         Width           =   495
      End
      Begin VB.TextBox txtAbr_Cliente 
         Height          =   285
         Left            =   585
         TabIndex        =   1
         Top             =   330
         Width           =   615
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Temporada"
         Height          =   195
         Left            =   4470
         TabIndex        =   8
         Top             =   390
         Width           =   810
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
         Height          =   195
         Left            =   30
         TabIndex        =   7
         Top             =   390
         Width           =   480
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3135
      TabIndex        =   9
      Top             =   960
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmFacturasServConfXClienteTemp.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   960
      Top             =   1200
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmFacturasServConfXClienteTemp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sOpcion As String
Public Codigo As String
Public Descripcion As String
Public snumcorre As String
Private strSQL As String


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Reporte()
    Dim oRs As New Recordset
    Dim scliente As String
    Dim sTitulo As String
    
    On Error GoTo SALTO_ERROR
    
    
    scliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente='" & txtAbr_Cliente.Text & "'", cCONNECT)

    sTitulo = "Cliente :" & txtDes_Cliente.Text & " Temporada : " & txtNom_TemCli.Text
    

    strSQL = "EXEC cf_muestra_facturas_proveedores_servicios_confeccion_lote '" & scliente & "','" & txtCod_TemCli.Text & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos bajo los" & vbNewLine & "criterios indicados......", vbExclamation
        Exit Sub
    End If
    Dim oo As Object
    Dim sRutaLogo As String

    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptFacturasServConfec.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    
    Exit Sub
SALTO_ERROR:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
    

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

'            HabilitaMant Me.FBEstCli, ""
'            HabilitaMant Me.FBEstPro, ""

        End If
    End If
End Sub

Private Sub cmdBusCliente_Click()
    Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "SELECT Abr_Cliente as Código, nom_cliente as Descripción FROM TG_Cliente ORDER BY Abr_Cliente"
    oTipo.Cargar_Datos
    oTipo.Show 1
    If Codigo <> "" Then
        txtAbr_Cliente.Text = Codigo
        txtDes_Cliente.Text = Descripcion
        txtCod_TemCli.Enabled = True
        txtNom_TemCli.Enabled = True
        cmdBusca_Temporada.Enabled = True
        txtCod_TemCli.SetFocus
        Codigo = ""
    End If
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Private Sub TxtDes_Cliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Len(txtDes_Cliente) > 4 Then
            strSQL = "SELECT Abr_Cliente FROM TG_CLIENTE WHERE Nom_Cliente LIKE '" & Trim(txtDes_Cliente.Text) & "%'"
            txtAbr_Cliente.Text = DevuelveCampo(strSQL, cCONNECT)
            strSQL = "SELECT Nom_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'"
            txtDes_Cliente.Text = DevuelveCampo(strSQL, cCONNECT)
            txtCod_TemCli.Enabled = True
            txtNom_TemCli.Enabled = True
            cmdBusca_Temporada.Enabled = True
            txtCod_TemCli.SetFocus

'            HabilitaMant Me.FBEstCli, ""
'            HabilitaMant Me.FBEstPro, ""

        Else
            MsgBox ("El Texto Ingresado debe contar con un mínimo de 5 caracteres")
            txtDes_Cliente.SetFocus
        End If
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

'            HabilitaMant Me.FBEstCli, ""
'            HabilitaMant Me.FBEstPro, ""

        End If
        FunctButt1.SetFocus
    End If
End Sub
Private Sub cmdBusca_Temporada_Click()
    Call BUSCA_TEMPORADA

End Sub

Private Sub BUSCA_TEMPORADA()
    Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    Set oTipo.oParent = Me

    strSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'"
    oTipo.sQuery = "SELECT  Cod_TemCli as Código, Nom_TemCli as Descripción FROM TG_TemCli WHERE Cod_Cliente='" & DevuelveCampo(strSQL, cCONNECT) & "'"

    oTipo.Cargar_Datos
    oTipo.Show 1
    If Codigo <> "" Then
        txtCod_TemCli.Text = Codigo
        txtNom_TemCli.Text = Descripcion
    End If
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

