VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmDetPOxOP 
   Caption         =   "Detalle de P.O. x Orden"
   ClientHeight    =   6885
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13050
   LinkTopic       =   "Form1"
   ScaleHeight     =   6885
   ScaleWidth      =   13050
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraClienteTemporada 
      Height          =   915
      Left            =   1890
      TabIndex        =   20
      Top             =   150
      Visible         =   0   'False
      Width           =   9525
      Begin VB.TextBox txtAbr_Cliente 
         Height          =   285
         Left            =   585
         TabIndex        =   26
         Top             =   330
         Width           =   615
      End
      Begin VB.TextBox txtCod_TemCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   5430
         MaxLength       =   3
         TabIndex        =   25
         Top             =   345
         Width           =   495
      End
      Begin VB.CommandButton cmdBusca_Temporada 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   285
         Left            =   5910
         TabIndex        =   24
         Top             =   345
         Width           =   300
      End
      Begin VB.TextBox txtDes_Cliente 
         Height          =   285
         Left            =   1470
         TabIndex        =   23
         Top             =   345
         Width           =   2325
      End
      Begin VB.TextBox txtNom_TemCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   6150
         TabIndex        =   22
         Top             =   345
         Width           =   2205
      End
      Begin VB.CommandButton cmdBusCliente 
         Caption         =   "..."
         Height          =   285
         Left            =   1230
         TabIndex        =   21
         Tag             =   "..."
         Top             =   345
         Width           =   300
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
         Height          =   195
         Left            =   30
         TabIndex        =   28
         Top             =   390
         Width           =   480
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Temporada"
         Height          =   195
         Left            =   4470
         TabIndex        =   27
         Top             =   390
         Width           =   810
      End
   End
   Begin VB.Frame fraGrupo 
      Height          =   945
      Left            =   1890
      TabIndex        =   16
      Top             =   60
      Visible         =   0   'False
      Width           =   9450
      Begin VB.TextBox TxtDesGrupo 
         BackColor       =   &H80000004&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2220
         TabIndex        =   18
         Top             =   360
         Width           =   3765
      End
      Begin VB.TextBox TxtCodGrupo 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1020
         TabIndex        =   17
         Top             =   360
         Width           =   1215
      End
      Begin VB.Label Label20 
         Caption         =   "Grupo :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   210
         Left            =   255
         TabIndex        =   19
         Top             =   405
         Width           =   615
      End
   End
   Begin VB.OptionButton optClienteTemporada 
      Caption         =   "Cliente Temporada"
      Height          =   225
      Left            =   90
      TabIndex        =   15
      Top             =   750
      Width           =   1725
   End
   Begin VB.OptionButton optGrupoTextil 
      Caption         =   "Grupo Textil"
      Height          =   225
      Left            =   90
      TabIndex        =   14
      Top             =   465
      Width           =   1155
   End
   Begin VB.OptionButton optOP 
      Caption         =   "OP"
      Height          =   225
      Left            =   90
      TabIndex        =   13
      Top             =   180
      Value           =   -1  'True
      Width           =   1155
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5160
      TabIndex        =   11
      Top             =   6360
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmDetPOxOP.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame fraOP 
      Height          =   960
      Left            =   1890
      TabIndex        =   4
      Top             =   60
      Width           =   9465
      Begin VB.TextBox txtCod_OrdPro 
         Height          =   300
         Left            =   4200
         TabIndex        =   2
         Top             =   210
         Width           =   1020
      End
      Begin VB.TextBox txtCod_Fabrica 
         Height          =   300
         Left            =   1005
         TabIndex        =   0
         Top             =   210
         Width           =   600
      End
      Begin VB.TextBox txtNom_Fabrica 
         Height          =   300
         Left            =   1635
         TabIndex        =   1
         Top             =   210
         Width           =   1470
      End
      Begin VB.Label Label3 
         Caption         =   "Version"
         Height          =   210
         Left            =   3315
         TabIndex        =   10
         Top             =   600
         Width           =   795
      End
      Begin VB.Label lblCod_OrdPro 
         Caption         =   "O/P"
         Height          =   210
         Left            =   3315
         TabIndex        =   9
         Top             =   270
         Width           =   795
      End
      Begin VB.Label lblDes_EstPro 
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   5280
         TabIndex        =   8
         Top             =   210
         Width           =   4095
      End
      Begin VB.Label lblCod_Version 
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   4200
         TabIndex        =   7
         Top             =   540
         Width           =   1035
      End
      Begin VB.Label lblDes_Version 
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   5280
         TabIndex        =   6
         Top             =   540
         Width           =   4095
      End
      Begin VB.Label Label5 
         Caption         =   "Fabrica"
         Height          =   210
         Left            =   210
         TabIndex        =   5
         Top             =   225
         Width           =   675
      End
   End
   Begin GridEX20.GridEX gexRes 
      Height          =   5100
      Left            =   75
      TabIndex        =   3
      Top             =   1155
      Width           =   12900
      _ExtentX        =   22754
      _ExtentY        =   8996
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmDetPOxOP.frx":0090
      FormatStyle(2)  =   "frmDetPOxOP.frx":01C8
      FormatStyle(3)  =   "frmDetPOxOP.frx":0278
      FormatStyle(4)  =   "frmDetPOxOP.frx":032C
      FormatStyle(5)  =   "frmDetPOxOP.frx":0404
      FormatStyle(6)  =   "frmDetPOxOP.frx":04BC
      FormatStyle(7)  =   "frmDetPOxOP.frx":059C
      ImageCount      =   0
      PrinterProperties=   "frmDetPOxOP.frx":05BC
   End
   Begin FunctionsButtons.FunctButt fnbBuscar 
      Height          =   495
      Left            =   11700
      TabIndex        =   12
      Top             =   420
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
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   825
      Top             =   6360
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmDetPOxOP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public CODIGO As String, DESCRIPCION As String, TipoAdd As String
Dim strSQL As String, sErr As String, sTit As String, rstAux As ADODB.Recordset, _
    iCol As Integer



Private Sub optClienteTemporada_Click()
If optClienteTemporada.Value Then
    fraOP.Visible = False
    fraGrupo.Visible = False
    fraClienteTemporada.Visible = True
End If
End Sub

Private Sub optGrupoTextil_Click()
If optGrupoTextil.Value Then
    fraOP.Visible = False
    fraGrupo.Visible = True
    fraClienteTemporada.Visible = False
End If

End Sub

Private Sub optOP_Click()
If optOP.Value Then
    fraOP.Visible = True
    fraGrupo.Visible = False
    fraClienteTemporada.Visible = False
End If
End Sub

Private Sub TxtCodGrupo_Change()
    If Trim(CODIGO) <> "" Or Trim(TxtCodGrupo.Text) = "" Then
        Exit Sub
    End If
        Load frmBuscaGrupo
        Set frmBuscaGrupo.oParent = Me
        frmBuscaGrupo.varTipo = "1"
        frmBuscaGrupo.txtCod_GrupoTex = Me.TxtCodGrupo
        frmBuscaGrupo.CARGA_GRID
        frmBuscaGrupo.Show 1
        
        Set frmBuscaGrupo = Nothing
        
        TxtCodGrupo = CODIGO
        TxtDesGrupo = DESCRIPCION
        CODIGO = ""
        DESCRIPCION = ""
End Sub


Private Sub fnbBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo ErrBusq
Dim jsFmtAux As JSFmtCondition
    
    sTit = "Mostrar Detalle de PO x Orden"
    Dim vCod_Cliente As String
    vCod_Cliente = DevuelveCampo("SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'", cCONNECT)
    Dim sOpcion  As String
    If optOP.Value Then
        sOpcion = "1"
    ElseIf optGrupoTextil.Value Then
        sOpcion = "2"
    Else
        sOpcion = "3"
    End If
    
    Screen.MousePointer = 11
    strSQL = "EXEC ES_MUESTRA_DETALLE_PO_POR_OP '" & TxtCod_Fabrica & "', '" & _
             TxtCod_OrdPro & "','S','" & sOpcion & "','" & TxtCodGrupo.Text & "','" & vCod_Cliente & "','" & Txtcod_TemCli.Text & "'"
    Set gexRes.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Set jsFmtAux = gexRes.FmtConditions.Add(gexRes.Columns("Tipo").Index, jgexEqual, "2")
    jsFmtAux.FormatStyle.BackColor = &H40C0&
    jsFmtAux.FormatStyle.ForeColor = vbWhite
    jsFmtAux.FormatStyle.FontBold = True
    
    Set jsFmtAux = gexRes.FmtConditions.Add(gexRes.Columns("SubTipo").Index, jgexEqual, "2")
    jsFmtAux.FormatStyle.BackColor = &HC0E0FF
    'jsFmtAux.FormatStyle.FontBold = True
    
    gexRes.Columns("Tipo").Width = 105
    gexRes.Columns("cod_purord").Width = 1725
    gexRes.Columns("SUBTIPO").Width = 90
    gexRes.Columns("cod_estcli").Width = 1500
    gexRes.Columns("Fecha_Despacho").Width = 1500
    gexRes.Columns("cod_colcli").Width = 1230
    gexRes.Columns("Nom_Colcli").Width = 1500
    
    gexRes.Columns("Tipo").Visible = False
    gexRes.Columns("cod_purord").Caption = "P.O."
    gexRes.Columns("SUBTIPO").Visible = False
    gexRes.Columns("cod_estcli").Caption = "Est.Cliente"
    gexRes.Columns("Fecha_Despacho").Caption = "F.Despacho"
    gexRes.Columns("cod_colcli").Caption = "Cod.Color"
    gexRes.Columns("Nom_Colcli").Caption = "Color Cli."
    
    For iCol = 8 To gexRes.Columns.Count
        gexRes.Columns(iCol).Width = 800
    Next iCol
    
    Screen.MousePointer = 0
Exit Sub
ErrBusq:
    sErr = err.Description
    Screen.MousePointer = 0
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

Private Sub Form_Load()
On Error GoTo ErrLd
    
    sTit = "Carga"
    
    strSQL = "SELECT Titulo_Abr_Orden FROM TG_CONTROL"
    LblCod_OrdPro = DevuelveCampo(strSQL, cCONNECT)
Exit Sub
ErrLd:
    sErr = err.Description
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "SALIR"
        Unload Me
    End Select
End Sub

Private Sub txtCod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaFabrica 1
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtCod_OrdPro_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    lblDes_EstPro.Tag = ""
    lblDes_EstPro = ""
    lblCod_Version = ""
    lblDes_Version = ""
    
    TxtCod_OrdPro = Format(TxtCod_OrdPro, "00000")
    
    strSQL = "SELECT a.Cod_Fabrica, a.Cod_OrdPro, a.Cod_EstPro, " & _
             "b.Des_EstPro, a.Cod_Version , c.Des_Version " & _
             "FROM   ES_ORDPRO a, ES_ESTPRO b, ES_ESTPROVER c " & _
             "WHERE  a.Cod_Fabrica = '" & TxtCod_Fabrica & "' " & _
             "AND    a.Cod_OrdPro = '" & TxtCod_OrdPro & "' " & _
             "AND    a.Cod_EstPro = b.Cod_EstPro " & _
             "AND    a.Cod_EstPro = c.Cod_EstPro " & _
             "AND    a.Cod_Version = c.Cod_Version "
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then
        lblDes_EstPro.Tag = !Cod_EstPro
        lblDes_EstPro = !Des_EstPro
        lblCod_Version = !Cod_Version
        lblDes_Version = !Des_Version
    End If
    .Close
    End With
    Set rstAux = Nothing
    KeyAscii = 0
    SendKeys "{TAB}"
End If
End Sub


Public Sub BuscaFabrica(Opcion As Integer)
On Error GoTo Fin
Dim iCol As Long
    
'    Flg_ClientePropio = False
'    txtCod_FamGrupo.TabIndex = 19
'    txtDes_FamGrupo.TabIndex = 20
'    txtCod_Tela_tejeduria.TabIndex = 21
'    txtCod_Tela_tejeduria.Enabled = False
    
    TxtCod_Fabrica = Trim(TxtCod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    strSQL = "SELECT Cod_Fabrica, Nom_Fabrica FROM TG_FABRICA WHERE "
    
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & TxtCod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Nom_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    strSQL = strSQL & " ORDER BY Cod_Fabrica"
    
    TxtCod_Fabrica = ""
    TxtNom_Fabrica = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Selccionar Version"
        CODIGO = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Cod_Fabrica").Caption = "Version"
        .DGridLista.Columns("Cod_Fabrica").Width = 700
        .DGridLista.Columns("Nom_Fabrica").Caption = "Nombre"
        .DGridLista.Columns("Nom_Fabrica").Width = 5000
        For iCol = 3 To .DGridLista.Columns.Count
            .DGridLista.Columns(iCol).Visible = False
        Next iCol
        
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If CODIGO <> "" And rstAux.RecordCount > 0 Then
            TxtCod_Fabrica = Trim(rstAux!Cod_Fabrica)
            TxtNom_Fabrica = Trim(rstAux!Nom_Fabrica)
            If Opcion = 1 Then SendKeys "{TAB}"
        End If
    End With
    CODIGO = "": DESCRIPCION = ""
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Busca Fabrica (" & Opcion & ")"
End Sub

Private Sub txtNom_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaFabrica 2
        SendKeys "{TAB}"
    End If
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
    
    If gexRes.RowCount = 0 Then Exit Sub
    
    strSQL = "select ruta_logo from seguridad..seg_empresas where cod_Empresa='" & vemp1 & "'"
    
    Screen.MousePointer = 11
    
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\DetallePOxOP.xlt"
    oo.Visible = True
    
    Dim vCod_Cliente As String
    vCod_Cliente = DevuelveCampo("SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'", cCONNECT)
    Dim sOpcion  As String
    If optOP.Value Then
        sOpcion = "1"
    ElseIf optGrupoTextil.Value Then
        sOpcion = "2"
    Else
        sOpcion = "3"
    End If
    
    
    oo.Run "REPORTE", TxtCod_Fabrica & " " & TxtNom_Fabrica, TxtCod_OrdPro, _
           lblDes_EstPro, sOpcion, TxtCodGrupo.Text, vCod_Cliente, Txtcod_TemCli.Text, CStr(DevuelveCampo(strSQL, cCONNECT)), cCONNECT
    
    Screen.MousePointer = vbNormal
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
ErrorImpresion:
    Screen.MousePointer = 0
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub


Private Sub txtAbr_Cliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtAbr_Cliente.Text) = "" Then
            cmdBusCliente_Click
        Else
            strSQL = "SELECT Nom_Cliente FROM TG_CLIENTE WHERE Abr_Cliente LIKE '" & Trim(txtAbr_Cliente.Text) & "%'"
            txtDes_Cliente.Text = DevuelveCampo(strSQL, cCONNECT)
            Txtcod_TemCli.Enabled = True
            txtNom_TemCli.Enabled = True
            cmdBusca_Temporada.Enabled = True
            Txtcod_TemCli.SetFocus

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
    If CODIGO <> "" Then
        txtAbr_Cliente.Text = CODIGO
        txtDes_Cliente.Text = DESCRIPCION
        Txtcod_TemCli.Enabled = True
        txtNom_TemCli.Enabled = True
        cmdBusca_Temporada.Enabled = True
        Txtcod_TemCli.SetFocus
        CODIGO = ""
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
            Txtcod_TemCli.Enabled = True
            txtNom_TemCli.Enabled = True
            cmdBusca_Temporada.Enabled = True
            Txtcod_TemCli.SetFocus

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
        If Trim(Txtcod_TemCli.Text) = "" Then
            Call BUSCA_TEMPORADA
        Else
            strSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'"
            strSQL = "SELECT Nom_TemCli FROM TG_TemCli WHERE Cod_Cliente='" & DevuelveCampo(strSQL, cCONNECT) & "' AND Cod_TemCli='" & Txtcod_TemCli.Text & "'"
            txtNom_TemCli.Text = DevuelveCampo(strSQL, cCONNECT)

'            HabilitaMant Me.FBEstCli, ""
'            HabilitaMant Me.FBEstPro, ""

        End If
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
    If CODIGO <> "" Then
        Txtcod_TemCli.Text = CODIGO
        txtNom_TemCli.Text = DESCRIPCION
    End If
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub
