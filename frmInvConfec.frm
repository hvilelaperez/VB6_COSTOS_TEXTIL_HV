VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmInvConfec 
   Caption         =   "Inventario en Proceso de Confeccion"
   ClientHeight    =   7245
   ClientLeft      =   240
   ClientTop       =   2385
   ClientWidth     =   14205
   LinkTopic       =   "Form1"
   ScaleHeight     =   7245
   ScaleWidth      =   14205
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraOP 
      Caption         =   "Ingrese OP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   5520
      TabIndex        =   20
      Top             =   3000
      Visible         =   0   'False
      Width           =   2775
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   120
         TabIndex        =   23
         Top             =   600
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.TextBox TxtOP 
         Height          =   315
         Left            =   720
         MaxLength       =   5
         TabIndex        =   22
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label5 
         Caption         =   "OP"
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   360
         Width           =   375
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1500
      Left            =   60
      TabIndex        =   5
      Top             =   75
      Width           =   14025
      Begin VB.Frame fraTodos 
         Height          =   1335
         Left            =   9360
         TabIndex        =   16
         Top             =   120
         Width           =   3375
         Begin VB.OptionButton opOpcion3 
            Caption         =   "O/P Costo activo con fecha Ex-Fact anterior a 120 dias"
            Height          =   360
            Left            =   120
            TabIndex        =   19
            Tag             =   "2"
            Top             =   860
            Value           =   -1  'True
            Width           =   2955
         End
         Begin VB.OptionButton opOpcion2 
            Caption         =   "O/P Cerradas con Costo activo al fin de mes"
            Height          =   555
            Left            =   120
            TabIndex        =   18
            Tag             =   "1"
            Top             =   360
            Width           =   3195
         End
         Begin VB.OptionButton opOpcion1 
            Caption         =   "Todas"
            Height          =   240
            Left            =   120
            TabIndex        =   17
            Top             =   180
            Width           =   1200
         End
      End
      Begin VB.TextBox txtCod_ClaPurOrd 
         Height          =   285
         Left            =   2190
         TabIndex        =   14
         Top             =   840
         Width           =   800
      End
      Begin VB.TextBox txtDes_ClaPurOrd 
         Height          =   285
         Left            =   3000
         TabIndex        =   13
         Top             =   840
         Width           =   4245
      End
      Begin VB.OptionButton optCerradas 
         Caption         =   "Cerradas"
         Height          =   240
         Left            =   8190
         TabIndex        =   12
         Tag             =   "C"
         Top             =   820
         Width           =   1995
      End
      Begin VB.OptionButton optPendientes 
         Caption         =   "Pendientes"
         Height          =   240
         Left            =   8190
         TabIndex        =   11
         Tag             =   "P"
         Top             =   550
         Width           =   1995
      End
      Begin VB.OptionButton optTodas 
         Caption         =   "Todas"
         Height          =   240
         Left            =   8190
         TabIndex        =   10
         Tag             =   "T"
         Top             =   300
         Value           =   -1  'True
         Width           =   1275
      End
      Begin VB.ComboBox cboRes 
         Height          =   315
         Left            =   6270
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   405
         Width           =   1725
      End
      Begin MSComCtl2.DTPicker dtpPeriodo 
         Height          =   315
         Left            =   3990
         TabIndex        =   1
         Top             =   405
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   58327043
         CurrentDate     =   38217
      End
      Begin VB.ComboBox cboTipo 
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   405
         Width           =   1725
      End
      Begin FunctionsButtons.FunctButt fnbBuscar 
         Height          =   495
         Left            =   12720
         TabIndex        =   6
         Top             =   315
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~True~True~&Buscar~0~0~1~~0~False~False~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Tipo de PO"
         Height          =   195
         Left            =   1320
         TabIndex        =   15
         Top             =   915
         Width           =   810
      End
      Begin VB.Label Label3 
         Caption         =   "Resultado"
         Height          =   225
         Left            =   5460
         TabIndex        =   9
         Top             =   465
         Width           =   795
      End
      Begin VB.Label Label2 
         Caption         =   "Periodo"
         Height          =   225
         Left            =   3180
         TabIndex        =   8
         Top             =   465
         Width           =   675
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo"
         Height          =   225
         Left            =   540
         TabIndex        =   7
         Top             =   465
         Width           =   495
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5805
      TabIndex        =   4
      Top             =   6600
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmInvConfec.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX gexInv 
      Height          =   4785
      Left            =   0
      TabIndex        =   3
      Top             =   1680
      Width           =   14040
      _ExtentX        =   24765
      _ExtentY        =   8440
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowColumnDrag =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmInvConfec.frx":00DC
      Column(2)       =   "frmInvConfec.frx":01A4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmInvConfec.frx":0248
      FormatStyle(2)  =   "frmInvConfec.frx":0380
      FormatStyle(3)  =   "frmInvConfec.frx":0430
      FormatStyle(4)  =   "frmInvConfec.frx":04E4
      FormatStyle(5)  =   "frmInvConfec.frx":05BC
      FormatStyle(6)  =   "frmInvConfec.frx":0674
      ImageCount      =   0
      PrinterProperties=   "frmInvConfec.frx":0754
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   6600
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmInvConfec"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public codigo As String, Descripcion As String, tipoAdd As String
Dim strSQL As String, sErr As String, sTit As String
Dim sModo As String, sDesModo As String
Dim sFlag As String

Private Sub cboRes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub cboTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub dtpPeriodo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub fnbBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo ErrBusq
Dim fmtAux As JSFmtCondition, iCol As Integer
Dim Modo As String
Modo = ""

    If optTodas.Value = True Then
        sModo = optTodas.Tag
        sDesModo = optTodas.Caption
    End If
    
    If optPendientes.Value = True Then
        sModo = optPendientes.Tag
        sDesModo = optPendientes.Caption
    End If
    
    If optCerradas.Value = True Then
        sModo = optCerradas.Tag
        sDesModo = optCerradas.Caption
    End If
    
    If opOpcion1.Value = True Then
        Modo = opOpcion1.Tag
    ElseIf opOpcion2.Value = True Then
        Modo = opOpcion2.Tag
    Else
        Modo = opOpcion3.Tag
    End If
    

    sTit = "Mostrar Inventario en Proceso de Confeccion"
    
    Screen.MousePointer = 11
    
    strSQL = "EXEC CT_MUESTRA_INVENTARIO_EN_PROCESO_CONFECCIONES '" & _
             Left(cboTipo, 1) & "', '" & Format(dtpPeriodo, "yyyy") & "', '" & _
             Format(dtpPeriodo, "mm") & "', '" & Right(cboRes, 1) & "','N','N','" & sModo & "','','" & txtCod_ClaPurOrd.Text & "','" & Modo & "'"
             
    Set gexInv.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Set fmtAux = gexInv.FmtConditions.Add(gexInv.Columns("Tipo").Index, jgexEqual, 2)
    fmtAux.FormatStyle.BackColor = &HC0E0FF
    fmtAux.FormatStyle.FontBold = True
    
    gexInv.Columns("tipo").Visible = False
    gexInv.Columns("OP").Width = 525
    gexInv.Columns("Cliente").Width = 1710
    gexInv.Columns("Estilo").Width = 2535
    gexInv.Columns("Est_Cli").Width = 1455
    gexInv.Columns("PO").Width = 1395
    gexInv.Columns("Telas").Width = 1005
    gexInv.Columns("Avios").Width = 870
    gexInv.Columns("Mano_Obra").Width = 960
    gexInv.Columns("Servicios_Confeccion").Width = 1020
    gexInv.Columns("Costos_Indirectos").Width = 870
    
    gexInv.Columns("Total").Width = 990
    
    gexInv.Columns("OP").Caption = "O/P"
    gexInv.Columns("Cliente").Caption = "Cliente"
    gexInv.Columns("Estilo").Caption = "Estilo"
    gexInv.Columns("Est_Cli").Caption = "Est_Cli"
    gexInv.Columns("PO").Caption = "P.O."
    gexInv.Columns("Telas").Caption = "Telas"
    gexInv.Columns("Avios").Caption = "Avios"
    gexInv.Columns("Mano_Obra").Caption = "Producción Manufactura"
    gexInv.Columns("Servicios_Confeccion").Caption = "Servicios"
    gexInv.Columns("Costos_Indirectos").Caption = "Costos Indirectos"
    
    gexInv.Columns("Total").Caption = "Total"
    
    gexInv.FrozenColumns = 6
    
    For iCol = 1 To gexInv.Columns.Count
        gexInv.Columns(iCol).EditType = jgexEditNone
    Next iCol
    
    Screen.MousePointer = 0
Exit Sub
ErrBusq:
    sErr = err.Description
    Screen.MousePointer = 0
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

Private Sub Form_Load()
    cboTipo.Clear
    cboTipo.AddItem "Soles"
    cboTipo.AddItem "Dolares"
    cboTipo.ListIndex = 0
    
    cboRes.Clear
    cboRes.AddItem "Acumulado" & Space(100) & "T"
    cboRes.AddItem "Mensual" & Space(100) & "P"
    cboRes.ListIndex = 0
    
    dtpPeriodo = Date
    fraTodos.Visible = True
    opOpcion1.Value = True
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "SALIR"
        Unload Me
    Case "ANALITICAOP"
        ''''Reporte_AnaliticaOP
        FraOP.Visible = True
        TxtOP.SetFocus
'        With FrmAnaliticaOP
'            .OP = gexInv.Value(gexInv.Columns("OP").Index)
'            .SCod_Fabrica = "001"
'            .CARGAR
'            .Show 1
'        End With
        
    End Select
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
    
'    fnbBuscar_ActionClick 0, 0, ""
    
    If gexInv.RowCount = 0 Then Exit Sub
    
    strSQL = "select ruta_logo from seguridad..seg_empresas where cod_Empresa='" & vemp1 & "'"
    
    Screen.MousePointer = 11
    
    Set oo = CreateObject("excel.application")
    
    oo.workbooks.Open vRuta & "\InvConfec.xlt"
    oo.Visible = True
    oo.run "REPORTE", gexInv.ADORecordset, cboTipo, Format(dtpPeriodo, "yyyy"), _
    Format(dtpPeriodo, "mm"), cboRes, CStr(DevuelveCampo(strSQL, cCONNECT)), cCONNECT, sDesModo
    
    Screen.MousePointer = vbNormal
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
ErrorImpresion:
    Screen.MousePointer = 0
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

Sub Reporte_AnaliticaOP()
'   On Error GoTo SALTO_ERROR
'    Dim oRs As New Recordset
'    Dim SQL As String
'
'    strSQL = "COSTOS_ANALITICO_MANUFACTURA_POR_OP '" & gridEX1.Value(gridEX1.Columns("OP").Index) & "'"
'
'    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
'    If oRs.RecordCount = 0 Then
'        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
'        Exit Sub
'    End If
'
'    Dim oo As Object
'    Dim sRutaLogo As String, sTitulo As String
'
'    Set oo = CreateObject("excel.application")
'    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
'    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
'    oo.Workbooks.Open vRuta & "\rptAnaliticaOP.XLT"
'    oo.Visible = True
'    oo.DisplayAlerts = False
'
'    oo.Run "reporte", sRutaLogo, oRs
'
'    Set oo = Nothing
'    Exit Sub
'
'SALTO_ERROR:
'    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            If TxtOP.Text <> "" Then
                With FrmAnaliticaOP
                    .OP = TxtOP.Text
                    .SCod_Fabrica = "001"
                    .CARGAR
                    .Show 1
                End With
                FraOP.Visible = False
            Else
                MsgBox "Ingrese OP por Favor"
                TxtOP.SetFocus
            End If
        Case "CANCELAR"
          FraOP.Visible = False
    End Select
End Sub

Private Sub gexInv_DblClick()
Dim iCol As Integer
    If gexInv.RowCount = 0 Then Exit Sub
    iCol = gexInv.Col
    If iCol < 7 Then Exit Sub
    If gexInv.Columns(iCol).Caption = "Total" Then Exit Sub
    
    frmCosDet.sDes = gexInv.Columns(iCol).Caption
    frmCosDet.SCod_Fabrica = "001"
    frmCosDet.sCod_OrdPro = gexInv.Value(gexInv.Columns("OP").Index)
    frmCosDet.MostrarDet
    frmCosDet.Show vbModal
End Sub

Private Sub optCerradas_Click()
fraTodos.Visible = False
End Sub

Private Sub optPendientes_Click()
fraTodos.Visible = False
End Sub

Private Sub optTodas_Click()
fraTodos.Visible = True
End Sub

Private Sub txtCod_ClaPurOrd_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Call Busca_ClaPurOrd(1)
    End If
    

End Sub

Private Sub txtDes_ClaPurOrd_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Call Busca_ClaPurOrd(2)
    End If
End Sub

Sub Busca_ClaPurOrd(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select Cod_Clapurord as Codigo, Des_ClaPurOrd as Descripcion from tg_clapurord where cod_clapurord like '%" & Trim(txtCod_ClaPurOrd.Text) & "%'"
Else
    oTipo.sQuery = "select Cod_Clapurord as Codigo, Des_ClaPurOrd as Descripcion from tg_clapurord where cod_clapurord like '%" & Trim(txtDes_ClaPurOrd.Text) & "%'"
End If

oTipo.Caption = "Buscar Clase PO"
oTipo.Cargar_Datos

oTipo.DGridLista.Columns("Descripcion").Width = 5180
oTipo.DGridLista.Columns("Codigo").Width = 820

If oTipo.DGridLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    codigo = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("codigo").Index)
    Descripcion = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("Descripcion").Index)
End If

If Trim(codigo) <> "" Then
    txtCod_ClaPurOrd.Text = codigo
    txtDes_ClaPurOrd.Text = Descripcion
    codigo = "": Descripcion = ""
    fnbBuscar.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

Private Sub TxtOP_KeyPress(KeyAscii As Integer)


    If KeyAscii = 13 Then
        TxtOP.Text = Format(TxtOP.Text, "00000")
        FunctButt2.SetFocus
    End If
End Sub


