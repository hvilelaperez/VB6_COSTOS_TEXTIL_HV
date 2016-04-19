VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_CostoTelas_Det1 
   Caption         =   "Trazabilidad Costos"
   ClientHeight    =   5445
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10155
   LinkTopic       =   "Form1"
   ScaleHeight     =   5445
   ScaleWidth      =   10155
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdBuscar 
      Caption         =   "&Buscar"
      Height          =   495
      Left            =   8400
      TabIndex        =   4
      Top             =   120
      Width           =   1455
   End
   Begin VB.TextBox txt_partidad 
      Height          =   285
      Left            =   1560
      MaxLength       =   10
      TabIndex        =   0
      Top             =   240
      Width           =   2055
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3210
      TabIndex        =   2
      Top             =   4800
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"Frm_CostoTelas_Det1.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3855
      Left            =   0
      TabIndex        =   1
      Top             =   840
      Width           =   10095
      _ExtentX        =   17806
      _ExtentY        =   6800
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_CostoTelas_Det1.frx":00FB
      Column(2)       =   "Frm_CostoTelas_Det1.frx":01C3
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_CostoTelas_Det1.frx":0267
      FormatStyle(2)  =   "Frm_CostoTelas_Det1.frx":039F
      FormatStyle(3)  =   "Frm_CostoTelas_Det1.frx":044F
      FormatStyle(4)  =   "Frm_CostoTelas_Det1.frx":0503
      FormatStyle(5)  =   "Frm_CostoTelas_Det1.frx":05DB
      FormatStyle(6)  =   "Frm_CostoTelas_Det1.frx":0693
      ImageCount      =   0
      PrinterProperties=   "Frm_CostoTelas_Det1.frx":0773
   End
   Begin VB.Label Label1 
      Caption         =   "N° Partida:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   240
      Width           =   1335
   End
End
Attribute VB_Name = "Frm_CostoTelas_Det1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sModelo As String
Private Sub cmdBuscar_Click()
 Cargar_Grid
End Sub

Sub Cargar_Grid()
On Error GoTo Fall
Dim strSQL As String
    strSQL = "costos_lg_muestra_trazabilidad_partida '" & Trim(Me.txt_partidad.Text) & "'"
    Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Exit Sub
Fall:
    MsgBox err.Description
End Sub

Private Sub Form_Load()
Dim sSeguridad As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "DETALLE"
    Frm_CostoTelas_Det2.sModelo = sModelo
    Frm_CostoTelas_Det2.Caption = "Detalle Crudo Partida: " & Trim(Me.txt_partidad.Text)
    Frm_CostoTelas_Det2.sSer_OrdComp = Me.GridEX1.Value(Me.GridEX1.Columns("Ser_Ordcomp").Index)
    Frm_CostoTelas_Det2.scod_ordcomp = Me.GridEX1.Value(Me.GridEX1.Columns("Cod_Ordcomp").Index)
    Frm_CostoTelas_Det2.scod_tela = Me.GridEX1.Value(Me.GridEX1.Columns("Cod_Tela").Index)
    Frm_CostoTelas_Det2.Cargar_Grid
    Frm_CostoTelas_Det2.Show 1
Case "REPORTE"
Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Reporte()
On Error GoTo errorimprime
Dim oo As Object
Dim adors As ADODB.Recordset
Dim strSQL As String
Dim strutalog As String

strSQL = "EXEC costos_lg_reporte_trazabilidad_partida '" & Me.GridEX1.Value(Me.GridEX1.Columns("Ser_Ordcomp").Index) & "','" & Me.GridEX1.Value(Me.GridEX1.Columns("Cod_Ordcomp").Index) & "','" & Me.GridEX1.Value(Me.GridEX1.Columns("Cod_Tela").Index) & "','" & txt_partidad.Text & "'"
Set adors = CargarRecordSetDesconectado(strSQL, cCONNECT)

strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
Set oo = CreateObject("excel.application")
    oo.workbooks.Open App.Path & "\rptTrazabilidad_Mov_Textil.XLT"
    oo.Visible = True
    oo.displayalerts = False
    oo.run "REPORTE", sRutaLogo, adors, "PARTIDA: " & txt_partidad.Text

    Set oo = Nothing
Exit Sub
errorimprime:
Set oo = Nothing
errores err.Description
End Sub

Private Sub txt_partidad_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Me.cmdBuscar.SetFocus
End If
End Sub


