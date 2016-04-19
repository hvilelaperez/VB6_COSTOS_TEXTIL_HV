VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmFibraEnv_vs_HilRecServ 
   Caption         =   "Fibras Enviadas vs Hilados Recibidos Servicios"
   ClientHeight    =   5700
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12015
   LinkTopic       =   "Form1"
   ScaleHeight     =   5700
   ScaleWidth      =   12015
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraAnoMes 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   855
      Left            =   120
      TabIndex        =   5
      Top             =   0
      Width           =   11775
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   6360
         MaxLength       =   2
         TabIndex        =   1
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   4800
         MaxLength       =   4
         TabIndex        =   0
         Top             =   240
         Width           =   735
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   9120
         TabIndex        =   2
         Top             =   200
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año: "
         Height          =   195
         Left            =   4320
         TabIndex        =   7
         Top             =   270
         Width           =   375
      End
      Begin VB.Label Label3 
         Caption         =   "Mes: "
         Height          =   255
         Left            =   5880
         TabIndex        =   6
         Top             =   270
         Width           =   375
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4095
      Left            =   105
      TabIndex        =   3
      Top             =   840
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   7223
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmFibraEnv_vs_HilRecServ.frx":0000
      Column(2)       =   "FrmFibraEnv_vs_HilRecServ.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmFibraEnv_vs_HilRecServ.frx":016C
      FormatStyle(2)  =   "FrmFibraEnv_vs_HilRecServ.frx":02A4
      FormatStyle(3)  =   "FrmFibraEnv_vs_HilRecServ.frx":0354
      FormatStyle(4)  =   "FrmFibraEnv_vs_HilRecServ.frx":0408
      FormatStyle(5)  =   "FrmFibraEnv_vs_HilRecServ.frx":04E0
      FormatStyle(6)  =   "FrmFibraEnv_vs_HilRecServ.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmFibraEnv_vs_HilRecServ.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   4072
      TabIndex        =   4
      Top             =   5040
      Width           =   3870
      _ExtentX        =   6826
      _ExtentY        =   1005
      Custom          =   $"FrmFibraEnv_vs_HilRecServ.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   550
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   10200
      Top             =   5280
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmFibraEnv_vs_HilRecServ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Sub Cargar_Grid()
On Error GoTo Fall
Dim strSQL As String
    strSQL = "hi_balance_fibra_stocks_vs_hilado_recibido '" & txtAno.Text & "','" & txtmes.Text & "'"
    Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Me.GridEX1.Columns("Proveedor").Width = 2200
    Me.GridEX1.Columns("Cod_Mat_Prima").Width = 1200
    Me.GridEX1.Columns("Descripcion").Width = 3500
    Me.GridEX1.Columns("Kgs_Inicio_Mes").Width = 1200
    Me.GridEX1.Columns("Envios_Netos").Width = 1200
    Me.GridEX1.Columns("Disponible").Width = 1200
    Me.GridEX1.Columns("Kilos_Recibidos").Width = 1200
    Me.GridEX1.Columns("cod_Proveedor").Width = 0
    Me.GridEX1.Columns("Tipo").Width = 0
    
    Exit Sub
Fall:
    MsgBox err.Description
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        Imprimir
        
    Case "DETALLE"
    If GridEX1.RowCount = 0 Then Exit Sub
    Imprimir_Detalle
    
    Case "SALIR"
        Unload Me
End Select
End Sub

 Public Sub Imprimir_Detalle()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " EXEC hi_balance_fibra_stocks_vs_hilado_recibido_detalle '" & txtAno.Text & "','" & txtmes.Text & "','" & Trim$(GridEX1.Value(GridEX1.Columns("Cod_Mat_Prima").Index)) & "','" & Trim$(GridEX1.Value(GridEX1.Columns("cod_Proveedor").Index)) & "','" & Trim$(GridEX1.Value(GridEX1.Columns("Tipo").Index)) & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\RptDetalleFibraEnv_Vs_HiladosRecServ.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAno.Text, txtmes.Text
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

 Public Sub Imprimir()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " EXEC hi_balance_fibra_stocks_vs_hilado_recibido '" & txtAno.Text & "','" & txtmes.Text & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\RptFibraEnv_Vs_HiladosRecServ.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAno.Text, txtmes.Text
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub


Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Cargar_Grid
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}", True

End Sub

Private Sub txtmes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}", True

End Sub

