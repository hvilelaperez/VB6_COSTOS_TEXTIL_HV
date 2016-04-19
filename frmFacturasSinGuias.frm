VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmFacturasSinGuias 
   Caption         =   "Facturas sin Guias"
   ClientHeight    =   7485
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10800
   LinkTopic       =   "Form1"
   ScaleHeight     =   7485
   ScaleWidth      =   10800
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4080
      TabIndex        =   4
      Top             =   6840
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~IMPRIMIR~True~True~&Imprimir~0~0~1~~0~False~False~&Imprimir~~1~0~SALIR~True~True~&Salir~1~0~3~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.CommandButton btnBuscar 
      Caption         =   "Buscar"
      Height          =   375
      Left            =   1860
      TabIndex        =   2
      Top             =   240
      Width           =   1020
   End
   Begin VB.TextBox txtAno_fa 
      Height          =   300
      Left            =   825
      TabIndex        =   0
      Top             =   270
      Width           =   735
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5910
      Left            =   180
      TabIndex        =   3
      Top             =   720
      Width           =   10485
      _ExtentX        =   18494
      _ExtentY        =   10425
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      TabKeyBehavior  =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      GridLinesColor  =   -2147483647
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmFacturasSinGuias.frx":0000
      Column(2)       =   "frmFacturasSinGuias.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmFacturasSinGuias.frx":016C
      FormatStyle(2)  =   "frmFacturasSinGuias.frx":02A4
      FormatStyle(3)  =   "frmFacturasSinGuias.frx":0354
      FormatStyle(4)  =   "frmFacturasSinGuias.frx":0408
      FormatStyle(5)  =   "frmFacturasSinGuias.frx":04E0
      FormatStyle(6)  =   "frmFacturasSinGuias.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmFacturasSinGuias.frx":0678
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   -225
      Top             =   4920
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      Caption         =   "Año"
      Height          =   240
      Left            =   285
      TabIndex        =   1
      Top             =   300
      Width           =   405
   End
End
Attribute VB_Name = "frmFacturasSinGuias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim sTit As String, strSQL As String, sErr As String

Public Sub Reporte()
On Error GoTo ErrBusq

    sTit = "Buscar"
    strSQL = "EXEC costos_revisa_facturas_sin_guias_grupos_produccion '" & Trim(Me.txtAno_fa.Text) & "'"
    Screen.MousePointer = 11

    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    'num_corre, Fec_Emision, Des_Anexo, dol_impgra, cod_tipite,Nombre
    GridEX1.Columns("num_corre").Width = 700
    GridEX1.Columns("Grupo").Width = 850
    GridEX1.Columns("Des_Anexo").Width = 1400
    'GridEX1.Columns("cod_tipite").Width = 1400

    GridEX1.Columns("num_corre").Caption = "Número"
    GridEX1.Columns("Fec_Emision").Caption = "Emisión"
    GridEX1.Columns("Des_Anexo").Caption = "Anexo"
    GridEX1.Columns("cod_tipite").Caption = "Cod_Tipo_Item"
    GridEX1.Columns("Nombre").Caption = "Des_Tipo_Item"
    
    GridEX1.Columns("cod_tipite").AutoSize
    
    GridEX1.FrozenColumns = 4

    Screen.MousePointer = 0
Exit Sub
ErrBusq:
    sErr = err.Description
    Screen.MousePointer = 0
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

Private Sub btnBuscar_Click()
    Call Reporte
End Sub

Private Sub Form_Load()
    GridEX1.Visible = True
    'GridEX1.RowCount = 0
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte2
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Reporte2()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim SQL As String
    
    'strSQL = "cf_muestra_pendientes_kgs_lavado_pano"

    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptFacturasSinGuias.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, txtAno_fa.Text
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub txtAno_fa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtAno_fa.Text) <> "" Then Me.btnBuscar.SetFocus
    Else
        Call SoloNumeros(Me.txtAno_fa, KeyAscii, False, 0, 4)
    End If
End Sub
