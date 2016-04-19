VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmMuesProdProcesoTinto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Costos Produccion en Proceso - Tintoreria"
   ClientHeight    =   6930
   ClientLeft      =   525
   ClientTop       =   2205
   ClientWidth     =   14265
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6930
   ScaleWidth      =   14265
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   14175
      Begin VB.CheckBox chkPorPartida 
         Caption         =   "Por Partida"
         Height          =   252
         Left            =   3360
         TabIndex        =   10
         Top             =   300
         Width           =   1692
      End
      Begin VB.Frame fraPorPartida 
         Height          =   540
         Left            =   5280
         TabIndex        =   6
         Top             =   120
         Width           =   4692
         Begin VB.CheckBox chkTodosLosMeses 
            Caption         =   "Todos Los Meses"
            Height          =   252
            Left            =   2640
            TabIndex        =   9
            Top             =   200
            Width           =   1572
         End
         Begin VB.TextBox txtCod_OrdTra 
            Height          =   288
            Left            =   1560
            MaxLength       =   5
            TabIndex        =   7
            Top             =   180
            Width           =   852
         End
         Begin VB.Label Label4 
            Caption         =   "Numero O.T."
            Height          =   228
            Left            =   240
            TabIndex        =   8
            Top             =   216
            Width           =   1140
         End
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   12840
         TabIndex        =   1
         Top             =   120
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
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   336
         Left            =   1320
         TabIndex        =   0
         Top             =   276
         Width           =   1176
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   55574531
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   192
         Left            =   360
         TabIndex        =   5
         Top             =   360
         Width           =   756
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5400
      Left            =   0
      TabIndex        =   3
      Top             =   840
      Width           =   14130
      _ExtentX        =   24924
      _ExtentY        =   9525
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmMuesProdProcesoTinto.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmMuesProdProcesoTinto.frx":0352
      Column(2)       =   "FrmMuesProdProcesoTinto.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmMuesProdProcesoTinto.frx":04BE
      FormatStyle(2)  =   "FrmMuesProdProcesoTinto.frx":05F6
      FormatStyle(3)  =   "FrmMuesProdProcesoTinto.frx":06A6
      FormatStyle(4)  =   "FrmMuesProdProcesoTinto.frx":075A
      FormatStyle(5)  =   "FrmMuesProdProcesoTinto.frx":0832
      FormatStyle(6)  =   "FrmMuesProdProcesoTinto.frx":08EA
      FormatStyle(7)  =   "FrmMuesProdProcesoTinto.frx":09CA
      FormatStyle(8)  =   "FrmMuesProdProcesoTinto.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmMuesProdProcesoTinto.frx":12CE
      PrinterProperties=   "FrmMuesProdProcesoTinto.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   4740
      TabIndex        =   2
      Top             =   6300
      Width           =   6375
      _ExtentX        =   11245
      _ExtentY        =   1005
      Custom          =   $"FrmMuesProdProcesoTinto.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1500
      ControlHeigth   =   550
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6240
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmMuesProdProcesoTinto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public tipoAdd As String
Dim sCod_Almacen, sDes_Almacen As String
Dim strSQL As String
Dim opcion As String
Dim sFecha As Date


Private Sub chkPorPartida_Click()
txtCod_OrdTra = ""
chkTodosLosMeses.Value = 0
If chkPorPartida.Value Then
    fraPorPartida.Visible = True
Else
    fraPorPartida.Visible = False
End If
End Sub

Private Sub DTAnoMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub Form_Load()
    DTAnoMes.Value = Date
    fraPorPartida.Visible = False
    opcion = "1"
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub
 
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 
Dim sFecha As Date, strSQL As String
On Error GoTo hand
 
Select Case ActionName
Case "IMPRIMIR"
  Reporte
  
Case "IMPPARTANT"
  REPORTE_ANTIGUAS
Case "PARTCERRADA"
Reporte_Cerradas
  
Case "SALIR"
Unload Me
End Select
 
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub

Sub REPORTE_ANTIGUAS()

On Error GoTo ErrorImpresion

Dim Adors1 As New ADODB.Recordset
Dim oo As Object, lvSql As String

  opcion = "1"
  If Me.chkPorPartida = 1 Then opcion = "2"
  If Me.chkTodosLosMeses = 1 Then opcion = "3"
  
  sFecha = "01 " & Format(DTAnoMes, "MMM yyyy")
  sFecha = DateAdd("m", 1, sFecha)
  sFecha = DateAdd("d", -1, sFecha)
  VB.Screen.MousePointer = vbHourglass
  
  strSQL = "costos_muestra_stocks_en_proceso_tintoreria_ano_mes '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & Me.txtCod_OrdTra & "','" & opcion & "','S'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\rptCostosProdProTinto_Antiguas.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Adors1, Format(DTAnoMes, "mmmm") & " del " & Format(DTAnoMes, "yyyy")
    Set oo = Nothing
    Exit Sub
    
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
    
End Sub
 
Sub Buscar()
 
On Error GoTo hand

  opcion = "1"
  If Me.chkPorPartida = 1 Then opcion = "2"
  If Me.chkTodosLosMeses = 1 Then opcion = "3"
  
  sFecha = "01 " & Format(DTAnoMes, "MMM yyyy")
  sFecha = DateAdd("m", 1, sFecha)
  sFecha = DateAdd("d", -1, sFecha)
  VB.Screen.MousePointer = vbHourglass
  'StrSql = "Costos_sm_muestra_Produccion_en_Proceso_Tintoreria_Ano_Mes '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
  strSQL = "costos_muestra_stocks_en_proceso_tintoreria_ano_mes '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & Me.txtCod_OrdTra & "','" & opcion & "'"
  
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  VB.Screen.MousePointer = 0
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub
 
Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub
 
Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\rptCostosProdProTinto.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", GridEX1.ADORecordset, Format(DTAnoMes, "mmmm") & " del " & Format(DTAnoMes, "yyyy")
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub


Sub Reporte_Cerradas()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
Dim Adors1 As New ADODB.Recordset

strSQL = " EXEC costos_muestra_stocks_en_proceso_tintoreria_ano_mes_cerradas '" & Format(DTAnoMes, "yyyy") & "','" & Format(DTAnoMes, "mm") & "'"
Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\rptCostosProdProTintoCerrada.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Adors1, Format(DTAnoMes, "mm") & " del " & Format(DTAnoMes, "yyyy")
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub



Private Sub txtCod_OrdTra_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtCod_OrdTra.Text = Format(txtCod_OrdTra, "00000")
        strSQL = "select count(*) from ti_ordtra_Tintoreria where cod_ordtra='" & Trim(txtCod_OrdTra.Text) & "'"
        If DevuelveCampo(strSQL, cCONNECT) = 0 Then
            MsgBox "La Orden de Trabajo no Existe", vbCritical, "Orden de Trabajo"
            txtCod_OrdTra.SetFocus
            SelectionText txtCod_OrdTra
        Else
            Me.FunctButt2.SetFocus
        End If
    End If
End Sub
