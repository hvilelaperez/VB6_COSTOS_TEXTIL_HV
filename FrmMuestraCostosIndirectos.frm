VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmMuestraCostosIndirectos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Detalle Mensual Confecciones año/mes"
   ClientHeight    =   7995
   ClientLeft      =   1065
   ClientTop       =   1830
   ClientWidth     =   12870
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7995
   ScaleWidth      =   12870
   Begin VB.Frame Ç 
      Height          =   735
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   12732
      Begin VB.OptionButton optServConfPro 
         Caption         =   "&Servicios Confecciones Propios"
         Height          =   195
         Left            =   4320
         TabIndex        =   11
         Top             =   480
         Width           =   2532
      End
      Begin VB.OptionButton optServConfTer 
         Caption         =   "&Servicios Confecciones Terceros"
         Height          =   195
         Left            =   4320
         TabIndex        =   10
         Top             =   200
         Width           =   2772
      End
      Begin VB.OptionButton optCostoInd 
         Caption         =   "&Costos Indirectos"
         Height          =   195
         Left            =   7680
         TabIndex        =   4
         Top             =   200
         Width           =   1575
      End
      Begin VB.OptionButton optManoObra 
         Caption         =   "&Mano de Obra"
         Height          =   195
         Left            =   7680
         TabIndex        =   3
         Top             =   480
         Width           =   1455
      End
      Begin VB.OptionButton optAvios 
         Caption         =   "&Avios"
         Height          =   195
         Left            =   2880
         TabIndex        =   2
         Top             =   450
         Width           =   735
      End
      Begin VB.OptionButton opTela 
         Caption         =   "&Tela"
         Height          =   195
         Left            =   2880
         TabIndex        =   1
         Top             =   200
         Value           =   -1  'True
         Width           =   615
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   516
         Left            =   11160
         TabIndex        =   5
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
         Left            =   960
         TabIndex        =   0
         Top             =   288
         Width           =   1176
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   86310915
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   360
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6360
      Left            =   0
      TabIndex        =   6
      Top             =   840
      Width           =   12696
      _ExtentX        =   22384
      _ExtentY        =   11218
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmMuestraCostosIndirectos.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmMuestraCostosIndirectos.frx":0352
      Column(2)       =   "FrmMuestraCostosIndirectos.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmMuestraCostosIndirectos.frx":04BE
      FormatStyle(2)  =   "FrmMuestraCostosIndirectos.frx":05F6
      FormatStyle(3)  =   "FrmMuestraCostosIndirectos.frx":06A6
      FormatStyle(4)  =   "FrmMuestraCostosIndirectos.frx":075A
      FormatStyle(5)  =   "FrmMuestraCostosIndirectos.frx":0832
      FormatStyle(6)  =   "FrmMuestraCostosIndirectos.frx":08EA
      FormatStyle(7)  =   "FrmMuestraCostosIndirectos.frx":09CA
      FormatStyle(8)  =   "FrmMuestraCostosIndirectos.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmMuestraCostosIndirectos.frx":12CE
      PrinterProperties=   "FrmMuestraCostosIndirectos.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3240
      TabIndex        =   7
      Top             =   7320
      Width           =   7080
      _ExtentX        =   12488
      _ExtentY        =   900
      Custom          =   $"FrmMuestraCostosIndirectos.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1320
      ControlHeigth   =   490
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
Attribute VB_Name = "FrmMuestraCostosIndirectos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public CODIGO As String
Public DESCRIPCION As String
Public TipoAdd As String
Dim STRSQL As String, lvCod_Area As String, lvAno As String, lvMes As String
Dim lvStoreProcedure As String, lvXlt As String

Private Sub DTAnoMes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub
 
Private Sub Form_Load()
Me.DTAnoMes = Date
Call opTela_Click
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If Not oparent Is Nothing Then oparent.DropWindowList Me.Tag
End Sub
 
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim SFECHA As Date
Dim STRSQL As String
On Error GoTo hand
 
Select Case ActionName
Case "IMPRIMIR"
  If GridEX1.RowCount = 0 Then Exit Sub
    If lvXlt = "\RptManoObraNPMes.xlt" Then
    Reporte2
    End If
  Case "IMPRESUMEN"
  If GridEX1.RowCount = 0 Then Exit Sub
  Reporte
 
  
  Case "IMPDETASERV"
        Reporte3
 ' btm imp
'costos_muestra_detalle_mo_por_ano_mes
'botn imp resume
'exec COSTOS_MUESTRA_MO_NP_MES '2006','10'
  
Case "FACGUIA"

frmFactClaseSinGuias.Show 1

Case "SALIR"
  Unload Me
End Select
 
Exit Sub
hand:
    Screen.MousePointer = vbDefault
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub
 
Sub Buscar()
 
Dim SFECHA As Date
On Error GoTo hand
 
  SFECHA = "01 " & Format(DTAnoMes, "MMM yyyy")
  SFECHA = DateAdd("m", 1, SFECHA)
  SFECHA = DateAdd("d", -1, SFECHA)
 
  STRSQL = lvStoreProcedure & " '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
  If Me.optServConfTer Then
        STRSQL = STRSQL & ",'S'"
  End If
  If Me.optServConfPro Then
        STRSQL = STRSQL & ",'P'"
  End If
  
  Screen.MousePointer = vbHourglass
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(STRSQL, cCONNECT)
  'Set GridEX1.ADORecordset = GetRecordset(cCONNECT, STRSQL)
  lvAno = Year(DTAnoMes)
  lvMes = Format(Month(DTAnoMes), "00")
  Screen.MousePointer = vbDefault
Exit Sub
hand:
    Screen.MousePointer = vbDefault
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
    oo.Workbooks.Open vRuta & lvXlt
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", GridEX1.ADORecordset, Format(DTAnoMes, "MMMM YYYY")
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion " & err.Description, vbCritical, "Impresion"
End Sub

Sub Reporte2()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
Dim rsAux As ADODB.Recordset
 

  Set rsAux = CargarRecordSetDesconectado(" exec costos_muestra_detalle_mo_por_ano_mes '" & Right(DTAnoMes.Value, 4) & "' ,'" & Left(Right(DTAnoMes.Value, 7), 2) & "'", cCONNECT)
  'Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\RptManoObraNPMesDetallado.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False '02/02/2004
    oo.Run "reporte", rsAux, Format(DTAnoMes, "MMMM YYYY")
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub optAvios_Click()
    lvStoreProcedure = "COSTOS_MUESTRA_CONSUMOS_AVIOS_NP_MES"
    lvXlt = "\RptConsumosAviosNpMes.xlt"
End Sub

Private Sub optCostoInd_Click()
  lvStoreProcedure = "COSTOS_MUESTRA_INDIRECTOS_POR_NP_MES"
  lvXlt = "\RptCostosIndirectos.xlt"
End Sub

Private Sub opTela_Click()
  lvStoreProcedure = "COSTOS_MUESTRA_CONSUMOS_TELAS_NP_MES"
  lvXlt = "\RptConsumosTelaNpMes.xlt"
End Sub

Private Sub optManoObra_Click()
  lvStoreProcedure = "COSTOS_MUESTRA_MO_NP_MES"
  lvXlt = "\RptManoObraNPMes.xlt"
End Sub

Private Sub optServConfTer_Click()
  lvStoreProcedure = "COSTOS_MUESTRA_SERVICIOS_CONFECCION_NP_MES"
  lvXlt = "\RptServiciosConfNPMes.xlt"
End Sub
Private Sub optServConfPro_Click()
  lvStoreProcedure = "COSTOS_MUESTRA_SERVICIOS_CONFECCION_NP_MES"
  lvXlt = "\RptServiciosConfNPMes.xlt"
End Sub
Sub Reporte3()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
Dim rsAux As ADODB.Recordset
Dim sEmpresa As String
 
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    
  Set rsAux = CargarRecordSetDesconectado(" exec costos_muestra_detalle_mo_por_ano_mes '" & Right(DTAnoMes.Value, 4) & "' ,'" & Left(Right(DTAnoMes.Value, 7), 2) & "'", cCONNECT)
  'Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\RptDetalleServicios.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False '02/02/2004
    oo.Run "reporte", Year(Me.DTAnoMes), Left(Right(DTAnoMes.Value, 7), 2), cCONNECT, sEmpresa
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion " & err.Description, vbCritical, "Impresion"
End Sub
