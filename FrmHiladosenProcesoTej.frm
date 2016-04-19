VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmHiladosenProcesoTej 
   Caption         =   "Hilados en proceso Tejeduria"
   ClientHeight    =   6285
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11985
   LinkTopic       =   "Form1"
   ScaleHeight     =   6285
   ScaleWidth      =   11985
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4080
      TabIndex        =   5
      Top             =   5715
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"FrmHiladosenProcesoTej.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Ç 
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11895
      Begin VB.ComboBox CmbOpcion 
         Height          =   315
         Left            =   4560
         TabIndex        =   6
         Text            =   "Combo1"
         Top             =   240
         Width           =   3135
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   10560
         TabIndex        =   1
         Top             =   150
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
         Height          =   330
         Left            =   1320
         TabIndex        =   2
         Top             =   260
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   23658499
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4785
      Left            =   0
      TabIndex        =   4
      Top             =   840
      Width           =   11925
      _ExtentX        =   21034
      _ExtentY        =   8440
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmHiladosenProcesoTej.frx":00F2
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmHiladosenProcesoTej.frx":0444
      Column(2)       =   "FrmHiladosenProcesoTej.frx":050C
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmHiladosenProcesoTej.frx":05B0
      FormatStyle(2)  =   "FrmHiladosenProcesoTej.frx":06E8
      FormatStyle(3)  =   "FrmHiladosenProcesoTej.frx":0798
      FormatStyle(4)  =   "FrmHiladosenProcesoTej.frx":084C
      FormatStyle(5)  =   "FrmHiladosenProcesoTej.frx":0924
      FormatStyle(6)  =   "FrmHiladosenProcesoTej.frx":09DC
      FormatStyle(7)  =   "FrmHiladosenProcesoTej.frx":0ABC
      FormatStyle(8)  =   "FrmHiladosenProcesoTej.frx":0F74
      ImageCount      =   1
      ImagePicture(1) =   "FrmHiladosenProcesoTej.frx":13C0
      PrinterProperties=   "FrmHiladosenProcesoTej.frx":1712
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   5760
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmHiladosenProcesoTej"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub Form_Load()
DTAnoMes.Value = Date
CmbOpcion.AddItem "T Todos", 0
CmbOpcion.AddItem "S Solo los No liquidados", 1
CmbOpcion.AddItem "L Solo los Liquidados", 2

CmbOpcion.ListIndex = 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oparent Is Nothing Then oparent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "TOTAL"
    Call Reporte_Total
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Call CARGA_GRID
End Sub


Sub CARGA_GRID()
strSQL = "costos_tejeduria_muestra_hilados_en_produccion '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & Mid(CmbOpcion, 1, 1) & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)


End Sub

Sub Reporte()
On Error GoTo errReporte
Dim oo As Object, Cadena, Periodo As String

Cadena = "costos_tejeduria_muestra_hilados_en_produccion '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & Mid(CmbOpcion, 1, 1) & "'"
Periodo = Year(DTAnoMes) & " - " & Format(Month(DTAnoMes), "00")

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\HiladosProcesoTej.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Cadena, Periodo, cCONNECT, CmbOpcion.Text
    Set oo = Nothing

Exit Sub
errReporte:
    ErrorHandler err, "Reporte"
End Sub

Sub Reporte_Total()
On Error GoTo errReporte
Dim oo As Object, Cadena, Periodo As String

Cadena = "costos_produccion_en_proceso_total_tejeduria '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
Periodo = Year(DTAnoMes) & " - " & Format(Month(DTAnoMes), "00")

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptCostosTotalesProceso.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Cadena, cCONNECT, Periodo
    Set oo = Nothing

Exit Sub
errReporte:
    ErrorHandler err, "Reporte"
End Sub

