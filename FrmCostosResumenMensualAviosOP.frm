VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmCostosResumenMensualAviosOP 
   Caption         =   "Resumen Mensual Avios por NP"
   ClientHeight    =   6675
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10395
   LinkTopic       =   "Form1"
   ScaleHeight     =   6675
   ScaleWidth      =   10395
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Ç 
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10335
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   8760
         TabIndex        =   1
         Top             =   135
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
         Left            =   1560
         TabIndex        =   2
         Top             =   240
         Width           =   1770
         _ExtentX        =   3122
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   23986179
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   480
         TabIndex        =   3
         Top             =   360
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5145
      Left            =   0
      TabIndex        =   4
      Top             =   840
      Width           =   10365
      _ExtentX        =   18283
      _ExtentY        =   9075
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmCostosResumenMensualAviosOP.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmCostosResumenMensualAviosOP.frx":0352
      Column(2)       =   "FrmCostosResumenMensualAviosOP.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmCostosResumenMensualAviosOP.frx":04BE
      FormatStyle(2)  =   "FrmCostosResumenMensualAviosOP.frx":05F6
      FormatStyle(3)  =   "FrmCostosResumenMensualAviosOP.frx":06A6
      FormatStyle(4)  =   "FrmCostosResumenMensualAviosOP.frx":075A
      FormatStyle(5)  =   "FrmCostosResumenMensualAviosOP.frx":0832
      FormatStyle(6)  =   "FrmCostosResumenMensualAviosOP.frx":08EA
      FormatStyle(7)  =   "FrmCostosResumenMensualAviosOP.frx":09CA
      FormatStyle(8)  =   "FrmCostosResumenMensualAviosOP.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmCostosResumenMensualAviosOP.frx":12CE
      PrinterProperties=   "FrmCostosResumenMensualAviosOP.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3960
      TabIndex        =   5
      Top             =   6120
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmCostosResumenMensualAviosOP.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   360
      Top             =   6120
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmCostosResumenMensualAviosOP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub Form_Load()
DTAnoMes.Value = Date
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Call CARGA_GRID
End Sub


Sub CARGA_GRID()
strSQL = "COSTOS_RESUMEN_MENSUAL_AVIOS_NP '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

'GridEX1.Columns("flg_clientepropio").Width = 0
'GridEX1.Columns("Origen").Width = 0
'GridEX1.Columns("nom_cliente").Width = 3100
'GridEX1.Columns("tipo").Width = 1900
'GridEX1.Columns("caracteristica").Width = 2000


End Sub

Sub Reporte()
On Error GoTo errReporte
Dim oo As Object, Cadena, Periodo As String

Cadena = "COSTOS_RESUMEN_MENSUAL_AVIOS_NP '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
Periodo = Year(DTAnoMes) & " - " & Format(Month(DTAnoMes), "00")

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptResumenMensualAviosNP.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Cadena, Periodo, cCONNECT
    Set oo = Nothing

Exit Sub
errReporte:
    ErrorHandler err, "Reporte"
End Sub

