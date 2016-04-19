VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmResumenValHilados 
   Caption         =   "Resumen Valorizacion Hilados"
   ClientHeight    =   6240
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10860
   LinkTopic       =   "Form1"
   ScaleHeight     =   6240
   ScaleWidth      =   10860
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   10815
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   1440
         TabIndex        =   2
         Top             =   240
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   23920643
         CurrentDate     =   37987
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   9240
         TabIndex        =   4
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
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   360
         TabIndex        =   3
         Top             =   345
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4785
      Left            =   0
      TabIndex        =   0
      Top             =   840
      Width           =   10845
      _ExtentX        =   19129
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
      ImagePicture1   =   "FrmResumenValHilados.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmResumenValHilados.frx":0352
      Column(2)       =   "FrmResumenValHilados.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmResumenValHilados.frx":04BE
      FormatStyle(2)  =   "FrmResumenValHilados.frx":05F6
      FormatStyle(3)  =   "FrmResumenValHilados.frx":06A6
      FormatStyle(4)  =   "FrmResumenValHilados.frx":075A
      FormatStyle(5)  =   "FrmResumenValHilados.frx":0832
      FormatStyle(6)  =   "FrmResumenValHilados.frx":08EA
      FormatStyle(7)  =   "FrmResumenValHilados.frx":09CA
      FormatStyle(8)  =   "FrmResumenValHilados.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmResumenValHilados.frx":12CE
      PrinterProperties=   "FrmResumenValHilados.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3960
      TabIndex        =   5
      Top             =   5700
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmResumenValHilados.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "FrmResumenValHilados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public sAno As String
Public sMes As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Sub BUSCAR()
 
Dim sFecha As Date, strSQL As String
On Error GoTo hand
  VB.Screen.MousePointer = vbHourglass
  
  sAno = Year(DTAnoMes.Value)
  sMes = Month(DTAnoMes.Value)
  sMes = Right("00" & Trim(sMes), 2)
  
  strSQL = "costos_resumen_costos_hilados_mes_tejeduria '" & sAno & "','" & sMes & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  
  GridEX1.Columns("Cod_Tipooc_tejeduria").Width = 0
  GridEX1.Columns("Tipo").Width = 2000
  GridEX1.Columns("cod_hiltel_tejeduria").Width = 1000
  GridEX1.Columns("Des_HilTel_Tejeduria").Width = 2000
  GridEX1.Columns("Codigo_Antiguo").Width = 1000
  GridEX1.Columns("Kilos_Entregados").Width = 1800
  GridEX1.Columns("Imp_valorizado_soles").Width = 1100
  GridEX1.Columns("Imp_valorizado_dolares").Width = 1100
  
  GridEX1.Columns("cod_hiltel_tejeduria").Caption = "Hilado Tejed."
  GridEX1.Columns("Des_HilTel_Tejeduria").Caption = "Des. Hilado Tejeduria"
  GridEX1.Columns("Kilos_Entregados").Caption = "Kilos"
  GridEX1.Columns("Imp_valorizado_soles").Caption = "Importe Val. Soles"
  GridEX1.Columns("Imp_valorizado_dolares").Caption = "Importe Val. Dol."
  
  VB.Screen.MousePointer = 0
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
BUSCAR
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptValorizacionHilados.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "reporte", GridEX1.ADORecordset, sMes & "/" & sAno
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub

