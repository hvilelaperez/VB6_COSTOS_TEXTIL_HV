VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmErroresValorizacion 
   Caption         =   "Errores Valorizacion"
   ClientHeight    =   6165
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10740
   LinkTopic       =   "Form1"
   ScaleHeight     =   6165
   ScaleWidth      =   10740
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4080
      TabIndex        =   4
      Top             =   5640
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmErroresValorizacion.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Enabled         =   0   'False
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10695
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   2280
         TabIndex        =   1
         Top             =   180
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "MM / yyyy"
         Format          =   23986179
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   840
         TabIndex        =   2
         Top             =   285
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4875
      Left            =   0
      TabIndex        =   3
      Top             =   720
      Width           =   10725
      _ExtentX        =   18918
      _ExtentY        =   8599
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmErroresValorizacion.frx":0090
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmErroresValorizacion.frx":03E2
      Column(2)       =   "FrmErroresValorizacion.frx":04AA
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmErroresValorizacion.frx":054E
      FormatStyle(2)  =   "FrmErroresValorizacion.frx":0686
      FormatStyle(3)  =   "FrmErroresValorizacion.frx":0736
      FormatStyle(4)  =   "FrmErroresValorizacion.frx":07EA
      FormatStyle(5)  =   "FrmErroresValorizacion.frx":08C2
      FormatStyle(6)  =   "FrmErroresValorizacion.frx":097A
      FormatStyle(7)  =   "FrmErroresValorizacion.frx":0A5A
      FormatStyle(8)  =   "FrmErroresValorizacion.frx":0F12
      ImageCount      =   1
      ImagePicture(1) =   "FrmErroresValorizacion.frx":135E
      PrinterProperties=   "FrmErroresValorizacion.frx":16B0
   End
End
Attribute VB_Name = "FrmErroresValorizacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sAno, sMes As String
Dim strSQL As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Sub CARGA_GRID()
strSQL = "COSTOS_TEJEDURIA_ERRORES_VALORIZACION_OTS '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("OT").Width = 900
GridEX1.Columns("Fec_Liquidacion").Width = 1200
GridEX1.Columns("Tela").Width = 1000
GridEX1.Columns("Nombre_Tela").Width = 2200
GridEX1.Columns("Cliente").Width = 2200
GridEX1.Columns("Tipo").Width = 800
GridEX1.Columns("Caracteristica").Width = 1800
GridEX1.Columns("Kilos").Width = 900
GridEX1.Columns("Observacion").Width = 1800
End Sub

Sub Reporte()
On Error GoTo errReporte
Dim oo As Object, Cadena, Periodo As String

Cadena = "COSTOS_TEJEDURIA_ERRORES_VALORIZACION_OTS '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
Periodo = Year(DTAnoMes) & " - " & Format(Month(DTAnoMes), "00")

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Errores_Valorizacion.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Cadena, Periodo, cCONNECT
    Set oo = Nothing

Exit Sub
errReporte:
    ErrorHandler Err, "Reporte"
End Sub
