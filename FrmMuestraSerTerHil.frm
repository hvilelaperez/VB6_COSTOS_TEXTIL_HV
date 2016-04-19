VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmMuestraSerTerHil 
   Caption         =   "Servicio Terceros - Hilanderia"
   ClientHeight    =   8460
   ClientLeft      =   150
   ClientTop       =   735
   ClientWidth     =   13170
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8460
   ScaleWidth      =   13170
   Begin VB.Frame Ç 
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   13095
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   9240
         TabIndex        =   1
         Top             =   135
         Width           =   3735
         _ExtentX        =   6588
         _ExtentY        =   900
         Custom          =   $"FrmMuestraSerTerHil.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker txtFec_Ini 
         Height          =   330
         Left            =   960
         TabIndex        =   2
         Top             =   285
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   16449537
         CurrentDate     =   37987
      End
      Begin MSComCtl2.DTPicker txtFecFin 
         Height          =   330
         Left            =   3480
         TabIndex        =   5
         Top             =   285
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   16449537
         CurrentDate     =   37987
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Hasta :"
         Height          =   195
         Left            =   2640
         TabIndex        =   6
         Top             =   353
         Width           =   510
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Desde :"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Width           =   555
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   7545
      Left            =   0
      TabIndex        =   4
      Top             =   840
      Width           =   13125
      _ExtentX        =   23151
      _ExtentY        =   13309
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmMuestraSerTerHil.frx":00D5
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmMuestraSerTerHil.frx":0427
      Column(2)       =   "FrmMuestraSerTerHil.frx":04EF
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmMuestraSerTerHil.frx":0593
      FormatStyle(2)  =   "FrmMuestraSerTerHil.frx":06CB
      FormatStyle(3)  =   "FrmMuestraSerTerHil.frx":077B
      FormatStyle(4)  =   "FrmMuestraSerTerHil.frx":082F
      FormatStyle(5)  =   "FrmMuestraSerTerHil.frx":0907
      FormatStyle(6)  =   "FrmMuestraSerTerHil.frx":09BF
      FormatStyle(7)  =   "FrmMuestraSerTerHil.frx":0A9F
      FormatStyle(8)  =   "FrmMuestraSerTerHil.frx":0F57
      ImageCount      =   1
      ImagePicture(1) =   "FrmMuestraSerTerHil.frx":13A3
      PrinterProperties=   "FrmMuestraSerTerHil.frx":16F5
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6480
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmMuestraSerTerHil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub Form_Load()
txtFec_Ini = Date - 30
txtFecFin = Date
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
Select Case ActionName
Case "BUSCAR"
  Call CARGA_GRID
Case "IMPRIMIR"
  Reporte
Case "SALIR"
  Unload Me
End Select

End Sub


Sub CARGA_GRID()

Dim oGroup As GridEX20.JSGroup

strSQL = "HILADO_2004..Hi_Muestra_Servicio_Tercero '" & txtFec_Ini & "','" & txtFecFin & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("tipo").Visible = False
Set oGroup = GridEX1.Groups.Add(GridEX1.Columns("Tipo").Index, jgexSortAscending)
'GridEX1.Columns("Origen").Width = 0
'GridEX1.Columns("nom_cliente").Width = 3100
'GridEX1.Columns("tipo").Width = 1900
'GridEX1.Columns("caracteristica").Width = 2000
MuestraSubTotales


End Sub

Private Sub MuestraSubTotales()
Dim colTemp As JSColumn

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("Tipo_Servicio")
colTemp.AggregateFunction = jgexAggregateNone
colTemp.TotalRowPrefix = "SUB TOTAL "

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("Ingresado_kg")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("Peso_Guia")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("Importe_Soles")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

End Sub


Sub Reporte()
On Error GoTo errReporte
Dim oo As Object, Cadena, Periodo As String
Dim sEmpresa As String

sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\RptServicioTercerosHil.xlt"
oo.Visible = True
oo.DisplayAlerts = False
oo.Run "reporte", GridEX1.ADORecordset, " DESDE EL " & txtFec_Ini & " HASTA EL " & txtFecFin, sEmpresa
Set oo = Nothing

Exit Sub
errReporte:
    ErrorHandler err, "Reporte"
End Sub
