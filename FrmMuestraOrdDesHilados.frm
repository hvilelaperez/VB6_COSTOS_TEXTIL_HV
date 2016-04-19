VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmMuestraOrdDesHilados 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Pedidos Despachados Hilanderia"
   ClientHeight    =   7665
   ClientLeft      =   285
   ClientTop       =   1935
   ClientWidth     =   15045
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   7665
   ScaleWidth      =   15045
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   14775
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   13440
         TabIndex        =   2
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
      Begin MSComCtl2.DTPicker dtpFecIni 
         Height          =   330
         Left            =   1080
         TabIndex        =   0
         Top             =   225
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   582
         _Version        =   393216
         Format          =   16777219
         CurrentDate     =   37987
      End
      Begin MSComCtl2.DTPicker dtpFecFin 
         Height          =   330
         Left            =   4320
         TabIndex        =   1
         Top             =   240
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   582
         _Version        =   393216
         Format          =   16777219
         CurrentDate     =   37987
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Hasta :"
         Height          =   195
         Left            =   3720
         TabIndex        =   7
         Top             =   315
         Width           =   510
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Desde :"
         Height          =   195
         Left            =   360
         TabIndex        =   6
         Top             =   300
         Width           =   555
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6120
      Left            =   0
      TabIndex        =   3
      Top             =   720
      Width           =   14805
      _ExtentX        =   26114
      _ExtentY        =   10795
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmMuestraOrdDesHilados.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmMuestraOrdDesHilados.frx":0352
      Column(2)       =   "FrmMuestraOrdDesHilados.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmMuestraOrdDesHilados.frx":04BE
      FormatStyle(2)  =   "FrmMuestraOrdDesHilados.frx":05F6
      FormatStyle(3)  =   "FrmMuestraOrdDesHilados.frx":06A6
      FormatStyle(4)  =   "FrmMuestraOrdDesHilados.frx":075A
      FormatStyle(5)  =   "FrmMuestraOrdDesHilados.frx":0832
      FormatStyle(6)  =   "FrmMuestraOrdDesHilados.frx":08EA
      FormatStyle(7)  =   "FrmMuestraOrdDesHilados.frx":09CA
      FormatStyle(8)  =   "FrmMuestraOrdDesHilados.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmMuestraOrdDesHilados.frx":12CE
      PrinterProperties=   "FrmMuestraOrdDesHilados.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   6360
      TabIndex        =   4
      Top             =   7080
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmMuestraOrdDesHilados.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6840
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmMuestraOrdDesHilados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public TipoAdd As String
Dim sCod_Almacen, sDes_Almacen As String
 
Private Sub Form_Load()
    dtpFecIni.Value = "01/" & Trim(CStr(Month(Date))) & "/" & Trim(CStr(Year(Date)))
    dtpFecFin.Value = Date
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
Case "SALIR"
  Unload Me
End Select
 
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\rptDespachosHiladosHilanderia.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", GridEX1.ADORecordset
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub

 
Sub BUSCAR()
 
Dim sFecha As Date, strSQL As String
On Error GoTo hand
 
  VB.Screen.MousePointer = vbHourglass
  'strSQL = "HILADO_2004..reporte_despachos_por_pedido '" & dtpFecIni & "','" & dtpFecFin & "'"
  strSQL = "HIL_hilado_servicio_Tejeduria_Despachos_Fecha '" & dtpFecIni & "','" & dtpFecFin & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  COFIGURA_GRID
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

Sub COFIGURA_GRID()
Dim fmtCon As JSFmtCondition

'  GridEX1.Columns("Nro_Pedido").Width = 1050
'  GridEX1.Columns("Nro_Pedido").Caption = "Nro_Pedido"
'  GridEX1.Columns("Nom_Cliente").Width = 1500
'  GridEX1.Columns("Nom_Cliente").Caption = "Nom_Cliente"
'  GridEX1.Columns("Nro_Guia").Width = 1200
'  GridEX1.Columns("Nro_Guia").Caption = "Nro_Guia"
'  GridEX1.Columns("Nro_Parte").Width = 1080
'  GridEX1.Columns("Nro_Parte").Caption = "Nro_Parte"
'  GridEX1.Columns("Fecha").Width = 990
'  GridEX1.Columns("Fecha").Caption = "Fecha"
'  GridEX1.Columns("Cod_Hilado").Width = 1215
'  GridEX1.Columns("Cod_Hilado").Caption = "Cod_Hilado"
'  GridEX1.Columns("Cod_Articulo").Width = 1080
'  GridEX1.Columns("Cod_Articulo").Caption = "Cod_Articulo"
'  GridEX1.Columns("Des_Hilo").Width = 1500
'  GridEX1.Columns("Des_Hilo").Caption = "Des_Hilo"
'  GridEX1.Columns("Cant_Unidades").Width = 1215
'  GridEX1.Columns("Cant_Unidades").Caption = "Cant_Unidades"
'  GridEX1.Columns("Can_Kilos").Width = 840
'  GridEX1.Columns("Can_Kilos").Caption = "Can_Kilos"
'  GridEX1.Columns("Can_Conos").Width = 975
'  GridEX1.Columns("Can_Conos").Caption = "Can_Conos"
'  GridEX1.Columns("Estatus").Width = 1035
'  GridEX1.Columns("Estatus").Caption = "Estatus"
  
  GridEX1.Columns("orden").Visible = False
  
'  Set fmtCon = GridEX1.FmtConditions.Add(GridEX1.Columns("orden").Index, jgexEqual, "1")
'  fmtCon.FormatStyle.BackColor = &HC0FFFF
'  Set fmtCon = GridEX1.FmtConditions.Add(GridEX1.Columns("orden").Index, jgexEqual, "2")
'  fmtCon.FormatStyle.BackColor = &HFFFFC0

End Sub
