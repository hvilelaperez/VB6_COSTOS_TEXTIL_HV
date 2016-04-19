VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmPrecioListaHilado 
   Caption         =   "Precios Lista Hilados ( Expresado en USD)"
   ClientHeight    =   6255
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11940
   LinkTopic       =   "Form1"
   ScaleHeight     =   6255
   ScaleWidth      =   11940
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   5505
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11925
      _ExtentX        =   21034
      _ExtentY        =   9710
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmPrecioListaHilado.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmPrecioListaHilado.frx":0352
      Column(2)       =   "frmPrecioListaHilado.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmPrecioListaHilado.frx":04BE
      FormatStyle(2)  =   "frmPrecioListaHilado.frx":05F6
      FormatStyle(3)  =   "frmPrecioListaHilado.frx":06A6
      FormatStyle(4)  =   "frmPrecioListaHilado.frx":075A
      FormatStyle(5)  =   "frmPrecioListaHilado.frx":0832
      FormatStyle(6)  =   "frmPrecioListaHilado.frx":08EA
      FormatStyle(7)  =   "frmPrecioListaHilado.frx":09CA
      FormatStyle(8)  =   "frmPrecioListaHilado.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmPrecioListaHilado.frx":12CE
      PrinterProperties=   "frmPrecioListaHilado.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   120
      TabIndex        =   1
      Top             =   5640
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmPrecioListaHilado.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   -120
      Top             =   6600
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmPrecioListaHilado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Public strSQL As String
Public i As Long
 
Sub Buscar()
 
Dim sFecha As Date, strSQL As String
On Error GoTo hand
 
  VB.Screen.MousePointer = vbHourglass
  strSQL = "costos_precios_hilados_mercado_produccion "
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  configura_grid
  VB.Screen.MousePointer = 0
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub

Private Sub Form_Load()
Buscar
End Sub


Sub configura_grid()
GridEX1.Columns("Codigo").Width = 1000
GridEX1.Columns("nombre").Width = 5000
GridEX1.Columns("mercado").Width = 1000
GridEX1.Columns("Produccion").Width = 1000
GridEX1.Columns("Cod_Usuario_Actualizo_Precio").Width = 1500
GridEX1.Columns("Fec_Actualizacion_Precio").Width = 1000
GridEX1.Columns("Cod_Hilado_Estructurado").Width = 1000

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo hand
 
Select Case ActionName
Case "ADICIONAR"
 
Case "MODIFICAR"
If GridEX1.RowCount = 0 Then Exit Sub
frmPrecioListaHiladoADD.Caption = "Actualiza Precio del Hilado: " & Trim(GridEX1.Value(GridEX1.Columns("codigo").Index))
frmPrecioListaHiladoADD.sCodigo = GridEX1.Value(GridEX1.Columns("codigo").Index)
frmPrecioListaHiladoADD.txtproduccion = Format(GridEX1.Value(GridEX1.Columns("Produccion").Index), "#,##0.00")
frmPrecioListaHiladoADD.txtmercado = Format(GridEX1.Value(GridEX1.Columns("mercado").Index), "#,##0.00")
frmPrecioListaHiladoADD.Show 1
Set frmPrecioListaHiladoADD = Nothing
Buscar
GridEX1.RowSelected(i) = True
Case "SALIR"
  Unload Me
End Select
 
Exit Sub
Resume
hand:
    ErrorHandler err, ActionName

End Sub


Private Sub GridEX1_Click()
 i = GridEX1.Row
End Sub

