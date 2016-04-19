VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmMuestraDetIngTelCruda 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6495
   ClientLeft      =   600
   ClientTop       =   1770
   ClientWidth     =   10125
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6495
   ScaleWidth      =   10125
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4200
      TabIndex        =   1
      Top             =   5880
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmMuestraDetIngTelCruda.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5655
      Left            =   120
      TabIndex        =   0
      Top             =   45
      Width           =   9930
      _ExtentX        =   17515
      _ExtentY        =   9975
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmMuestraDetIngTelCruda.frx":0095
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmMuestraDetIngTelCruda.frx":03E7
      Column(2)       =   "frmMuestraDetIngTelCruda.frx":04AF
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmMuestraDetIngTelCruda.frx":0553
      FormatStyle(2)  =   "frmMuestraDetIngTelCruda.frx":068B
      FormatStyle(3)  =   "frmMuestraDetIngTelCruda.frx":073B
      FormatStyle(4)  =   "frmMuestraDetIngTelCruda.frx":07EF
      FormatStyle(5)  =   "frmMuestraDetIngTelCruda.frx":08C7
      FormatStyle(6)  =   "frmMuestraDetIngTelCruda.frx":097F
      FormatStyle(7)  =   "frmMuestraDetIngTelCruda.frx":0A5F
      FormatStyle(8)  =   "frmMuestraDetIngTelCruda.frx":0F17
      ImageCount      =   1
      ImagePicture(1) =   "frmMuestraDetIngTelCruda.frx":1363
      PrinterProperties=   "frmMuestraDetIngTelCruda.frx":16B5
   End
End
Attribute VB_Name = "frmMuestraDetIngTelCruda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String, lvCodAlmace As String, lvCodTelaCruda As String

Public Function BUSCAR() As Boolean
On Error GoTo errores
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'GridEX1.FrozenColumns = 3

Exit Function
errores:
    errores err.Number
End Function

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case Is = "DETALLE"
  Load frmMuestraDeHilosOt
  frmMuestraDeHilosOt.Caption = "Detalle Valor Rollos "
  frmMuestraDeHilosOt.strSQL = "COSTOS_DETALLE_VALOR_ROLLOS_POR_NUMERO '" & GridEX1.Value(GridEX1.Columns("cod_almacen_origen").Index) & "','" & GridEX1.Value(GridEX1.Columns("fecha_despacho_tejeduria").Index) & "','" & GridEX1.Value(GridEX1.Columns("num_movstk_origen").Index) & "','" & GridEX1.Value(GridEX1.Columns("num_despacho").Index) & "'"
  frmMuestraDeHilosOt.BUSCAR
  frmMuestraDeHilosOt.Show vbModal
Case Is = "SALIR"
  Unload Me
End Select
End Sub

