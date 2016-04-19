VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmMuestraDetCosTinto 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   2640
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   5820
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   2640
   ScaleWidth      =   5820
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2160
      TabIndex        =   1
      Top             =   1920
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Cerrar~0~0~1~~0~Falso~Falso~&Cerrar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   1695
      Left            =   120
      TabIndex        =   0
      Top             =   45
      Width           =   5610
      _ExtentX        =   9895
      _ExtentY        =   2990
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmMuestraDetCosTinto.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmMuestraDetCosTinto.frx":0352
      Column(2)       =   "frmMuestraDetCosTinto.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmMuestraDetCosTinto.frx":04BE
      FormatStyle(2)  =   "frmMuestraDetCosTinto.frx":05F6
      FormatStyle(3)  =   "frmMuestraDetCosTinto.frx":06A6
      FormatStyle(4)  =   "frmMuestraDetCosTinto.frx":075A
      FormatStyle(5)  =   "frmMuestraDetCosTinto.frx":0832
      FormatStyle(6)  =   "frmMuestraDetCosTinto.frx":08EA
      FormatStyle(7)  =   "frmMuestraDetCosTinto.frx":09CA
      FormatStyle(8)  =   "frmMuestraDetCosTinto.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmMuestraDetCosTinto.frx":12CE
      PrinterProperties=   "frmMuestraDetCosTinto.frx":1620
   End
End
Attribute VB_Name = "frmMuestraDetCosTinto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String, lvOrdTrab As String, lvCodTela As String, lvCod_Comb As String, lvCod_Talla As String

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
Case Is = "SALIR"
  Unload Me
End Select
End Sub

Private Sub GridEX1_DblClick()
  If GridEX1.RowCount = 0 Then Exit Sub
  Load frmMuestraGeneral
  frmMuestraGeneral.Caption = "Detalle Costos Tintoreria Otros"
  frmMuestraGeneral.strSQL = "costos_muestra_detalles_costos_otros '" & lvOrdTrab & "','" & lvCodTela & "','" & lvCod_Comb & "','" & lvCod_Talla & "'"
  frmMuestraGeneral.BUSCAR
  frmMuestraGeneral.Show vbModal
End Sub
