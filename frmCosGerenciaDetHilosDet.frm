VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmCosGerenciaDetHilosDet 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6495
   ClientLeft      =   750
   ClientTop       =   945
   ClientWidth     =   10125
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6495
   ScaleWidth      =   10125
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3960
      TabIndex        =   1
      Top             =   5880
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmCosGerenciaDetHilosDet.frx":0000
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
      ImageCount      =   1
      ImagePicture1   =   "frmCosGerenciaDetHilosDet.frx":0090
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmCosGerenciaDetHilosDet.frx":03E2
      Column(2)       =   "frmCosGerenciaDetHilosDet.frx":04AA
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmCosGerenciaDetHilosDet.frx":054E
      FormatStyle(2)  =   "frmCosGerenciaDetHilosDet.frx":0686
      FormatStyle(3)  =   "frmCosGerenciaDetHilosDet.frx":0736
      FormatStyle(4)  =   "frmCosGerenciaDetHilosDet.frx":07EA
      FormatStyle(5)  =   "frmCosGerenciaDetHilosDet.frx":08C2
      FormatStyle(6)  =   "frmCosGerenciaDetHilosDet.frx":097A
      FormatStyle(7)  =   "frmCosGerenciaDetHilosDet.frx":0A5A
      FormatStyle(8)  =   "frmCosGerenciaDetHilosDet.frx":0F12
      ImageCount      =   1
      ImagePicture(1) =   "frmCosGerenciaDetHilosDet.frx":135E
      PrinterProperties=   "frmCosGerenciaDetHilosDet.frx":16B0
   End
End
Attribute VB_Name = "frmCosGerenciaDetHilosDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String, lfHilanderia As Boolean, strGlosa As String

Public Function BUSCAR() As Boolean
On Error GoTo errores
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'GridEX1.FrozenColumns = 3

Exit Function
errores:
    errores err.Number
End Function

Sub Reporte()

On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String, rs As Recordset, lvRuta As String

  If GridEX1.RowCount = 0 Then Exit Sub

  Set oo = CreateObject("excel.application")
  oo.Workbooks.Open vRuta & "\rptHilosDespachosHilanderiaDet.XLT"
  
  oo.Visible = True
  oo.DisplayAlerts = False
  oo.Run "Reporte", GridEX1.ADORecordset, Me.Caption, strGlosa
  Set oo = Nothing
    
  
 Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte Hilados " & err.Description, vbCritical, "Impresion"
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case Is = "IMPRIMIR"
  Reporte
Case Is = "SALIR"
  Unload Me
End Select
End Sub

