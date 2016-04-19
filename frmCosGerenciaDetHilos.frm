VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmCosGerenciaDetHilos 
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
      Left            =   3120
      TabIndex        =   1
      Top             =   5880
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmCosGerenciaDetHilos.frx":0000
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
      ImagePicture1   =   "frmCosGerenciaDetHilos.frx":00E3
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmCosGerenciaDetHilos.frx":0435
      Column(2)       =   "frmCosGerenciaDetHilos.frx":04FD
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmCosGerenciaDetHilos.frx":05A1
      FormatStyle(2)  =   "frmCosGerenciaDetHilos.frx":06D9
      FormatStyle(3)  =   "frmCosGerenciaDetHilos.frx":0789
      FormatStyle(4)  =   "frmCosGerenciaDetHilos.frx":083D
      FormatStyle(5)  =   "frmCosGerenciaDetHilos.frx":0915
      FormatStyle(6)  =   "frmCosGerenciaDetHilos.frx":09CD
      FormatStyle(7)  =   "frmCosGerenciaDetHilos.frx":0AAD
      FormatStyle(8)  =   "frmCosGerenciaDetHilos.frx":0F65
      ImageCount      =   1
      ImagePicture(1) =   "frmCosGerenciaDetHilos.frx":13B1
      PrinterProperties=   "frmCosGerenciaDetHilos.frx":1703
   End
End
Attribute VB_Name = "frmCosGerenciaDetHilos"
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
  If lfHilanderia Then
    oo.Workbooks.Open vRuta & "\rptHilosDespachosHilanderia.XLT"
  Else
    oo.Workbooks.Open vRuta & "\rptHilosDespachosProduccion.XLT"
  End If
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
Case Is = "VERDETALLE"
  If Not lfHilanderia Then Exit Sub
  If GridEX1.RowCount = 0 Then Exit Sub
  With frmCosGerenciaDetHilosDet
    Load frmCosGerenciaDetHilosDet
    .Caption = Me.Caption
    .strSQL = strSQL & ",'D','" & GridEX1.Value(GridEX1.Columns("Cod_Hilado").Index) & "','" & GridEX1.Value(GridEX1.Columns("Lote").Index) & "','" & GridEX1.Value(GridEX1.Columns("Ser_OrdComp").Index) & "','" & GridEX1.Value(GridEX1.Columns("Cod_Ordcomp").Index) & "','" & GridEX1.Value(GridEX1.Columns("Proveedor").Index) & "','" & GridEX1.Value(GridEX1.Columns("Cliente").Index) & "'"
    .strGlosa = strGlosa
    .BUSCAR
    .Show vbModal
  End With
  Set frmCosGerenciaDetHilosDet = Nothing
Case Is = "SALIR"
  Unload Me
End Select

End Sub
