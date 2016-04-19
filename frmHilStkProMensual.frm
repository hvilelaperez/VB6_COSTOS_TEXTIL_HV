VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmHilStkProMensual 
   Caption         =   "Hilanderia Stocks en Proceso Mensual "
   ClientHeight    =   5175
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12060
   LinkTopic       =   "Form1"
   ScaleHeight     =   5175
   ScaleWidth      =   12060
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Salir"
      Height          =   615
      Left            =   10440
      TabIndex        =   1
      Top             =   4440
      Width           =   1455
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3945
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   11835
      _ExtentX        =   20876
      _ExtentY        =   6959
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmHilStkProMensual.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmHilStkProMensual.frx":0352
      Column(2)       =   "frmHilStkProMensual.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmHilStkProMensual.frx":04BE
      FormatStyle(2)  =   "frmHilStkProMensual.frx":05F6
      FormatStyle(3)  =   "frmHilStkProMensual.frx":06A6
      FormatStyle(4)  =   "frmHilStkProMensual.frx":075A
      FormatStyle(5)  =   "frmHilStkProMensual.frx":0832
      FormatStyle(6)  =   "frmHilStkProMensual.frx":08EA
      FormatStyle(7)  =   "frmHilStkProMensual.frx":09CA
      FormatStyle(8)  =   "frmHilStkProMensual.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmHilStkProMensual.frx":12CE
      PrinterProperties=   "frmHilStkProMensual.frx":1620
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   360
      Top             =   4320
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmHilStkProMensual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public strSQL As String
Public sMes As String
Dim i As Long

Sub CARGA_GRID()
On Error GoTo errCarga

Dim i As Long
strSQL = "SELECT ano,tipo,enero,febrero,marzo,abril,mayo ,junio,julio,agosto,setiembre,octubre,noviembre,diciembre FROM Hi_Stocks_en_produccion_mensual"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

 

GridEX1.Columns("tipo").Width = 500
GridEX1.Columns("ano").Width = 500

For i = 3 To GridEX1.Columns.Count
GridEX1.Columns(i).Width = 1000
Next



GridEX1.FrozenColumns = 2

Exit Sub
errCarga:
    ErrorHandler err, "Carga_Grid"
End Sub

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Form_Load()
CARGA_GRID
End Sub




Private Sub GridEX1_DblClick()
Dim sPosCol As Integer

If Trim(GridEX1.Columns(GridEX1.Col).Key) = "enero" Then
sMes = "01"

ElseIf Trim(GridEX1.Columns(GridEX1.Col).Key) = "febrero" Then
sMes = "02"

ElseIf Trim(GridEX1.Columns(GridEX1.Col).Key) = "marzo" Then
sMes = "03"

ElseIf Trim(GridEX1.Columns(GridEX1.Col).Key) = "abril" Then
sMes = "04"

ElseIf Trim(GridEX1.Columns(GridEX1.Col).Key) = "mayo" Then
sMes = "05"

ElseIf Trim(GridEX1.Columns(GridEX1.Col).Key) = "junio" Then
sMes = "06"

ElseIf Trim(GridEX1.Columns(GridEX1.Col).Key) = "julio" Then
sMes = "07"

ElseIf Trim(GridEX1.Columns(GridEX1.Col).Key) = "agosto" Then
sMes = "08"

ElseIf Trim(GridEX1.Columns(GridEX1.Col).Key) = "setiembre" Then
sMes = "09"

ElseIf Trim(GridEX1.Columns(GridEX1.Col).Key) = "octubre" Then
sMes = "10"

ElseIf Trim(GridEX1.Columns(GridEX1.Col).Key) = "noviembre" Then
sMes = "11"

ElseIf Trim(GridEX1.Columns(GridEX1.Col).Key) = "diciembre" Then
sMes = "12"

End If

i = GridEX1.Row


frmActualizaStkProd.sANo = Trim$(GridEX1.Value(GridEX1.Columns("ano").Index))
frmActualizaStkProd.sTipo = Trim(GridEX1.Value(GridEX1.Columns("tipo").Index))
frmActualizaStkProd.sMes = sMes
sPosCol = Trim(GridEX1.Columns(GridEX1.Col).Index)
frmActualizaStkProd.txtmes.Text = GridEX1.Value(sPosCol)

If Trim(GridEX1.Columns(GridEX1.Col).Key) <> "ano" Then
frmActualizaStkProd.Show 1
CARGA_GRID
GridEX1.RowSelected(i) = True
End If


Set frmActualizaStkProd = Nothing

End Sub




Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)

If GridEX1.Columns("ano").Index = ColIndex Then
Cancel = True

End If

End Sub

