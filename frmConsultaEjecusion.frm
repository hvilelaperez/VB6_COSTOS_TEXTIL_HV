VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmConsultaEjecusion 
   Caption         =   "Consulta Ejecusión de Procesos"
   ClientHeight    =   4545
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9165
   LinkTopic       =   "Form1"
   ScaleHeight     =   4545
   ScaleWidth      =   9165
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   3945
      Left            =   105
      TabIndex        =   0
      Top             =   0
      Width           =   8955
      _ExtentX        =   15796
      _ExtentY        =   6959
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmConsultaEjecusion.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmConsultaEjecusion.frx":0352
      Column(2)       =   "frmConsultaEjecusion.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmConsultaEjecusion.frx":04BE
      FormatStyle(2)  =   "frmConsultaEjecusion.frx":05F6
      FormatStyle(3)  =   "frmConsultaEjecusion.frx":06A6
      FormatStyle(4)  =   "frmConsultaEjecusion.frx":075A
      FormatStyle(5)  =   "frmConsultaEjecusion.frx":0832
      FormatStyle(6)  =   "frmConsultaEjecusion.frx":08EA
      FormatStyle(7)  =   "frmConsultaEjecusion.frx":09CA
      FormatStyle(8)  =   "frmConsultaEjecusion.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmConsultaEjecusion.frx":12CE
      PrinterProperties=   "frmConsultaEjecusion.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   7920
      TabIndex        =   1
      Top             =   3960
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~1~~0~Falso~Falso~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmConsultaEjecusion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sano As String, smes As String
Dim strSQL As String
Dim vFabrica As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName

Case "SALIR"
    Unload Me
End Select
End Sub

Sub CARGA_GRID()
On Error GoTo errCarga

strSQL = "costos_ver_etapas_proceso_costeo '" & sano & "','" & smes & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Cod_Etapa").Width = 0
GridEX1.Columns("Ano").Width = 800
GridEX1.Columns("DESCRIPCION").Width = 3000
GridEX1.Columns("Mes").Width = 600
GridEX1.Columns("Fec_Creacion").Width = 2300
GridEX1.Columns("Cod_Usuario").Width = 2000

GridEX1.FrozenColumns = 3

Exit Sub
errCarga:
    ErrorHandler err, "Carga_Grid"
End Sub
