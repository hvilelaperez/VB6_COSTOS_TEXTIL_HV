VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmVerDespachosporMes 
   Caption         =   "Despachos Mensuales"
   ClientHeight    =   5220
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10755
   LinkTopic       =   "Form1"
   ScaleHeight     =   5220
   ScaleWidth      =   10755
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   8280
      TabIndex        =   1
      Top             =   4680
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmVerDespachosporMes.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4545
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10725
      _ExtentX        =   18918
      _ExtentY        =   8017
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmVerDespachosporMes.frx":0090
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmVerDespachosporMes.frx":03E2
      Column(2)       =   "FrmVerDespachosporMes.frx":04AA
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmVerDespachosporMes.frx":054E
      FormatStyle(2)  =   "FrmVerDespachosporMes.frx":0686
      FormatStyle(3)  =   "FrmVerDespachosporMes.frx":0736
      FormatStyle(4)  =   "FrmVerDespachosporMes.frx":07EA
      FormatStyle(5)  =   "FrmVerDespachosporMes.frx":08C2
      FormatStyle(6)  =   "FrmVerDespachosporMes.frx":097A
      FormatStyle(7)  =   "FrmVerDespachosporMes.frx":0A5A
      FormatStyle(8)  =   "FrmVerDespachosporMes.frx":0F12
      ImageCount      =   1
      ImagePicture(1) =   "FrmVerDespachosporMes.frx":135E
      PrinterProperties=   "FrmVerDespachosporMes.frx":16B0
   End
End
Attribute VB_Name = "FrmVerDespachosporMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public vCod_Fabrica As String, vCod_OrdPro As String
Dim vFabrica As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Sub CARGA_GRID()
On Error GoTo errCarga

strSQL = "Costos_Ver_Despachos_Mensuales_NP '" & vCod_Fabrica & "','" & vCod_OrdPro & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Ano").Width = 700
GridEX1.Columns("Mes").Width = 600
GridEX1.Columns("Prendas").Width = 900

GridEX1.FrozenColumns = 3

Exit Sub
errCarga:
    ErrorHandler err, "Carga_Grid"
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String

    vFabrica = DevuelveCampo("SELECT NOM_FABRICA FRoM TG_FABRICA WHERE COD_FABRICA ='" & vCod_Fabrica & "'", cCONNECT)
    strSQL = "Costos_Ver_Despachos_Mensuales_NP '" & vCod_Fabrica & "','" & vCod_OrdPro & "'"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptDespachosMensuales_x_NP.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "reporte", vFabrica, vCod_OrdPro, strSQL, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub
