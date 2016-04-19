VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmVerOps_x_Cerrar 
   Caption         =   "Ops por Cerrar"
   ClientHeight    =   5505
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12105
   LinkTopic       =   "Form1"
   ScaleHeight     =   5505
   ScaleWidth      =   12105
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   4905
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12075
      _ExtentX        =   21299
      _ExtentY        =   8652
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmVerOps_x_Cerrar.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmVerOps_x_Cerrar.frx":0352
      Column(2)       =   "FrmVerOps_x_Cerrar.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmVerOps_x_Cerrar.frx":04BE
      FormatStyle(2)  =   "FrmVerOps_x_Cerrar.frx":05F6
      FormatStyle(3)  =   "FrmVerOps_x_Cerrar.frx":06A6
      FormatStyle(4)  =   "FrmVerOps_x_Cerrar.frx":075A
      FormatStyle(5)  =   "FrmVerOps_x_Cerrar.frx":0832
      FormatStyle(6)  =   "FrmVerOps_x_Cerrar.frx":08EA
      FormatStyle(7)  =   "FrmVerOps_x_Cerrar.frx":09CA
      FormatStyle(8)  =   "FrmVerOps_x_Cerrar.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmVerOps_x_Cerrar.frx":12CE
      PrinterProperties=   "FrmVerOps_x_Cerrar.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   9600
      TabIndex        =   1
      Top             =   4965
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmVerOps_x_Cerrar.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "FrmVerOps_x_Cerrar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public vCod_Fabrica As String, vCod_OrdPro As String
Dim vFabrica As String

Private Sub Form_Load()
Dim sSeguridad As String
    
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    FunctButt1.FunctionsUser = sSeguridad
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "CERRAR"
    Call Cerrar_OP
Case "SALIR"
    Unload Me
End Select
End Sub

Sub CARGA_GRID()
On Error GoTo errCarga

strSQL = "Costos_PO_con_despachos_por_cerrar"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Cod_Cliente").Width = 0
GridEX1.Columns("Nom_Cliente").Width = 1700
GridEX1.Columns("PO").Width = 1000
GridEX1.Columns("Estilo_Cliente").Width = 1000
GridEX1.Columns("Cod_LotPurOrd").Width = 0
GridEX1.Columns("Destino").Width = 1600

GridEX1.Columns("Fec_DespachoAct").Width = 1500
GridEX1.Columns("Prendas_Requeridas").Width = 1600
GridEX1.Columns("Prendas_Despachadas").Width = 1750
GridEX1.Columns("Fec_DespachoReal").Width = 1500
GridEX1.Columns("Flg_Status").Width = 0

Exit Sub
errCarga:
    ErrorHandler err, "Carga_Grid"
End Sub

'Sub Reporte()
'On Error GoTo ErrorImpresion
'Dim oo As Object, lvSql As String
'
'    vFabrica = DevuelveCampo("SELECT NOM_FABRICA FRoM TG_FABRICA WHERE COD_FABRICA ='" & vCod_Fabrica & "'", cCONNECT)
'    strSQL = "Costos_PO_con_despachos_por_cerrar"
'
'    Set oo = CreateObject("excel.application")
'    oo.Workbooks.Open vRuta & "\RptDespachosMensuales_x_NP.xlt"
'    oo.Visible = True
'    oo.DisplayAlerts = False
'
'    oo.Run "reporte", vFabrica, vCod_OrdPro, strSQL, cCONNECT
'    Set oo = Nothing
'    Exit Sub
'ErrorImpresion:
'    Set oo = Nothing
'    ErrorHandler err, "Reporte"
'End Sub

Sub Cerrar_OP()
Dim vMensaje As Variant
On Error GoTo errCerrar

vMensaje = MsgBox("¿Esta seguro de cerrar la OP?", vbYesNo)
If vMensaje = vbNo Then Exit Sub

strSQL = "Costos_Cerrar_PO '" & GridEX1.Value(GridEX1.Columns("Cod_Cliente").Index) & "','" & GridEX1.Value(GridEX1.Columns("po").Index) & "','" & GridEX1.Value(GridEX1.Columns("cod_LotPurOrd").Index) & "','" & GridEX1.Value(GridEX1.Columns("Estilo_Cliente").Index) & "'"
ExecuteCommandSQL cCONNECT, strSQL

Call CARGA_GRID

Exit Sub
errCerrar:
    MsgBox err.Description, vbCritical, "Cerrar OP"
End Sub
