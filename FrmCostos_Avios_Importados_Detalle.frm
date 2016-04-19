VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmCostos_Avios_Importados_Detalle 
   Caption         =   "Detalle Avios Importados - Item : "
   ClientHeight    =   6675
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10680
   LinkTopic       =   "Detalle Avios Importados x Item"
   ScaleHeight     =   6675
   ScaleWidth      =   10680
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexLista 
      Height          =   6015
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10665
      _ExtentX        =   18812
      _ExtentY        =   10610
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmCostos_Avios_Importados_Detalle.frx":0000
      Column(2)       =   "FrmCostos_Avios_Importados_Detalle.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmCostos_Avios_Importados_Detalle.frx":016C
      FormatStyle(2)  =   "FrmCostos_Avios_Importados_Detalle.frx":02A4
      FormatStyle(3)  =   "FrmCostos_Avios_Importados_Detalle.frx":0354
      FormatStyle(4)  =   "FrmCostos_Avios_Importados_Detalle.frx":0408
      FormatStyle(5)  =   "FrmCostos_Avios_Importados_Detalle.frx":04E0
      FormatStyle(6)  =   "FrmCostos_Avios_Importados_Detalle.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmCostos_Avios_Importados_Detalle.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4200
      TabIndex        =   1
      Top             =   6120
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmCostos_Avios_Importados_Detalle.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "FrmCostos_Avios_Importados_Detalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public vcod_Fabrica As String, Vcod_OrdPro As String, vCod_Item As String

Sub CARGA_GRID()
On Error GoTo errCarga_Grid
strSQL = "exec CT_MUESTRA_COSTO_AVIOS_IMPORTADOS_NP_DETALLE '" & vcod_Fabrica & "','" & Vcod_OrdPro & "','" & vCod_Item & "'"
Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

gexLista.Columns("cod_item").Width = 0
gexLista.Columns("des_item").Width = 0

gexLista.Columns("cod_comb").Width = 650
gexLista.Columns("movimiento").Width = 1300
gexLista.Columns("can_movimiento").Width = 1000
gexLista.Columns("imp_valorizado").Width = 1000
gexLista.Columns("imp_valorizado_dolares").Width = 1000
gexLista.Columns("des_tipmov").Width = 2000
gexLista.Columns("ser_ordcomp_dua").Width = 900
gexLista.Columns("COD_ordcomp_dua").Width = 1200
gexLista.Columns("sec_ordcomp_dua").Width = 900
gexLista.Columns("Num_Importacion").Width = 900
gexLista.Columns("PolizaImportacion").Width = 900
gexLista.Columns("cod_proveedor").Width = 1100
gexLista.Columns("Nombre_Proveedor").Width = 2000

gexLista.Columns("cod_comb").Caption = "Comb"
gexLista.Columns("des_tipmov").Caption = "Tipo Movimiento"

Exit Sub
errCarga_Grid:
    ErrorHandler err, "Carga_Grid"
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptCostos_Avios_Importados_Detalle.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    strSQL = "exec CT_MUESTRA_COSTO_AVIOS_IMPORTADOS_NP_DETALLE '" & vcod_Fabrica & "','" & Vcod_OrdPro & "','" & vCod_Item & "'"
    oo.Run "reporte", strSQL, vcod_Fabrica, Vcod_OrdPro, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte Avios Importados " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub
