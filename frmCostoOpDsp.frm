VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmCostoOpDsp 
   Caption         =   "Costos O/Ps Despachadas"
   ClientHeight    =   7635
   ClientLeft      =   2055
   ClientTop       =   2040
   ClientWidth     =   11370
   LinkTopic       =   "Form1"
   ScaleHeight     =   7635
   ScaleWidth      =   11370
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4440
      TabIndex        =   4
      Top             =   7020
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmCostoOpDsp.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX gexCostoDsp 
      Height          =   5775
      Left            =   60
      TabIndex        =   3
      Top             =   1155
      Width           =   11265
      _ExtentX        =   19870
      _ExtentY        =   10186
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
      Column(1)       =   "frmCostoOpDsp.frx":0090
      Column(2)       =   "frmCostoOpDsp.frx":0158
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmCostoOpDsp.frx":01FC
      FormatStyle(2)  =   "frmCostoOpDsp.frx":0334
      FormatStyle(3)  =   "frmCostoOpDsp.frx":03E4
      FormatStyle(4)  =   "frmCostoOpDsp.frx":0498
      FormatStyle(5)  =   "frmCostoOpDsp.frx":0570
      FormatStyle(6)  =   "frmCostoOpDsp.frx":0628
      ImageCount      =   0
      PrinterProperties=   "frmCostoOpDsp.frx":0708
   End
   Begin VB.Frame Frame1 
      Height          =   1065
      Left            =   30
      TabIndex        =   2
      Top             =   30
      Width           =   11295
      Begin VB.OptionButton OptDolares 
         Caption         =   "Dolares"
         Height          =   255
         Left            =   6360
         TabIndex        =   7
         Top             =   480
         Width           =   1455
      End
      Begin VB.OptionButton OptSoles 
         Caption         =   "Soles"
         Height          =   255
         Left            =   4680
         TabIndex        =   6
         Top             =   480
         Value           =   -1  'True
         Width           =   1455
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   1170
         TabIndex        =   0
         Top             =   420
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "yyyy MMM"
         Format          =   23855107
         CurrentDate     =   38230
      End
      Begin FunctionsButtons.FunctButt fnbBuscar 
         Height          =   495
         Left            =   9720
         TabIndex        =   1
         Top             =   360
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label1 
         Caption         =   "Año/Mes"
         Height          =   225
         Left            =   285
         TabIndex        =   5
         Top             =   465
         Width           =   705
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   9945
      Top             =   7035
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmCostoOpDsp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String, sTit As String, sErr As String

Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub Form_Load()
    dtpAnoMes = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "SALIR"
        Unload Me
    End Select
End Sub

Private Sub fnbBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo ErrBusq
    
    sTit = "Costos O/Ps Despachadas"
    strSQL = "EXEC COSTOS_ORDENES_DESPACHADAS_EN_EL_MES '" & Format(dtpAnoMes, _
             "yyyy") & "', '" & Format(dtpAnoMes, "mm") & "','" & IIf(OptSoles, "S", "D") & "'"
    Screen.MousePointer = 11
    
    Set gexCostoDsp.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    gexCostoDsp.Columns("OP").Width = 525
    gexCostoDsp.Columns("Nom_Cliente").Width = 1695
    gexCostoDsp.Columns("Estilo_Cliente").Width = 1545
    gexCostoDsp.Columns("Fec_Despacho").Width = 1005
    gexCostoDsp.Columns("Prendas_Despachadas").Width = 795
    gexCostoDsp.Columns("Precio_FOB_Dolares").Width = 705
    gexCostoDsp.Columns("Kilos").Width = 705
    gexCostoDsp.Columns("Telas").Width = 705
    gexCostoDsp.Columns("Avios").Width = 705
    gexCostoDsp.Columns("Mano_Obra").Width = 705
    gexCostoDsp.Columns("Servicios_Confeccion").Width = 705
    gexCostoDsp.Columns("Costos_Indirectos").Width = 705
    gexCostoDsp.Columns("Total_Costo").Width = 795
    gexCostoDsp.Columns("Facturado_DOLARES").Width = 855
    
    gexCostoDsp.Columns("OP").Caption = "O/P"
    gexCostoDsp.Columns("Nom_Cliente").Caption = "Cliente"
    gexCostoDsp.Columns("Estilo_Cliente").Caption = "Est.Cliente"
    gexCostoDsp.Columns("Fec_Despacho").Caption = "Fec.Desp."
    gexCostoDsp.Columns("Prendas_Despachadas").Caption = "P.Desp."
    gexCostoDsp.Columns("Precio_FOB_Dolares").Caption = "P.FOB(US$)"
    gexCostoDsp.Columns("Kilos").Caption = "Kilos"
    gexCostoDsp.Columns("Telas").Caption = "Telas"
    gexCostoDsp.Columns("Avios").Caption = "Avios"
    gexCostoDsp.Columns("Mano_Obra").Caption = "M.Obra"
    gexCostoDsp.Columns("Servicios_Confeccion").Caption = "Serv.Conf."
    gexCostoDsp.Columns("Costos_Indirectos").Caption = "Costos Indir"
    'gexCostoDsp.Columns("Total_Costo").Caption = "Gastos Tot."
    'gexCostoDsp.Columns("Facturado").Caption = "Tot.Fact."
    'gexCostoDsp.Columns("tot1").Visible = False
    
    Screen.MousePointer = 0
Exit Sub
ErrBusq:
    sErr = err.Description
    Screen.MousePointer = 0
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
    
    'fnbBuscar_ActionClick 0, 0, ""
    
    If gexCostoDsp.RowCount = 0 Then Exit Sub
    
    strSQL = "select ruta_logo from seguridad..seg_empresas where cod_Empresa='" & vemp1 & "'"
    
    Screen.MousePointer = 11
    
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\CostoOpDsp.xlt"
    oo.Visible = True
    oo.Run "REPORTE", Format(dtpAnoMes, "yyyy"), Format(dtpAnoMes, "mm"), _
           CStr(DevuelveCampo(strSQL, cCONNECT)), cCONNECT, IIf(OptSoles, "S", "D")
    
    Screen.MousePointer = vbNormal
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
ErrorImpresion:
    Screen.MousePointer = 0
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub


