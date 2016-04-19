VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmMuestraValorizacionTelaCrudaTejeduria 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Stocks Mensuales Valorizados Almacen Tela Cruda Tejeduria"
   ClientHeight    =   6930
   ClientLeft      =   135
   ClientTop       =   1110
   ClientWidth     =   11700
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   6930
   ScaleWidth      =   11700
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   11655
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   840
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   4095
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   10200
         TabIndex        =   2
         Top             =   130
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   7080
         TabIndex        =   1
         Top             =   232
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   64749571
         CurrentDate     =   37987
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   7
         Top             =   315
         Width           =   660
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   6240
         TabIndex        =   6
         Top             =   300
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5400
      Left            =   0
      TabIndex        =   4
      Top             =   840
      Width           =   11610
      _ExtentX        =   20479
      _ExtentY        =   9525
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmMuestraValorizacionTelaCrudaTejeduria.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmMuestraValorizacionTelaCrudaTejeduria.frx":0352
      Column(2)       =   "FrmMuestraValorizacionTelaCrudaTejeduria.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmMuestraValorizacionTelaCrudaTejeduria.frx":04BE
      FormatStyle(2)  =   "FrmMuestraValorizacionTelaCrudaTejeduria.frx":05F6
      FormatStyle(3)  =   "FrmMuestraValorizacionTelaCrudaTejeduria.frx":06A6
      FormatStyle(4)  =   "FrmMuestraValorizacionTelaCrudaTejeduria.frx":075A
      FormatStyle(5)  =   "FrmMuestraValorizacionTelaCrudaTejeduria.frx":0832
      FormatStyle(6)  =   "FrmMuestraValorizacionTelaCrudaTejeduria.frx":08EA
      FormatStyle(7)  =   "FrmMuestraValorizacionTelaCrudaTejeduria.frx":09CA
      FormatStyle(8)  =   "FrmMuestraValorizacionTelaCrudaTejeduria.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmMuestraValorizacionTelaCrudaTejeduria.frx":12CE
      PrinterProperties=   "FrmMuestraValorizacionTelaCrudaTejeduria.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4200
      TabIndex        =   3
      Top             =   6360
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmMuestraValorizacionTelaCrudaTejeduria.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6240
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmMuestraValorizacionTelaCrudaTejeduria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public TipoAdd As String
Dim sCod_Almacen, sDes_Almacen As String
 
Private Sub CONFIGURA_GRID()
On Error GoTo hand

GridEX1.Columns("OT").Width = 1500
GridEX1.Columns("OT").Caption = "OT"
GridEX1.Columns("Tipo").Width = 1050
GridEX1.Columns("Tipo").Caption = "Tipo"
GridEX1.Columns("Caracteristica").Width = 1800
GridEX1.Columns("Caracteristica").Caption = "Caracteristica"
GridEX1.Columns("Num_Secuencia").Width = 1365
GridEX1.Columns("Num_Secuencia").Caption = "Num_Secuencia"
GridEX1.Columns("Cod_Maquina_Tejeduria").Width = 1845
GridEX1.Columns("Cod_Maquina_Tejeduria").Caption = "Cod_Maquina_Tejeduria"
GridEX1.Columns("Proveedor").Width = 1770
GridEX1.Columns("Proveedor").Caption = "Proveedor"
GridEX1.Columns("Cod_Tela").Width = 1500
GridEX1.Columns("Cod_Tela").Caption = "Cod_Tela"
GridEX1.Columns("Nombre_Tela").Width = 1500
GridEX1.Columns("Nombre_Tela").Caption = "Nombre_Tela"
GridEX1.Columns("Color").Width = 1500
GridEX1.Columns("Color").Caption = "Color"
GridEX1.Columns("Familia_Tejeduria").Width = 1500
GridEX1.Columns("Familia_Tejeduria").Caption = "Familia_Tejeduria"
GridEX1.Columns("Hilos").Width = 1500
GridEX1.Columns("Hilos").Caption = "Hilos"
GridEX1.Columns("Nom_Cliente").Width = 1500
GridEX1.Columns("Nom_Cliente").Caption = "Nom_Cliente"
GridEX1.Columns("Stock_Kilos").Width = 1035
GridEX1.Columns("Stock_Kilos").Caption = "Stock_Kilos"
GridEX1.Columns("Stock_Unidades").Width = 1305
GridEX1.Columns("Stock_Unidades").Caption = "Stock_Unidades"
GridEX1.Columns("Stock_Valorizado_Dolares").Width = 1950
GridEX1.Columns("Stock_Valorizado_Dolares").Caption = "Stock_Valorizado_Dolares"
GridEX1.Columns("Stock_Valorizado_Soles").Width = 1785
GridEX1.Columns("Stock_Valorizado_Soles").Caption = "Stock_Valorizado_Soles"
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"

End Sub
 
Private Sub cboAlmacen_Click()
sCod_Almacen = Mid(Me.cboalmacen.Text, 1, 2)
sDes_Almacen = Mid(Me.cboalmacen.Text, 3)
End Sub

Private Sub cboAlmacen_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub DTAnoMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub
 
Private Sub Form_Load()
  FillAlmacen
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub
 
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 
Dim sFecha As Date, StrSql As String
On Error GoTo hand
 
Select Case ActionName
Case "IMPRIMIR"
  REPORTE
'Case "CALCULA"
'    With frmTipoGeneraStockValorizadoAcumulado
'      sFecha = "01 " & Format(DTAnoMes, "MMM yyyy")
'      sFecha = DateAdd("m", 1, sFecha)
'      sFecha = DateAdd("d", -1, sFecha)
'      .lvAno = Year(DTAnoMes)
'      .lvMes = Format(Month(DTAnoMes), "00")
'      .Show 1
'      If .lvSW Then BUSCAR
'      Screen.MousePointer = vbDefault
'    End With
Case "SALIR"
Unload Me
End Select
 
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub
 
Sub BUSCAR()
 
Dim sFecha As Date, StrSql As String
On Error GoTo hand
 
  sFecha = "01 " & Format(DTAnoMes, "MMM yyyy")
  sFecha = DateAdd("m", 1, sFecha)
  sFecha = DateAdd("d", -1, sFecha)
  VB.Screen.MousePointer = vbHourglass
  StrSql = "Costos_Muestra_Stocks_Mensuales_Valorizados_Tela_Cruda_Tejeduria '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & sCod_Almacen & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(StrSql, cCONNECT)
  CONFIGURA_GRID
  VB.Screen.MousePointer = 0
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub
 
Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
BUSCAR
End Sub

 
Sub REPORTE()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Stock_Mensuales_Valorizados_Tela_Cruda.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", GridEX1.ADORecordset, sCod_Almacen & " -" & sDes_Almacen, Year(DTAnoMes) & "-" & Format(Month(DTAnoMes), "00")
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub FillAlmacen()
Dim rstAux As ADODB.Recordset, StrSql As String
    
    StrSql = "SELECT Cod_Almacen, Nom_Almacen FROM TX_ALMACEN " & _
             "WHERE  Tip_Item = 'T' " & _
             "AND    Tip_Presentacion = 'C' " & _
             "AND    ISNULL(Flg_Pre_Tenido, 'N') = 'N'"
    Set rstAux = CargarRecordSetDesconectado(StrSql, cCONNECT)
    cboalmacen.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            cboalmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
            .MoveNext
        Loop
        .Close
    End With
    If cboalmacen.ListCount > 0 Then cboalmacen.ListIndex = 0
    Set rstAux = Nothing
End Sub

