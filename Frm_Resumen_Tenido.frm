VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form Frm_Resumen_tenido 
   Caption         =   "Resumen Produccion de Teñido"
   ClientHeight    =   8400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8520
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   8520
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   540
      Left            =   4680
      TabIndex        =   6
      Top             =   7800
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   953
      Custom          =   $"Frm_Resumen_Tenido.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   520
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8295
      Begin VB.CommandButton Command1 
         Caption         =   "&Buscar"
         Height          =   375
         Left            =   7080
         TabIndex        =   5
         Top             =   360
         Width           =   975
      End
      Begin VB.ComboBox cboalmacen 
         Height          =   315
         Left            =   960
         TabIndex        =   2
         Top             =   410
         Width           =   1815
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   4200
         TabIndex        =   4
         Top             =   410
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   64356355
         CurrentDate     =   37887
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año-Mes"
         Height          =   195
         Left            =   3240
         TabIndex        =   3
         Top             =   480
         Width           =   630
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
         Height          =   195
         Left            =   240
         TabIndex        =   1
         Top             =   480
         Width           =   615
      End
   End
   Begin GridEX20.GridEX GridEX2 
      Height          =   4095
      Left            =   120
      TabIndex        =   7
      Top             =   3600
      Width           =   8295
      _ExtentX        =   14631
      _ExtentY        =   7223
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_Resumen_Tenido.frx":010C
      Column(2)       =   "Frm_Resumen_Tenido.frx":01D4
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Resumen_Tenido.frx":0278
      FormatStyle(2)  =   "Frm_Resumen_Tenido.frx":03B0
      FormatStyle(3)  =   "Frm_Resumen_Tenido.frx":0460
      FormatStyle(4)  =   "Frm_Resumen_Tenido.frx":0514
      FormatStyle(5)  =   "Frm_Resumen_Tenido.frx":05EC
      FormatStyle(6)  =   "Frm_Resumen_Tenido.frx":06A4
      ImageCount      =   0
      PrinterProperties=   "Frm_Resumen_Tenido.frx":0784
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2535
      Left            =   120
      TabIndex        =   8
      Top             =   1080
      Width           =   8295
      _ExtentX        =   14631
      _ExtentY        =   4471
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_Resumen_Tenido.frx":095C
      Column(2)       =   "Frm_Resumen_Tenido.frx":0A24
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Resumen_Tenido.frx":0AC8
      FormatStyle(2)  =   "Frm_Resumen_Tenido.frx":0C00
      FormatStyle(3)  =   "Frm_Resumen_Tenido.frx":0CB0
      FormatStyle(4)  =   "Frm_Resumen_Tenido.frx":0D64
      FormatStyle(5)  =   "Frm_Resumen_Tenido.frx":0E3C
      FormatStyle(6)  =   "Frm_Resumen_Tenido.frx":0EF4
      ImageCount      =   0
      PrinterProperties=   "Frm_Resumen_Tenido.frx":0FD4
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   360
      Top             =   7920
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Resumen_tenido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
CARGA_GRID
End Sub

Private Sub Form_Load()
FillAlmacen
dtpAnoMes.Value = Date
End Sub
Private Sub FillAlmacen()
Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT Cod_Almacen, Nom_Almacen FROM TX_ALMACEN " & _
             "WHERE  Tip_Item = 'T' " & _
             "AND    Tip_Presentacion = 'T' "
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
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

Public Sub CARGA_GRID()
Dim strSQL As String
On Error GoTo err_Carga

strSQL = "exec costos_resumen_mensual_ventas_tintoreria '" & Left(cboalmacen, 3) & "','" & Year(dtpAnoMes) & "','" & Format(Month(dtpAnoMes), "00") & "',1"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.FrozenColumns = 4

GridEX1.Columns("flg_requerimiento").Width = 1000
GridEX1.Columns("flg_requerimiento").Caption = "Produccion Propia"

GridEX1.Columns("Motivo").Width = 2500
GridEX1.Columns("Motivo").Caption = "Motivo"


GridEX1.Columns("Kilos").Width = 1000
GridEX1.Columns("Kilos").Caption = "Kilos"

GridEX1.Columns("Soles").Width = 1000
GridEX1.Columns("Soles").Caption = "Soles"


GridEX1.Columns("Dolares").Width = 1000
GridEX1.Columns("Dolares").Caption = "Dolares"


strSQL = "exec costos_resumen_mensual_ventas_tintoreria '" & Left(cboalmacen, 3) & "','" & Year(dtpAnoMes) & "','" & Format(Month(dtpAnoMes), "00") & "',2"

Set GridEX2.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX2.FrozenColumns = 4

GridEX2.Columns("nom_cliente").Width = 2500
GridEX2.Columns("nom_cliente").Caption = "Cliente"

GridEX2.Columns("Motivo").Width = 2500
GridEX2.Columns("Motivo").Caption = "Motivo"

GridEX2.Columns("Kilos").Width = 1000
GridEX2.Columns("Kilos").Caption = "Kilos"


GridEX2.Columns("Soles").Width = 1000
GridEX2.Columns("Soles").Caption = "Soles"

GridEX2.Columns("Dolares").Width = 1000
GridEX2.Columns("Dolares").Caption = "Dolares"

Exit Sub
err_Carga:
    ErrorHandler err, "CARGA_GRID"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName

    Case "IMPRIMIR"
            Print_detalle
    Case "RESUMEN"
        Resumen
    Case "SALIR"
        Unload Me
End Select
End Sub

Private Sub Print_detalle()
On Error GoTo Fin

Dim oo As Object, vRutaLogo As Variant
    
    Screen.MousePointer = 11
    
    vRutaLogo = CStr(IIf(IsNull(vRutaLogo), "", vRutaLogo))
          Set oo = CreateObject("excel.application")
          oo.Workbooks.Open vRuta & "\Ti_Resumen_Teñido.XLT"
          oo.DisplayAlerts = False
          oo.Visible = True
    
    oo.Run "REPORTE", Left(cboalmacen, 3), Year(dtpAnoMes), Format(Month(dtpAnoMes), "00"), cboalmacen, cCONNECT
    
    Screen.MousePointer = vbNormal
    
    Set oo = Nothing
Exit Sub
Fin:
    Screen.MousePointer = vbNormal
    errores err.Number
End Sub

Sub Resumen()
On Error GoTo errReporte
Dim oo As Object, Cadena, Periodo As String


Periodo = Year(dtpAnoMes) & " - " & Format(Month(dtpAnoMes), "00")
Cadena = "COSTOS_RESUMEN_MENSUAL_TELA_ACABADA_TINTORERIA_DESPACHOS_GUIAS '" & Year(dtpAnoMes) & "','" & Format(Month(dtpAnoMes), "00") & "',''"

    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\RptResumenGuiasFActurast.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Periodo, Cadena, cCONNECT
    Set oo = Nothing

Exit Sub
errReporte:
    ErrorHandler err, "Reporte"
End Sub


