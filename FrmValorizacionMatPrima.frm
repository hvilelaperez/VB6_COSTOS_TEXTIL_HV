VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmValorizacionMatPrima 
   Caption         =   "Valorizacion Materia Prima Tela Cruda - Confecciones"
   ClientHeight    =   6105
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11520
   LinkTopic       =   "Form1"
   ScaleHeight     =   6105
   ScaleWidth      =   11520
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3600
      TabIndex        =   3
      Top             =   5500
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"FrmValorizacionMatPrima.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Ç 
      Height          =   735
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   11415
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   4095
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   10080
         TabIndex        =   2
         Top             =   135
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
         Left            =   8160
         TabIndex        =   1
         Top             =   240
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   23920643
         CurrentDate     =   37987
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         Height          =   195
         Index           =   2
         Left            =   240
         TabIndex        =   7
         Top             =   315
         Width           =   660
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   7200
         TabIndex        =   5
         Top             =   360
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4545
      Left            =   0
      TabIndex        =   6
      Top             =   840
      Width           =   11445
      _ExtentX        =   20188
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
      ImagePicture1   =   "FrmValorizacionMatPrima.frx":00DE
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmValorizacionMatPrima.frx":0430
      Column(2)       =   "FrmValorizacionMatPrima.frx":04F8
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmValorizacionMatPrima.frx":059C
      FormatStyle(2)  =   "FrmValorizacionMatPrima.frx":06D4
      FormatStyle(3)  =   "FrmValorizacionMatPrima.frx":0784
      FormatStyle(4)  =   "FrmValorizacionMatPrima.frx":0838
      FormatStyle(5)  =   "FrmValorizacionMatPrima.frx":0910
      FormatStyle(6)  =   "FrmValorizacionMatPrima.frx":09C8
      FormatStyle(7)  =   "FrmValorizacionMatPrima.frx":0AA8
      FormatStyle(8)  =   "FrmValorizacionMatPrima.frx":0F60
      ImageCount      =   1
      ImagePicture(1) =   "FrmValorizacionMatPrima.frx":13AC
      PrinterProperties=   "FrmValorizacionMatPrima.frx":16FE
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   5640
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmValorizacionMatPrima"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub Form_Load()
DTAnoMes.Value = Date
FillAlmacen
End Sub

Private Sub FillAlmacen()
Dim rstAux As ADODB.Recordset, strSQL As String
    
    strSQL = "LG_MUESTRA_ALMACENES_TELA_CRUDA "
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    cboAlmacen.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            cboAlmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
            .MoveNext
        Loop
        .Close
    End With
    If cboAlmacen.ListCount > 0 Then cboAlmacen.ListIndex = 0
    Set rstAux = Nothing
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "VALORIZAR"
    Load FrmModValorizacionMatPrimaTelCru
    FrmModValorizacionMatPrimaTelCru.FillAlmacen
    FrmModValorizacionMatPrimaTelCru.cboAlmacen.ListIndex = Me.cboAlmacen.ListIndex
    FrmModValorizacionMatPrimaTelCru.TxtNum_movStk.Text = GridEX1.Value(GridEX1.Columns("Num_MovStk").Index)
    FrmModValorizacionMatPrimaTelCru.TxtSecuencia.Text = GridEX1.Value(GridEX1.Columns("Num_Secuencia").Index)
    FrmModValorizacionMatPrimaTelCru.TxtOrd_Comp.Text = GridEX1.Value(GridEX1.Columns("Orden_Compra").Index)
    FrmModValorizacionMatPrimaTelCru.TxtProveedor.Text = GridEX1.Value(GridEX1.Columns("proveedor").Index)
    FrmModValorizacionMatPrimaTelCru.TxtTela.Text = Mid(GridEX1.Value(GridEX1.Columns("Tela").Index), 1, 8)
    FrmModValorizacionMatPrimaTelCru.TxtDes_Tela.Text = Mid(GridEX1.Value(GridEX1.Columns("tela").Index), 10)
    FrmModValorizacionMatPrimaTelCru.TxtComb.Text = Mid(GridEX1.Value(GridEX1.Columns("Comb").Index), 1, 3)
    FrmModValorizacionMatPrimaTelCru.TxtDes_Comb.Text = Mid(GridEX1.Value(GridEX1.Columns("Comb").Index), 5)
    FrmModValorizacionMatPrimaTelCru.TxtTalla.Text = GridEX1.Value(GridEX1.Columns("Talla").Index)
    FrmModValorizacionMatPrimaTelCru.TxtImporte.Text = CDbl(GridEX1.Value(GridEX1.Columns("Imp_Mat_Prima_Dolares").Index))
    FrmModValorizacionMatPrimaTelCru.Show vbModal
    Set FrmModValorizacionMatPrimaTelCru = Nothing
    CARGA_GRID
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Call CARGA_GRID
End Sub

Sub CARGA_GRID()
strSQL = "COSTOS_MUESTRA_INGRESO_SERVICIOS_TEJIDO_CONFECCIONES '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Cod_Almacen").Width = 0
GridEX1.Columns("Num_MovStk").Width = 750
GridEX1.Columns("Num_Secuencia").Width = 550
GridEX1.Columns("Orden_Compra").Width = 1100
GridEX1.Columns("Proveedor").Width = 1800
GridEX1.Columns("Can_Movimiento").Width = 1000
GridEX1.Columns("Can_Movimiento_2daunimed").Width = 1000
GridEX1.Columns("Tela").Width = 2000
GridEX1.Columns("Comb").Width = 2000
GridEX1.Columns("Talla").Width = 800
GridEX1.Columns("Imp_Factura_Dolares").Width = 1000
GridEX1.Columns("Tipo_Movimiento").Width = 2000
GridEX1.Columns("Hilo_Soles").Width = 900
GridEX1.Columns("Costo_Servicio_Tejeduria_Soles").Width = 1000
GridEX1.Columns("Costo_Tejido_Interno").Width = 900
GridEX1.Columns("Importe_Valorizado_Soles").Width = 900
GridEX1.Columns("Costo_Kg_Soles").Width = 900

GridEX1.Columns("Num_MovStk").Caption = "Mov."
GridEX1.Columns("Num_Secuencia").Caption = "Sec."
GridEX1.Columns("Orden_Compra").Caption = "OC"
GridEX1.Columns("Can_Movimiento").Caption = "Can. Mov."
GridEX1.Columns("Can_Movimiento_2daunimed").Caption = "Can. 2daUniMed"
GridEX1.Columns("Imp_Factura_Dolares").Caption = "Imp. Fac. Dol."
GridEX1.Columns("Tipo_Movimiento").Caption = "Tipo Mov."

GridEX1.Columns("Importe_Valorizado_Soles").Caption = "Imp. Valorizado S/."
GridEX1.Columns("Costo_Kg_Soles").Caption = "Costo Kgs. S/."




GridEX1.FrozenColumns = 5

End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptValorizacionMatPrimaTelCru.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    strSQL = "COSTOS_MUESTRA_INGRESO_SERVICIOS_TEJIDO_CONFECCIONES '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    oo.Run "reporte", strSQL, cboAlmacen.Text, Year(DTAnoMes) & "-" & Format(Month(DTAnoMes), "00"), cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub
