VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmMuestraValTelAcabConf 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Valorizacion Telas Acabadas-Confecciones"
   ClientHeight    =   6930
   ClientLeft      =   1200
   ClientTop       =   3300
   ClientWidth     =   13725
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   6930
   ScaleWidth      =   13725
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   13575
      Begin VB.CheckBox chkTelaAcabada 
         Caption         =   "Sin Importes de Tela &Acabada"
         Height          =   255
         Left            =   7680
         TabIndex        =   3
         Top             =   450
         Width           =   2535
      End
      Begin VB.CheckBox chkTelaCruda 
         Caption         =   "Sin Importes de Tela &Cruda"
         Height          =   255
         Left            =   7680
         TabIndex        =   2
         Top             =   120
         Width           =   2415
      End
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   840
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   3615
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   12120
         TabIndex        =   4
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
         Left            =   5760
         TabIndex        =   1
         Top             =   225
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   55640067
         CurrentDate     =   37987
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   9
         Top             =   315
         Width           =   660
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   4920
         TabIndex        =   8
         Top             =   300
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5400
      Left            =   0
      TabIndex        =   5
      Top             =   840
      Width           =   13650
      _ExtentX        =   24077
      _ExtentY        =   9525
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmMuestraValTelAcabConf.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmMuestraValTelAcabConf.frx":0352
      Column(2)       =   "FrmMuestraValTelAcabConf.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmMuestraValTelAcabConf.frx":04BE
      FormatStyle(2)  =   "FrmMuestraValTelAcabConf.frx":05F6
      FormatStyle(3)  =   "FrmMuestraValTelAcabConf.frx":06A6
      FormatStyle(4)  =   "FrmMuestraValTelAcabConf.frx":075A
      FormatStyle(5)  =   "FrmMuestraValTelAcabConf.frx":0832
      FormatStyle(6)  =   "FrmMuestraValTelAcabConf.frx":08EA
      FormatStyle(7)  =   "FrmMuestraValTelAcabConf.frx":09CA
      FormatStyle(8)  =   "FrmMuestraValTelAcabConf.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmMuestraValTelAcabConf.frx":12CE
      PrinterProperties=   "FrmMuestraValTelAcabConf.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2880
      TabIndex        =   6
      Top             =   6360
      Width           =   7800
      _ExtentX        =   13758
      _ExtentY        =   900
      Custom          =   $"FrmMuestraValTelAcabConf.frx":17F8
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
Attribute VB_Name = "FrmMuestraValTelAcabConf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public TipoAdd As String
Dim sCod_Almacen, sDes_Almacen As String
Public strSQL As String

 
Private Sub CONFIGURA_GRID()
On Error GoTo hand
GridEX1.Columns("Num_Movstk").Width = 1500
GridEX1.Columns("Num_Movstk").Caption = "Num Mov"
GridEX1.Columns("Num_Guia").Width = 1500
GridEX1.Columns("Num_Guia").Caption = "Num Guia"
GridEX1.Columns("Tipo_Movimiento").Width = 1500
GridEX1.Columns("Tipo_Movimiento").Caption = "Tipo Movimiento"
GridEX1.Columns("Fec_MovStk").Width = 1500
GridEX1.Columns("Fec_MovStk").Caption = "Fec Mov"
GridEX1.Columns("Proveedor").Width = 1500
GridEX1.Columns("Proveedor").Caption = "Proveedor"
GridEX1.Columns("Tela").Width = 1500
GridEX1.Columns("Tela").Caption = "Tela"
GridEX1.Columns("Color").Width = 1500
GridEX1.Columns("Color").Caption = "Color"
GridEX1.Columns("cod_talla").Width = 1500
GridEX1.Columns("cod_talla").Caption = "Cod Talla"
GridEX1.Columns("Kilos").Width = 1500
GridEX1.Columns("Kilos").Caption = "Kilos"
GridEX1.Columns("Und").Width = 1500
GridEX1.Columns("Und").Caption = "Und"
GridEX1.Columns("Imp_Crudo").Width = 1500
GridEX1.Columns("Imp_Crudo").Caption = "Imp Crudo"
GridEX1.Columns("Imp_Factura").Width = 1500
GridEX1.Columns("Imp_Factura").Caption = "Imp Factura"
GridEX1.Columns("Imp_Valorizado").Width = 1500
GridEX1.Columns("Imp_Valorizado").Caption = "Imp Valorizado"
GridEX1.Columns("Imp_Tintoreria_Soles").Width = 1500
GridEX1.Columns("Imp_Tintoreria_Soles").Caption = "Imp Tinto Soles"
GridEX1.Columns("Imp_Tintoreria_Dolares").Width = 1500
GridEX1.Columns("Imp_Tintoreria_Dolares").Caption = "Imp Tinto Dolares"
GridEX1.Columns("partida").Width = 1065
GridEX1.Columns("cod_almacen").Visible = False
GridEX1.Columns("num_secuencia").Visible = False

'GridEX1.Columns("Cod_OrdTra").Visible = False
'GridEX1.Columns("Cod_Comb").Visible = False



Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"

End Sub
 
Private Sub cboAlmacen_Click()
sCod_Almacen = Mid(Me.cboAlmacen.Text, 1, 2)
sDes_Almacen = Mid(Me.cboAlmacen.Text, 3)
End Sub

Private Sub cboAlmacen_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub DTAnoMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub
 
Private Sub Form_Load()
  FillAlmacen
  DTAnoMes.Value = Date
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub
 
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 
Dim sFecha As Date, strSQL As String
On Error GoTo hand
 
Select Case ActionName
Case "IMPRIMIR"
  Reporte
Case "DETALLE"
  DETALLE
Case "MODING"
  Modifica
Case "DETCOSTINTO"
  DETALLECOSTITNTO
  
Case "RESUMEN"
ImprimirResumen
  
Case "SALIR"
Unload Me
End Select
 
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub


 Public Sub ImprimirResumen()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = "COSTOS_MUESTRA_ENTRADAS_A_VALORIZAR_ALMACEN_TELA_ACABADA_CONFECCIONES '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & IIf(chkTelaCruda, 0, 999) & "," & IIf(chkTelaAcabada, 0, 999) & ",'s'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Resumen_Valorizacion_Telas.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, sCod_Almacen & " -" & sDes_Almacen, Year(DTAnoMes) & "-" & Format(Month(DTAnoMes), "00")
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub



Sub Modifica()
Dim lvNumMov As String

  If GridEX1.RowCount = 0 Then Exit Sub
  lvNumMov = GridEX1.Value(GridEX1.Columns("Num_Movstk").Index)
  With frmActualizaIngresoDirecto
    .lvCod_Almacen = GridEX1.Value(GridEX1.Columns("cod_almacen").Index)
    .lvNum_Mov = GridEX1.Value(GridEX1.Columns("Num_Movstk").Index)
    .lvNum_Sec = GridEX1.Value(GridEX1.Columns("num_secuencia").Index)
    .Show 1
    If .lvSW Then
      BUSCAR
      Call GridEX1.Find(1, jgexEqual, lvNumMov)
    End If
    
  End With
End Sub

 Sub DETALLE()
 If GridEX1.RowCount = 0 Then Exit Sub
  Load frmMuestraDetTelCruda
  frmMuestraDetTelCruda.Caption = "Detalle de Movimiento de Tela Acabada"
  frmMuestraDetTelCruda.strSQL = "COSTOS_TELA_ACABADA_DETALLE_MOV '" & GridEX1.Value(GridEX1.Columns("cod_almacen").Index) & "','" & GridEX1.Value(GridEX1.Columns("Num_Movstk").Index) & "','" & GridEX1.Value(GridEX1.Columns("num_secuencia").Index) & "'"
  frmMuestraDetTelCruda.lvCodAlmace = GridEX1.Value(GridEX1.Columns("cod_almacen").Index)
  frmMuestraDetTelCruda.lvCodTelaCruda = Left(GridEX1.Value(GridEX1.Columns("tela").Index), InStr(GridEX1.Value(GridEX1.Columns("tela").Index), "-") - 1)
  frmMuestraDetTelCruda.BUSCAR
  frmMuestraDetTelCruda.Show 1
 End Sub
 
 Sub DETALLECOSTITNTO()
  Load frmMuestraDetCosTinto
  frmMuestraDetCosTinto.Caption = "Detalle Costos Tintoreria"
  frmMuestraDetCosTinto.strSQL = "costos_muestra_costo_tintoreria_a_confecciones '" & GridEX1.Value(GridEX1.Columns("cod_almacen").Index) & "','" & GridEX1.Value(GridEX1.Columns("Num_Movstk").Index) & "','" & GridEX1.Value(GridEX1.Columns("num_secuencia").Index) & "'"
  frmMuestraDetCosTinto.lvOrdTrab = GridEX1.Value(GridEX1.Columns("Cod_OrdTra").Index)
  frmMuestraDetCosTinto.lvCodTela = Left(GridEX1.Value(GridEX1.Columns("Tela").Index), 8)
  frmMuestraDetCosTinto.lvCod_Comb = GridEX1.Value(GridEX1.Columns("Cod_Comb").Index)
  frmMuestraDetCosTinto.lvCod_Talla = GridEX1.Value(GridEX1.Columns("Cod_Talla").Index)
  frmMuestraDetCosTinto.BUSCAR
  frmMuestraDetCosTinto.Show vbModal
 End Sub
 
Sub BUSCAR()
 
Dim sFecha As Date, strSQL As String
On Error GoTo hand
 
  sFecha = "01 " & Format(DTAnoMes, "MMM yyyy")
  sFecha = DateAdd("m", 1, sFecha)
  sFecha = DateAdd("d", -1, sFecha)
  VB.Screen.MousePointer = vbHourglass
  strSQL = "COSTOS_MUESTRA_ENTRADAS_A_VALORIZAR_ALMACEN_TELA_ACABADA_CONFECCIONES '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & IIf(chkTelaCruda, 0, 999) & "," & IIf(chkTelaAcabada, 0, 999)
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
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

 
Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\ValorizacionTelasAcabadasConfecciones.xlt"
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
Dim rstAux As ADODB.Recordset, strSQL As String
    
    strSQL = "costos_muestra_lg_almacen_tela_acabadas"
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

