VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmErroresConsTelAcbConf 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Errores Consistencia Tela Acabada Confecciones"
   ClientHeight    =   6930
   ClientLeft      =   990
   ClientTop       =   2685
   ClientWidth     =   13710
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   6930
   ScaleWidth      =   13710
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   13575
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
         Left            =   12120
         TabIndex        =   3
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
      Begin MSComCtl2.DTPicker dtpFecIni 
         Height          =   330
         Left            =   6120
         TabIndex        =   1
         Top             =   225
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   582
         _Version        =   393216
         Format          =   62849027
         CurrentDate     =   37987
      End
      Begin MSComCtl2.DTPicker dtpFecFin 
         Height          =   330
         Left            =   8400
         TabIndex        =   2
         Top             =   240
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   582
         _Version        =   393216
         Format          =   62849027
         CurrentDate     =   37987
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Hasta :"
         Height          =   195
         Left            =   7680
         TabIndex        =   9
         Top             =   315
         Width           =   510
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   8
         Top             =   315
         Width           =   660
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Desde :"
         Height          =   195
         Left            =   5400
         TabIndex        =   7
         Top             =   300
         Width           =   555
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5400
      Left            =   0
      TabIndex        =   4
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
      ImagePicture1   =   "FrmErroresConsTelAcbConf.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmErroresConsTelAcbConf.frx":0352
      Column(2)       =   "FrmErroresConsTelAcbConf.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmErroresConsTelAcbConf.frx":04BE
      FormatStyle(2)  =   "FrmErroresConsTelAcbConf.frx":05F6
      FormatStyle(3)  =   "FrmErroresConsTelAcbConf.frx":06A6
      FormatStyle(4)  =   "FrmErroresConsTelAcbConf.frx":075A
      FormatStyle(5)  =   "FrmErroresConsTelAcbConf.frx":0832
      FormatStyle(6)  =   "FrmErroresConsTelAcbConf.frx":08EA
      FormatStyle(7)  =   "FrmErroresConsTelAcbConf.frx":09CA
      FormatStyle(8)  =   "FrmErroresConsTelAcbConf.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmErroresConsTelAcbConf.frx":12CE
      PrinterProperties=   "FrmErroresConsTelAcbConf.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5280
      TabIndex        =   5
      Top             =   6360
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmErroresConsTelAcbConf.frx":17F8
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
Attribute VB_Name = "FrmErroresConsTelAcbConf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public TipoAdd As String
Dim sCod_Almacen, sDes_Almacen As String
 
Private Sub CONFIGURA_GRID()
On Error GoTo hand
GridEX1.Columns("DES_PROVEEDOR").Width = 1695
GridEX1.Columns("DES_PROVEEDOR").Caption = "Proveedor"
GridEX1.Columns("NUM_GUIA").Width = 1245
GridEX1.Columns("NUM_GUIA").Caption = "Num Guia"
GridEX1.Columns("FECHA").Width = 1005
GridEX1.Columns("FECHA").Caption = "FECHA"
GridEX1.Columns("COD_ALMACEN").Width = 945
GridEX1.Columns("COD_ALMACEN").Caption = "Almacen"
GridEX1.Columns("NUM_MOVSTK").Width = 1050
GridEX1.Columns("NUM_MOVSTK").Caption = "Num Mov"
GridEX1.Columns("NUM_SECUENCIA").Width = 945
GridEX1.Columns("NUM_SECUENCIA").Caption = "Num Sec"
GridEX1.Columns("COD_TELA").Width = 1080
GridEX1.Columns("COD_TELA").Caption = "Cod Tela"
GridEX1.Columns("COD_COMB").Width = 1035
GridEX1.Columns("COD_COMB").Caption = "Cod Comb"
GridEX1.Columns("COD_COLOR").Width = 1125
GridEX1.Columns("COD_COLOR").Caption = "Cod Color"
GridEX1.Columns("CAN_MOVIMIENTO").Width = 1410
GridEX1.Columns("CAN_MOVIMIENTO").Caption = "Can Mov"
GridEX1.Columns("PARTIDA").Width = 1020
GridEX1.Columns("PARTIDA").Caption = "Partida"
GridEX1.Columns("COD_ORDTRA").Width = 1260
GridEX1.Columns("COD_ORDTRA").Caption = "Cod OrdTra"
GridEX1.Columns("COD_TALLA").Width = 1065
GridEX1.Columns("COD_TALLA").Caption = "Cod Talla"
GridEX1.Columns("NUM_CORRE").Width = 1170
GridEX1.Columns("NUM_CORRE").Caption = "Num Corre"
GridEX1.Columns("IMP_FACTURA_DOLARES").Width = 2115
GridEX1.Columns("IMP_FACTURA_DOLARES").Caption = "Imp Factura Dolares"
GridEX1.Columns("IMP_TINTORERIA_DOLARES").Width = 1485
GridEX1.Columns("IMP_TINTORERIA_DOLARES").Caption = "Imp Tinto Soles"
GridEX1.Columns("FACTURA").Width = 1500
GridEX1.Columns("FACTURA").Caption = "Factura"
GridEX1.Columns("DES_TIPMOV").Width = 2355
GridEX1.Columns("DES_TIPMOV").Caption = "Des Tip Mov"
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"

End Sub
 
Private Sub cboAlmacen_Click()
sCod_Almacen = Mid(Me.Cboalmacen.Text, 1, 2)
sDes_Almacen = Mid(Me.Cboalmacen.Text, 3)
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
 
Dim sFecha As Date, strSQL As String
On Error GoTo hand
 
Select Case ActionName
Case "IMPRIMIR"
  Reporte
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
 
Dim sFecha As Date, strSQL As String
On Error GoTo hand
  VB.Screen.MousePointer = vbHourglass
  strSQL = "COSTOS_MUESTRA_MOVIMIENTOS_TELA_ACABADA_SIN_VALOR_TENIDO '" & Cboalmacen & "','" & dtpFecIni & "','" & dtpFecFin & "'"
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
    oo.Workbooks.Open vRuta & "\ErroresConsistenciaTelaAcabadaConf.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", GridEX1.ADORecordset, Cboalmacen, "Desde " & dtpFecIni & " Hasta " & dtpFecFin
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub FillAlmacen()

Dim rstAux As ADODB.Recordset, strSQL As String
    
    strSQL = "SELECT Cod_Almacen, Nom_Almacen FROM LG_ALMACEN " & _
             "WHERE  Tip_Item = 'T' " & _
             "AND    Tip_Presentacion = 'T'"
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cboalmacen.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cboalmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
            .MoveNext
        Loop
        .Close
    End With
    If Cboalmacen.ListCount > 0 Then Cboalmacen.ListIndex = 0
    Set rstAux = Nothing
End Sub

