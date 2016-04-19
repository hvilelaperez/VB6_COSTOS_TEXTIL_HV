VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmValoracionOnLine 
   Caption         =   "Valorizacion On-Line Hilados Tejeduria"
   ClientHeight    =   7170
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10950
   LinkTopic       =   "Form1"
   ScaleHeight     =   7170
   ScaleWidth      =   10950
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Ç 
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10815
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   9360
         TabIndex        =   1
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
         Left            =   1080
         TabIndex        =   2
         Top             =   285
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   92536835
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5505
      Left            =   0
      TabIndex        =   4
      Top             =   840
      Width           =   10845
      _ExtentX        =   19129
      _ExtentY        =   9710
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmValoracionOnLine.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmValoracionOnLine.frx":0352
      Column(2)       =   "FrmValoracionOnLine.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmValoracionOnLine.frx":04BE
      FormatStyle(2)  =   "FrmValoracionOnLine.frx":05F6
      FormatStyle(3)  =   "FrmValoracionOnLine.frx":06A6
      FormatStyle(4)  =   "FrmValoracionOnLine.frx":075A
      FormatStyle(5)  =   "FrmValoracionOnLine.frx":0832
      FormatStyle(6)  =   "FrmValoracionOnLine.frx":08EA
      FormatStyle(7)  =   "FrmValoracionOnLine.frx":09CA
      FormatStyle(8)  =   "FrmValoracionOnLine.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmValoracionOnLine.frx":12CE
      PrinterProperties=   "FrmValoracionOnLine.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   3960
      TabIndex        =   5
      Top             =   6480
      Width           =   2760
      _ExtentX        =   4868
      _ExtentY        =   1005
      Custom          =   $"FrmValoracionOnLine.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   550
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6480
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmValoracionOnLine"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Dim i As Integer
Private Sub Form_Load()
DTAnoMes.Value = Date
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACTUALIZAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Load FrmActImpValorizado
    FrmActImpValorizado.sCod_Almacen = GridEX1.Value(GridEX1.Columns("cod_almacen").Index)
    FrmActImpValorizado.txtCod_Almacen.Text = GridEX1.Value(GridEX1.Columns("cod_almacen").Index)
    FrmActImpValorizado.sNom_Almacen = GridEX1.Value(GridEX1.Columns("nom_almacen").Index)
    FrmActImpValorizado.Txtnom_Almacen.Text = GridEX1.Value(GridEX1.Columns("nom_almacen").Index)
    FrmActImpValorizado.sNum_movStk = GridEX1.Value(GridEX1.Columns("Num_movStk").Index)
    FrmActImpValorizado.TxtNum_movStk.Text = GridEX1.Value(GridEX1.Columns("Num_movStk").Index)
    FrmActImpValorizado.sNum_Secuencia = GridEX1.Value(GridEX1.Columns("Num_Secuencia").Index)
    FrmActImpValorizado.txtSecuencia.Text = GridEX1.Value(GridEX1.Columns("Num_Secuencia").Index)
    FrmActImpValorizado.TxtProveedor.Text = GridEX1.Value(GridEX1.Columns("Proveedor").Index)
    FrmActImpValorizado.TxtHilado.Text = GridEX1.Value(GridEX1.Columns("hilado").Index)
    FrmActImpValorizado.TxtColor.Text = GridEX1.Value(GridEX1.Columns("Color").Index)
    FrmActImpValorizado.TxtImpValorizado.Text = GridEX1.Value(GridEX1.Columns("Imp_Valorizado_soles").Index)
    FrmActImpValorizado.TxtImpValorizadoDol.Text = GridEX1.Value(GridEX1.Columns("Imp_Valorizado_Dolares").Index)
    i = GridEX1.Row
    FrmActImpValorizado.Show vbModal
    Set FrmActImpValorizado = Nothing
    Call Buscar
    GridEX1.Row = i
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Call Buscar
End Sub

Sub Buscar()
 
Dim SFECHA As Date
On Error GoTo hand
 
  SFECHA = "01 " & Format(DTAnoMes, "MMM yyyy")
  SFECHA = DateAdd("m", 1, SFECHA)
  SFECHA = DateAdd("d", -1, SFECHA)
  VB.Screen.MousePointer = vbHourglass
  strSQL = "COSTOS_MUESTRA_INGRESOS_HILOS_POR_VALORIZAR '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  configura_grid
  VB.Screen.MousePointer = 0
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub



Sub configura_grid()
GridEX1.Columns("cod_almacen").Width = 700
GridEX1.Columns("Nom_almacen").Width = 1600
GridEX1.Columns("Num_MovStk").Width = 750
GridEX1.Columns("Num_Secuencia").Width = 600
GridEX1.Columns("Proveedor").Width = 2200
GridEX1.Columns("cod_Calidad").Width = 650
GridEX1.Columns("Kilos").Width = 800
GridEX1.Columns("Fecha").Width = 1100
GridEX1.Columns("Tipo_Mov").Width = 2200
GridEX1.Columns("guia").Width = 1300
GridEX1.Columns("Num_Lote").Width = 1300
GridEX1.Columns("Hilado").Width = 1300

GridEX1.Columns("cod_almacen").Caption = "Almacen"
GridEX1.Columns("Num_MovStk").Caption = "Movim."
GridEX1.Columns("Num_Secuencia").Caption = "Secu."
GridEX1.Columns("cod_Calidad").Caption = "Calidad"
GridEX1.Columns("Num_Lote").Caption = "Lote"

GridEX1.FrozenColumns = 4
End Sub

