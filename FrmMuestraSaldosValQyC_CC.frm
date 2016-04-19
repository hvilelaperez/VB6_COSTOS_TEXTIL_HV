VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmMuestraSaldosValQyC_CC 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Saldos Valorizado QyC por Centro de Costo"
   ClientHeight    =   4305
   ClientLeft      =   1260
   ClientTop       =   2220
   ClientWidth     =   7275
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   4305
   ScaleWidth      =   7275
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   7215
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   840
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   2295
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   5760
         TabIndex        =   2
         Top             =   120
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
         Left            =   4200
         TabIndex        =   1
         Top             =   225
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   23855107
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
         Left            =   3360
         TabIndex        =   6
         Top             =   300
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2760
      Left            =   0
      TabIndex        =   4
      Top             =   840
      Width           =   7170
      _ExtentX        =   12647
      _ExtentY        =   4868
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmMuestraSaldosValQyC_CC.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmMuestraSaldosValQyC_CC.frx":0352
      Column(2)       =   "FrmMuestraSaldosValQyC_CC.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmMuestraSaldosValQyC_CC.frx":04BE
      FormatStyle(2)  =   "FrmMuestraSaldosValQyC_CC.frx":05F6
      FormatStyle(3)  =   "FrmMuestraSaldosValQyC_CC.frx":06A6
      FormatStyle(4)  =   "FrmMuestraSaldosValQyC_CC.frx":075A
      FormatStyle(5)  =   "FrmMuestraSaldosValQyC_CC.frx":0832
      FormatStyle(6)  =   "FrmMuestraSaldosValQyC_CC.frx":08EA
      FormatStyle(7)  =   "FrmMuestraSaldosValQyC_CC.frx":09CA
      FormatStyle(8)  =   "FrmMuestraSaldosValQyC_CC.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmMuestraSaldosValQyC_CC.frx":12CE
      PrinterProperties=   "FrmMuestraSaldosValQyC_CC.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3240
      TabIndex        =   3
      Top             =   3720
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~1~~0~Falso~Falso~&Salir~"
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
Attribute VB_Name = "FrmMuestraSaldosValQyC_CC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public TipoAdd As String
Dim sCod_Almacen, sDes_Almacen As String
 
Private Sub CONFIGURA_GRID()
On Error GoTo hand

GridEX1.Columns("cod_almacen").Visible = False

GridEX1.Columns("Ano").Visible = False
GridEX1.Columns("Mes").Visible = False
GridEX1.Columns("Centro_Costo").Width = 3000
GridEX1.Columns("Centro_Costo").Caption = "Centro Costo"
GridEX1.Columns("Soles").Width = 1500
GridEX1.Columns("Soles").Caption = "Soles"
GridEX1.Columns("Dolares").Width = 1500
GridEX1.Columns("Dolares").Caption = "Dolares"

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
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub
 
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 
Dim sFecha As Date, strSQL As String
On Error GoTo hand
 
Select Case ActionName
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
 
  sFecha = "01 " & Format(DTAnoMes, "MMM yyyy")
  sFecha = DateAdd("m", 1, sFecha)
  sFecha = DateAdd("d", -1, sFecha)
  VB.Screen.MousePointer = vbHourglass
  strSQL = "costos_revisa_despachos_centros_costos_qyc '" & sCod_Almacen & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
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
Dim rstAux As ADODB.Recordset, strSQL As String
    
    strSQL = "SELECT Cod_Almacen, Nom_Almacen FROM lg_almacen lg_almacen where flg_qyc='S'"
             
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

