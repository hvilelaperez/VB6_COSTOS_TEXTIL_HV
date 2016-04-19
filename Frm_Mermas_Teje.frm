VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Mermas_Teje 
   Caption         =   "Mermas Tejeduria por OT"
   ClientHeight    =   7275
   ClientLeft      =   930
   ClientTop       =   2445
   ClientWidth     =   12075
   LinkTopic       =   "Form1"
   ScaleHeight     =   7275
   ScaleWidth      =   12075
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   9600
      TabIndex        =   2
      Top             =   6720
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Mermas_Teje.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Busqueda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   735
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   11775
      Begin VB.CommandButton Cmd_Buscar 
         Caption         =   "&Buscar"
         Height          =   375
         Left            =   10440
         TabIndex        =   5
         Top             =   240
         Width           =   975
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   1560
         TabIndex        =   4
         Top             =   280
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Format          =   62783489
         CurrentDate     =   38211
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Alcance"
         Height          =   195
         Left            =   360
         TabIndex        =   3
         Top             =   360
         Width           =   1080
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5535
      Left            =   240
      TabIndex        =   0
      Top             =   1080
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   9763
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ScrollToolTipColumn=   ""
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_Mermas_Teje.frx":0090
      Column(2)       =   "Frm_Mermas_Teje.frx":0158
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Mermas_Teje.frx":01FC
      FormatStyle(2)  =   "Frm_Mermas_Teje.frx":0334
      FormatStyle(3)  =   "Frm_Mermas_Teje.frx":03E4
      FormatStyle(4)  =   "Frm_Mermas_Teje.frx":0498
      FormatStyle(5)  =   "Frm_Mermas_Teje.frx":0570
      FormatStyle(6)  =   "Frm_Mermas_Teje.frx":0628
      ImageCount      =   0
      PrinterProperties=   "Frm_Mermas_Teje.frx":0708
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   7200
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Mermas_Teje"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sFecha As String
Private Sub Cmd_Buscar_Click()

BUSCAR
End Sub

Private Sub DTPicker1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub Form_Load()
DTPicker1.Value = Date
End Sub

Private Sub Frame1_DragDrop(Source As Control, X As Single, y As Single)

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
        Reporte
Case "SALIR"
    Unload Me
End Select

End Sub
Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\MermaTejeduria.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", cCONNECT, sFecha
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Mermas " & err.Description, vbCritical, "Impresion"
End Sub


Sub BUSCAR()
 Dim strSQL As String
On Error GoTo hand
sFecha = Format(DTPicker1, "dd/mm/yyyy")
  VB.Screen.MousePointer = vbHourglass
  strSQL = "tjo_muestra_mermas_produccion_ot '" & DTPicker1 & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  CONFIGURA_GRID
  VB.Screen.MousePointer = 0
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub


Private Sub CONFIGURA_GRID()
  GridEX1.FrozenColumns = 5
  GridEX1.ColumnHeaderHeight = 500
    
  GridEX1.Columns("cod_comb").Visible = False

  GridEX1.Columns("cod_ordtra").Width = 1000
  GridEX1.Columns("cod_ordtra").Caption = "OT"
  GridEX1.Columns("cod_ordtra").HeaderAlignment = jgexAlignCenter
  
  GridEX1.Columns("kilos_producidos").Width = 1000
  GridEX1.Columns("kilos_producidos").Caption = " Kilos Producidos"
  GridEX1.Columns("kilos_producidos").HeaderAlignment = jgexAlignCenter
  
  GridEX1.Columns("Kilos_Enviados_a_Produccion").Width = 1000
  GridEX1.Columns("Kilos_Enviados_a_Produccion").Caption = " Kilos Env Produccion"
  GridEX1.Columns("Kilos_Enviados_a_Produccion").HeaderAlignment = jgexAlignCenter
  
  
  GridEX1.Columns("Fecha_Max_Produccion").Width = 1000
  GridEX1.Columns("Fecha_Max_Produccion").Caption = "Fec Max Produccion"
  GridEX1.Columns("Fecha_Max_Produccion").HeaderAlignment = jgexAlignCenter
  
  
  GridEX1.Columns("des_tela").Width = 3100
  GridEX1.Columns("des_tela").Caption = "Descripcion"
  GridEX1.Columns("des_tela").HeaderAlignment = jgexAlignCenter
  
  
  GridEX1.Columns("Cod_tela").Width = 1000
  GridEX1.Columns("Cod_Tela").Caption = "Codigo Tela"
  GridEX1.Columns("Cod_Tela").HeaderAlignment = jgexAlignCenter
  
  
  
  GridEX1.Columns("Desc_cOMB").Width = 2500
  GridEX1.Columns("Desc_cOMB").Caption = "Combinacion"
  GridEX1.Columns("Desc_cOMB").HeaderAlignment = jgexAlignCenter
  
  
  
  GridEX1.Columns("Merma").Width = 1000
  GridEX1.Columns("Merma").Caption = "Merma"
  GridEX1.Columns("Merma").HeaderAlignment = jgexAlignCenter
  
  
  
  
  
  
  
  
  
  
  
  
  
  
  
End Sub




