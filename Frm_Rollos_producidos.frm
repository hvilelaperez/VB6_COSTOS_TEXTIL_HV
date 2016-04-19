VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_Rollos_producidos 
   Caption         =   "Rollos  En Proceso Tejeduria Año/Mes"
   ClientHeight    =   7530
   ClientLeft      =   1350
   ClientTop       =   2310
   ClientWidth     =   13785
   LinkTopic       =   "Form1"
   ScaleHeight     =   7530
   ScaleWidth      =   13785
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   11160
      TabIndex        =   3
      Top             =   6960
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Rollos_producidos.frx":0000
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
      ForeColor       =   &H00C00000&
      Height          =   735
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   13575
      Begin VB.CommandButton Cmd_Buscar 
         Caption         =   "&Buscar"
         Height          =   375
         Left            =   12480
         TabIndex        =   2
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox txt_Mes 
         Height          =   285
         Left            =   2160
         MaxLength       =   2
         TabIndex        =   1
         Top             =   360
         Width           =   495
      End
      Begin VB.TextBox Txt_año 
         Height          =   285
         Left            =   720
         MaxLength       =   4
         TabIndex        =   0
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Mes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   1680
         TabIndex        =   7
         Top             =   405
         Width           =   360
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   405
         Width           =   345
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5895
      Left            =   120
      TabIndex        =   4
      Top             =   960
      Width           =   13575
      _ExtentX        =   23945
      _ExtentY        =   10398
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ScrollToolTipColumn=   ""
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_Rollos_producidos.frx":0090
      Column(2)       =   "Frm_Rollos_producidos.frx":0158
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Rollos_producidos.frx":01FC
      FormatStyle(2)  =   "Frm_Rollos_producidos.frx":0334
      FormatStyle(3)  =   "Frm_Rollos_producidos.frx":03E4
      FormatStyle(4)  =   "Frm_Rollos_producidos.frx":0498
      FormatStyle(5)  =   "Frm_Rollos_producidos.frx":0570
      FormatStyle(6)  =   "Frm_Rollos_producidos.frx":0628
      ImageCount      =   0
      PrinterProperties=   "Frm_Rollos_producidos.frx":0708
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   7440
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Rollos_producidos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Cmd_Buscar_Click()
If Txt_año.Text = "" Or txt_Mes = "" Then
    MsgBox "Error Falta Ingresar Un Dato", 16
Else
    BUSCAR
End If
End Sub

Sub BUSCAR()
 Dim strSQL As String
 On Error GoTo hand
  VB.Screen.MousePointer = vbHourglass
  
  
  strSQL = "tjo_deteccion_rollos_producidos_no_entregados_ano_mes '" & Txt_año & "','" & txt_Mes & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  CONFIGURA_GRID
  VB.Screen.MousePointer = 0
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub
Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Rpt_RollosProducidos.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Txt_año, txt_Mes, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Rollos " & err.Description, vbCritical, "Impresion"
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Reporte
Case "SALIR"
    Unload Me

End Select

End Sub



Private Sub Txt_año_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub



Private Sub txt_Mes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub CONFIGURA_GRID()
  GridEX1.FrozenColumns = 5
  GridEX1.ColumnHeaderHeight = 500
    
  GridEX1.Columns("OT").Width = 800
  GridEX1.Columns("OT").Caption = "OT"
  GridEX1.Columns("OT").HeaderAlignment = jgexAlignCenter
  
  GridEX1.Columns("Fec_produccion").Width = 1000
  GridEX1.Columns("Fec_produccion").Caption = "Fecha Produccion"
  GridEX1.Columns("Fec_produccion").HeaderAlignment = jgexAlignCenter
  
  GridEX1.Columns("Kgs_Producidos").Width = 1000
  GridEX1.Columns("Kgs_Producidos").Caption = "Kg Producidos"
  GridEX1.Columns("Kgs_Producidos").HeaderAlignment = jgexAlignCenter
  
  GridEX1.Columns("Codigo_Tela").Width = 1000
  GridEX1.Columns("Codigo_Tela").Caption = "Codigo Tela"
  GridEX1.Columns("Codigo_Tela").HeaderAlignment = jgexAlignCenter
  
  GridEX1.Columns("Nombre_Tela").Width = 2500
  GridEX1.Columns("Nombre_Tela").Caption = "Tela"
  GridEX1.Columns("Nombre_Tela").HeaderAlignment = jgexAlignCenter
  
  
  GridEX1.Columns("Hilados").Width = 1700
  GridEX1.Columns("Hilados").Caption = "Hilados"
  GridEX1.Columns("Hilados").HeaderAlignment = jgexAlignCenter
  
  GridEX1.Columns("Nom_Cliente").Width = 2500
  GridEX1.Columns("Nom_Cliente").Caption = "Cliente"
  GridEX1.Columns("Nom_Cliente").HeaderAlignment = jgexAlignCenter
   
  
  GridEX1.Columns("Descripcion").Width = 1200
  GridEX1.Columns("Descripcion").Caption = "Descripcion"
  GridEX1.Columns("Descripcion").HeaderAlignment = jgexAlignCenter
  
  GridEX1.Columns("Tipo").Width = 1500
  GridEX1.Columns("Tipo").Caption = "Tipo"
  GridEX1.Columns("Tipo").HeaderAlignment = jgexAlignCenter
  
  
  
  
  
  
  
  
  
  
  
  
  
  
End Sub




