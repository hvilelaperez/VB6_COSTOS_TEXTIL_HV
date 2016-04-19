VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_CostoTelas_Det3 
   Caption         =   "Ver Detalle Materia Prima"
   ClientHeight    =   4515
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10170
   LinkTopic       =   "Form1"
   ScaleHeight     =   4515
   ScaleWidth      =   10170
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   3855
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10095
      _ExtentX        =   17806
      _ExtentY        =   6800
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_CostoTelas_Det3.frx":0000
      Column(2)       =   "Frm_CostoTelas_Det3.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_CostoTelas_Det3.frx":016C
      FormatStyle(2)  =   "Frm_CostoTelas_Det3.frx":02A4
      FormatStyle(3)  =   "Frm_CostoTelas_Det3.frx":0354
      FormatStyle(4)  =   "Frm_CostoTelas_Det3.frx":0408
      FormatStyle(5)  =   "Frm_CostoTelas_Det3.frx":04E0
      FormatStyle(6)  =   "Frm_CostoTelas_Det3.frx":0598
      ImageCount      =   0
      PrinterProperties=   "Frm_CostoTelas_Det3.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   8880
      TabIndex        =   1
      Top             =   3960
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
End
Attribute VB_Name = "Frm_CostoTelas_Det3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sCod_Almacen As String
Public sCod_Lote As String

Public Sub Cargar_Grid()
On Error GoTo Fall
''''CODIGO DURO'''
Dim ano As String
Dim mes As String
ano = "2020"
mes = "12"
''''''''''''''''''
Dim strSQL As String
    strSQL = "costos_lg_muestra_trazabilidad_crudo_tenido_post '" & sCod_Almacen & "','" & sCod_Lote & "'"
    Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Exit Sub
Fall:
    MsgBox err.Description
End Sub

Private Sub Form_Load()
Dim sSeguridad As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "SALIR"
    Unload Me
End Select

End Sub
