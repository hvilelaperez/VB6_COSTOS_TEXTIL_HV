VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_CostoHiladoProTen_Det 
   Caption         =   "Costos Hilados Detallado en Proceso Tenido "
   ClientHeight    =   4725
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9960
   LinkTopic       =   "Form2"
   ScaleHeight     =   4725
   ScaleWidth      =   9960
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   4095
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   9735
      _ExtentX        =   17171
      _ExtentY        =   7223
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_CostoHiladoProTen_Det.frx":0000
      Column(2)       =   "Frm_CostoHiladoProTen_Det.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_CostoHiladoProTen_Det.frx":016C
      FormatStyle(2)  =   "Frm_CostoHiladoProTen_Det.frx":02A4
      FormatStyle(3)  =   "Frm_CostoHiladoProTen_Det.frx":0354
      FormatStyle(4)  =   "Frm_CostoHiladoProTen_Det.frx":0408
      FormatStyle(5)  =   "Frm_CostoHiladoProTen_Det.frx":04E0
      FormatStyle(6)  =   "Frm_CostoHiladoProTen_Det.frx":0598
      ImageCount      =   0
      PrinterProperties=   "Frm_CostoHiladoProTen_Det.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   8640
      TabIndex        =   1
      Top             =   4200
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
Attribute VB_Name = "Frm_CostoHiladoProTen_Det"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public ano As String
Public mes As String
Public vSer_Ordcomp As String
Public vCod_Ordcomp As String

Sub Cargar_Grid()
On Error GoTo Fall
Dim strSQL As String
    strSQL = "lg_muestra_detalle_ordenes_tejeduria_pendientes_costos '" & ano & "','" & mes & "','" & vSer_Ordcomp & "','" & vCod_Ordcomp & "'"
    Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Me.GridEX1.Columns("Tipo").Visible = False
    Exit Sub
Fall:
    MsgBox err.Description
End Sub

Private Sub Form_Load()
Dim sSeguridad As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Unload Me
End Sub
