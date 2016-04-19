VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form Frm_CostoTelas_Det2 
   Caption         =   "Ver Detalle Crudo"
   ClientHeight    =   4605
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10170
   LinkTopic       =   "Form2"
   ScaleHeight     =   4605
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
      Column(1)       =   "Frm_CostoTelas_Det2.frx":0000
      Column(2)       =   "Frm_CostoTelas_Det2.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_CostoTelas_Det2.frx":016C
      FormatStyle(2)  =   "Frm_CostoTelas_Det2.frx":02A4
      FormatStyle(3)  =   "Frm_CostoTelas_Det2.frx":0354
      FormatStyle(4)  =   "Frm_CostoTelas_Det2.frx":0408
      FormatStyle(5)  =   "Frm_CostoTelas_Det2.frx":04E0
      FormatStyle(6)  =   "Frm_CostoTelas_Det2.frx":0598
      ImageCount      =   0
      PrinterProperties=   "Frm_CostoTelas_Det2.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   7560
      TabIndex        =   1
      Top             =   3960
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_CostoTelas_Det2.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_CostoTelas_Det2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sSer_OrdComp As String
Public scod_ordcomp As String
Public scod_tela As String
Public sModelo As String

Public Sub Cargar_Grid()
On Error GoTo Fall
''''CODIGO DURO'''
Dim ano As String
Dim mes As String
ano = "2012"
mes = "12"
''''''''''''''''''
Dim strSQL As String
If sModelo = "T" Then
    strSQL = "lg_muestra_detalle_ordenes_tinto_post_pendientes_costos '" & ano & "','" & mes & "','" & sSer_OrdComp & "','" & scod_ordcomp & "','" & scod_tela & "'"
Else
    strSQL = "lg_muestra_detalle_ordenes_tejeduria_pendientes_costos '" & ano & "','" & mes & "','" & sSer_OrdComp & "','" & scod_ordcomp & "'"
End If
    Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Me.GridEX1.Columns("tipo").Visible = False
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
    Case "DETALLE"
        Frm_CostoTelas_Det3.sCod_Almacen = Left(GridEX1.Value(Me.GridEX1.Columns("Almacen").Index), 2)
        Frm_CostoTelas_Det3.sCod_Lote = Me.GridEX1.Value(Me.GridEX1.Columns("Lote").Index)
        Frm_CostoTelas_Det3.Cargar_Grid
        Frm_CostoTelas_Det3.Show 1
    Case "SALIR"
        Unload Me
End Select
End Sub
