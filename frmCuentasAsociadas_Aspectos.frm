VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmCuentasAsociadas_Aspectos 
   Caption         =   "Areas Aspectos Costos a Distribuir"
   ClientHeight    =   7770
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6270
   LinkTopic       =   "Form1"
   ScaleHeight     =   7770
   ScaleWidth      =   6270
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   6735
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6015
      Begin GridEX20.GridEX GridEX1 
         Height          =   6345
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   5760
         _ExtentX        =   10160
         _ExtentY        =   11192
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmCuentasAsociadas_Aspectos.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmCuentasAsociadas_Aspectos.frx":0352
         Column(2)       =   "frmCuentasAsociadas_Aspectos.frx":041A
         FormatStylesCount=   8
         FormatStyle(1)  =   "frmCuentasAsociadas_Aspectos.frx":04BE
         FormatStyle(2)  =   "frmCuentasAsociadas_Aspectos.frx":05F6
         FormatStyle(3)  =   "frmCuentasAsociadas_Aspectos.frx":06A6
         FormatStyle(4)  =   "frmCuentasAsociadas_Aspectos.frx":075A
         FormatStyle(5)  =   "frmCuentasAsociadas_Aspectos.frx":0832
         FormatStyle(6)  =   "frmCuentasAsociadas_Aspectos.frx":08EA
         FormatStyle(7)  =   "frmCuentasAsociadas_Aspectos.frx":09CA
         FormatStyle(8)  =   "frmCuentasAsociadas_Aspectos.frx":0E82
         ImageCount      =   1
         ImagePicture(1) =   "frmCuentasAsociadas_Aspectos.frx":12CE
         PrinterProperties=   "frmCuentasAsociadas_Aspectos.frx":1620
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1920
      TabIndex        =   2
      Top             =   7080
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmCuentasAsociadas_Aspectos.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmCuentasAsociadas_Aspectos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sCod_Area_Costos As String
Public sAno As String
Public strSql As String
Public oParent As Object

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    
        Case "VERCUENTAS"
            
            If GridEX1.RowCount = 0 Then Exit Sub
            
            Load frmCuentasAsociadas_AspectosAnual
            Set frmCuentasAsociadas_AspectosAnual.oParent = Me
            
            frmCuentasAsociadas_AspectosAnual.sAno = Trim(sAno)
            frmCuentasAsociadas_AspectosAnual.sCod_Area_Costos = Trim(sCod_Area_Costos)
            frmCuentasAsociadas_AspectosAnual.sCod_Aspecto = Trim(GridEX1.Value(GridEX1.Columns("Aspecto").Index))
            
            frmCuentasAsociadas_AspectosAnual.Buscar
            
            frmCuentasAsociadas_AspectosAnual.Show vbModal
        
        Case "SALIR"
    
            Unload Me
    
    End Select
End Sub

Public Sub Buscar()
On Error GoTo hand

  VB.Screen.MousePointer = vbHourglass
  
  strSql = "COSTOS_MUESTRA_AREAS_aspectos_COSTOS_A_DISTRIBUIR '" & Trim(sAno) & "','" & Trim(sCod_Area_Costos) & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
  
  GridEX1.Columns("Aspecto").Caption = "Aspecto"
  GridEX1.Columns("Aspecto").Width = "1200"
  
  GridEX1.Columns("Descripcion").Caption = "Descripcion"
  GridEX1.Columns("Descripcion").Width = "3500"
  
  VB.Screen.MousePointer = 0
Exit Sub

Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub
