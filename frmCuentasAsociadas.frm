VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmCuentasAsociadas 
   Caption         =   "Cuentas asociadas"
   ClientHeight    =   6915
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5460
   LinkTopic       =   "Form1"
   ScaleHeight     =   6915
   ScaleWidth      =   5460
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   "Busqueda"
      Height          =   855
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   5175
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "Buscar"
         Height          =   495
         Left            =   3960
         TabIndex        =   1
         Top             =   240
         Width           =   975
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   1320
         MaxLength       =   4
         TabIndex        =   0
         Top             =   330
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Año :"
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame Frame1 
      Height          =   4935
      Left            =   120
      TabIndex        =   3
      Top             =   1080
      Width           =   5175
      Begin GridEX20.GridEX GridEX1 
         Height          =   4545
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   4920
         _ExtentX        =   8678
         _ExtentY        =   8017
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmCuentasAsociadas.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmCuentasAsociadas.frx":0352
         Column(2)       =   "frmCuentasAsociadas.frx":041A
         FormatStylesCount=   8
         FormatStyle(1)  =   "frmCuentasAsociadas.frx":04BE
         FormatStyle(2)  =   "frmCuentasAsociadas.frx":05F6
         FormatStyle(3)  =   "frmCuentasAsociadas.frx":06A6
         FormatStyle(4)  =   "frmCuentasAsociadas.frx":075A
         FormatStyle(5)  =   "frmCuentasAsociadas.frx":0832
         FormatStyle(6)  =   "frmCuentasAsociadas.frx":08EA
         FormatStyle(7)  =   "frmCuentasAsociadas.frx":09CA
         FormatStyle(8)  =   "frmCuentasAsociadas.frx":0E82
         ImageCount      =   1
         ImagePicture(1) =   "frmCuentasAsociadas.frx":12CE
         PrinterProperties=   "frmCuentasAsociadas.frx":1620
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1440
      TabIndex        =   2
      Top             =   6240
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmCuentasAsociadas.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmCuentasAsociadas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSql As String

Private Sub cmdBuscar_Click()

    If Trim(txtAno.Text) = "" Then Exit Sub

    Call Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    
        Case "VERASPECTOS"
            
            If GridEX1.RowCount = 0 Then Exit Sub
            
            Load frmCuentasAsociadas_Aspectos
            Set frmCuentasAsociadas_Aspectos.oParent = Me
            
            frmCuentasAsociadas_Aspectos.sCod_Area_Costos = Trim(GridEX1.Value(GridEX1.Columns("Cod_Area_Costos").Index))
            frmCuentasAsociadas_Aspectos.sAno = Trim(txtAno.Text)
            
            frmCuentasAsociadas_Aspectos.Buscar
            
            frmCuentasAsociadas_Aspectos.Show vbModal
            
        Case "SALIR"
        
            Unload Me
        
    End Select
End Sub

Public Sub Buscar()
On Error GoTo hand

  VB.Screen.MousePointer = vbHourglass
  
  strSql = "COSTOS_MUESTRA_AREAS_COSTOS_A_DISTRIBUIR '" & Trim(txtAno.Text) & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
  
  GridEX1.Columns("Cod_Area_Costos").Caption = "Area Costo"
  GridEX1.Columns("Cod_Area_Costos").Width = 1200
  
  GridEX1.Columns("Descripcion").Caption = "Descripcion"
  GridEX1.Columns("Descripcion").Width = 2500
  
  VB.Screen.MousePointer = 0
Exit Sub

Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub


Private Sub txtAno_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 13 Then
    
        cmdBuscar.SetFocus
    
    Else
    
        Call SoloNumeros(txtAno, KeyAscii, False, 0, 4)
    
    End If
End Sub
