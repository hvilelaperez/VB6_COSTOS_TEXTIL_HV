VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmErrores_Despachos_APt 
   Caption         =   "Errores de Despacho - APT"
   ClientHeight    =   9330
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9810
   LinkTopic       =   "Form1"
   ScaleHeight     =   9330
   ScaleWidth      =   9810
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   495
      Left            =   4200
      TabIndex        =   2
      Top             =   8760
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   873
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~1~~0~Falso~Falso~&Salir~"
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   7695
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   13573
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmErrores_Despachos_APt.frx":0000
      Column(2)       =   "FrmErrores_Despachos_APt.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmErrores_Despachos_APt.frx":016C
      FormatStyle(2)  =   "FrmErrores_Despachos_APt.frx":02A4
      FormatStyle(3)  =   "FrmErrores_Despachos_APt.frx":0354
      FormatStyle(4)  =   "FrmErrores_Despachos_APt.frx":0408
      FormatStyle(5)  =   "FrmErrores_Despachos_APt.frx":04E0
      FormatStyle(6)  =   "FrmErrores_Despachos_APt.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmErrores_Despachos_APt.frx":0678
   End
   Begin VB.Label LblFecha 
      Alignment       =   2  'Center
      Caption         =   "Label2"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2280
      TabIndex        =   3
      Top             =   480
      Width           =   5055
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Errores de Despacho - APT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3000
      TabIndex        =   0
      Top             =   120
      Width           =   3735
   End
End
Attribute VB_Name = "FrmErrores_Despachos_APt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sAnio As String
Public sMes As String
Public sOpcion As String

Public oparent As Object

Private Sub Form_Load()
    Dim oFrm As New Frm_Toolbar
    LblFecha.Caption = "Año : " & sAnio & " Mes :" & Fecha(sMes)

    oFrm.CambiarContenedor Me
    Set oFrm = Nothing
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "SALIR"
            Unload Me
    End Select
End Sub

Public Sub CARGAR()
On Error GoTo errGrabar
Dim strSQL As String

    strSQL = "EXEC costos_revisa_costos_despachos_apt_almacen_62 '" & sAnio & "','" & sMes & "','','S','" & sOpcion & "'"
    
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    

    
    If GridEX1.RowCount = 0 Then
        MsgBox "No hay Errores"
        oparent.flg_cargar = False
    End If
Exit Sub

errGrabar:
    MsgBox err.Description, vbCritical, "Grabar"
End Sub
