VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmMovsNegativo 
   Caption         =   "Movimientos Negativo"
   ClientHeight    =   5085
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6675
   LinkTopic       =   "Form1"
   ScaleHeight     =   5085
   ScaleWidth      =   6675
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   495
      Left            =   4920
      TabIndex        =   2
      Top             =   4440
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   873
      Custom          =   "0~0~SALIR~True~True~&Salir~0~0~1~~0~False~False~&Salir~"
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2775
      Left            =   240
      TabIndex        =   0
      Top             =   1440
      Width           =   5895
      _ExtentX        =   10398
      _ExtentY        =   4895
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ScrollToolTipColumn=   ""
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmMovsNegativo.frx":0000
      Column(2)       =   "FrmMovsNegativo.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmMovsNegativo.frx":016C
      FormatStyle(2)  =   "FrmMovsNegativo.frx":02A4
      FormatStyle(3)  =   "FrmMovsNegativo.frx":0354
      FormatStyle(4)  =   "FrmMovsNegativo.frx":0408
      FormatStyle(5)  =   "FrmMovsNegativo.frx":04E0
      FormatStyle(6)  =   "FrmMovsNegativo.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmMovsNegativo.frx":0678
   End
   Begin VB.Label Label3 
      Caption         =   "Mes :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3360
      TabIndex        =   9
      Top             =   1080
      Width           =   855
   End
   Begin VB.Label LblMes 
      BackColor       =   &H80000010&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4200
      TabIndex        =   8
      Top             =   1080
      Width           =   735
   End
   Begin VB.Label Label4 
      Caption         =   "Almacen :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   7
      Top             =   720
      Width           =   855
   End
   Begin VB.Label LblCodAlmacen 
      BackColor       =   &H80000010&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1080
      TabIndex        =   6
      Top             =   720
      Width           =   735
   End
   Begin VB.Label LblAlmacen 
      BackColor       =   &H80000010&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1800
      TabIndex        =   5
      Top             =   720
      Width           =   3135
   End
   Begin VB.Label Label7 
      Caption         =   "Año :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   1080
      Width           =   855
   End
   Begin VB.Label LblAno 
      BackColor       =   &H80000010&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1080
      TabIndex        =   3
      Top             =   1080
      Width           =   735
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Movimiento Negativos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1440
      TabIndex        =   1
      Top             =   120
      Width           =   3495
   End
End
Attribute VB_Name = "FrmMovsNegativo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sano As String
Public SMes As String
Public SCodAlm As String
Public SAlm As String

Private Sub Form_Load()
LblCodAlmacen.Caption = SCodAlm
LblAlmacen.Caption = SAlm
LblAno.Caption = Sano
LblMes.Caption = SMes
End Sub

Public Sub Cargar()
Dim strSQL As String
strSQL = "COSTOS_VER_MOVIMIENTOS_STOCKS_NEGATIVOS_TELA_ACABADA '" & SCodAlm & "','" & Sano & "','" & SMes & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("NUM_MOVSTK").Caption = "MOV."
GridEX1.Columns("FEC_MOVSTK").Caption = "FECHA"
GridEX1.Columns("COD_ORDTRA").Caption = "ORD. TRAB."
GridEX1.Columns("COD_TELA").Caption = "COD. TELA"
GridEX1.Columns("KGS_MOVIMIENTO").Caption = "KILOGRAMOS"
GridEX1.Columns("CAN_KARDEX").Caption = "CANTIDAD"


End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "SALIR"
            Unload Me
    End Select
End Sub
