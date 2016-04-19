VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmStockNegativo_Teje 
   Caption         =   "Stock Negativo"
   ClientHeight    =   6030
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8880
   LinkTopic       =   "Form1"
   ScaleHeight     =   6030
   ScaleWidth      =   8880
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtMes 
      BackColor       =   &H00C0C000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   3600
      Locked          =   -1  'True
      TabIndex        =   8
      Top             =   960
      Width           =   735
   End
   Begin VB.TextBox TxtAnio 
      BackColor       =   &H00C0C000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1080
      Locked          =   -1  'True
      TabIndex        =   6
      Top             =   960
      Width           =   735
   End
   Begin VB.TextBox TxtAlmacen 
      BackColor       =   &H00C0C000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1080
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   600
      Width           =   7575
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   495
      Left            =   3840
      TabIndex        =   2
      Top             =   5400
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
      Height          =   3975
      Left            =   120
      TabIndex        =   0
      Top             =   1320
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   7011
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
      Column(1)       =   "FrmStockNegativo_Teje.frx":0000
      Column(2)       =   "FrmStockNegativo_Teje.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmStockNegativo_Teje.frx":016C
      FormatStyle(2)  =   "FrmStockNegativo_Teje.frx":02A4
      FormatStyle(3)  =   "FrmStockNegativo_Teje.frx":0354
      FormatStyle(4)  =   "FrmStockNegativo_Teje.frx":0408
      FormatStyle(5)  =   "FrmStockNegativo_Teje.frx":04E0
      FormatStyle(6)  =   "FrmStockNegativo_Teje.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmStockNegativo_Teje.frx":0678
   End
   Begin VB.Label Label4 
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
      Left            =   2640
      TabIndex        =   7
      Top             =   960
      Width           =   855
   End
   Begin VB.Label Label3 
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
      Left            =   120
      TabIndex        =   5
      Top             =   960
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "Almacén :"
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
      Left            =   120
      TabIndex        =   3
      Top             =   600
      Width           =   855
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Stock Negativo"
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
      Left            =   3240
      TabIndex        =   1
      Top             =   120
      Width           =   2535
   End
End
Attribute VB_Name = "FrmStockNegativo_Teje"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public oParent As Object

Public Sub Cargar()
    Dim strSQL As String
    strSQL = "COSTOS_REVISA_NEGATIVOS_Stocks_Mensuales_Valorizados_Tela_Cruda_Tejeduria '" & Left(TxtAlmacen.Text, 2) & "','" & TxtAnio.Text & "','" & TxtMes.Text & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
       
    GridEX1.Columns("stock_kilos").Width = 800
    GridEX1.Columns("Stock_Valorizado_soles").Width = 1200

    GridEX1.Columns("Stock_kilos").Caption = "Kilos"
    GridEX1.Columns("Stock_Valorizado_soles").Caption = "Valorizado (S/.)"
End Sub

Private Sub Form_Load()
    Dim oFrm As New Frm_Toolbar
    oFrm.CambiarContenedor Me
    Set oFrm = Nothing
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "SALIR"
            Unload Me
    End Select
End Sub
