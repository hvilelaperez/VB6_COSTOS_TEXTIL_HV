VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form FrmMuestraStockHilados_NET_Movimientos 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7440
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11985
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7440
   ScaleWidth      =   11985
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   10920
      TabIndex        =   6
      Top             =   6990
      Width           =   1035
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   9870
      TabIndex        =   5
      Top             =   6990
      Width           =   1035
   End
   Begin GridEX20.GridEX grxDatos 
      Height          =   6510
      Left            =   0
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   450
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   11483
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmMuestraStockHilados_NET_Movimientos.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmMuestraStockHilados_NET_Movimientos.frx":0352
      Column(2)       =   "FrmMuestraStockHilados_NET_Movimientos.frx":041A
      FormatStylesCount=   10
      FormatStyle(1)  =   "FrmMuestraStockHilados_NET_Movimientos.frx":04BE
      FormatStyle(2)  =   "FrmMuestraStockHilados_NET_Movimientos.frx":05F6
      FormatStyle(3)  =   "FrmMuestraStockHilados_NET_Movimientos.frx":06A6
      FormatStyle(4)  =   "FrmMuestraStockHilados_NET_Movimientos.frx":075A
      FormatStyle(5)  =   "FrmMuestraStockHilados_NET_Movimientos.frx":0832
      FormatStyle(6)  =   "FrmMuestraStockHilados_NET_Movimientos.frx":08EA
      FormatStyle(7)  =   "FrmMuestraStockHilados_NET_Movimientos.frx":09CA
      FormatStyle(8)  =   "FrmMuestraStockHilados_NET_Movimientos.frx":0E82
      FormatStyle(9)  =   "FrmMuestraStockHilados_NET_Movimientos.frx":12CE
      FormatStyle(10) =   "FrmMuestraStockHilados_NET_Movimientos.frx":1362
      ImageCount      =   1
      ImagePicture(1) =   "FrmMuestraStockHilados_NET_Movimientos.frx":13F6
      PrinterProperties=   "FrmMuestraStockHilados_NET_Movimientos.frx":1748
   End
   Begin VB.Label lblOT 
      Appearance      =   0  'Flat
      BackColor       =   &H80000018&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   345
      Left            =   10245
      TabIndex        =   4
      Top             =   90
      Width           =   1695
   End
   Begin VB.Label lblAlmacen 
      Appearance      =   0  'Flat
      BackColor       =   &H80000018&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   345
      Left            =   975
      TabIndex        =   3
      Top             =   97
      Width           =   7335
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "OT - Secuencia"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   8745
      TabIndex        =   2
      Top             =   165
      Width           =   1455
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Almacén"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   60
      TabIndex        =   1
      Top             =   172
      Width           =   840
   End
End
Attribute VB_Name = "FrmMuestraStockHilados_NET_Movimientos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public OT As String
Public SECUENCIA As Integer

Private strSQL As String

Private Sub Form_Load()
    strSQL = "HI_MUESTRA_DETALLE_KARDEX '" & OT & "', " & CStr(SECUENCIA)
    Set grxDatos.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
End Sub

Private Sub cmdImprimir_Click()
    If grxDatos.RowCount = 0 Then Exit Sub
    Dim oo As Object
    Dim sRutaLogo As String
    Dim sTitulo As String
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\rptMovimientosHilanderia.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    sTitulo = "[ " & Trim(lblAlmacen.Caption) & " ] - " & lblOT.Caption

    oo.Run "reporte", sRutaLogo, grxDatos.ADORecordset, sTitulo
    Set oo = Nothing
    Exit Sub

Errox:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub
