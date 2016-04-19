VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmAnaliticaOP 
   Caption         =   "Analitica Costo Manufactura por OP"
   ClientHeight    =   6285
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11370
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6285
   ScaleWidth      =   11370
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4320
      TabIndex        =   1
      Top             =   5640
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmAnaliticaOP.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX gridEX1 
      Height          =   3945
      Left            =   120
      TabIndex        =   10
      Top             =   1560
      Width           =   11040
      _ExtentX        =   19473
      _ExtentY        =   6959
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ReadOnly        =   -1  'True
      ContScroll      =   -1  'True
      AllowColumnDrag =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmAnaliticaOP.frx":0091
      Column(2)       =   "FrmAnaliticaOP.frx":0159
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmAnaliticaOP.frx":01FD
      FormatStyle(2)  =   "FrmAnaliticaOP.frx":0335
      FormatStyle(3)  =   "FrmAnaliticaOP.frx":03E5
      FormatStyle(4)  =   "FrmAnaliticaOP.frx":0499
      FormatStyle(5)  =   "FrmAnaliticaOP.frx":0571
      FormatStyle(6)  =   "FrmAnaliticaOP.frx":0629
      ImageCount      =   0
      PrinterProperties=   "FrmAnaliticaOP.frx":0709
   End
   Begin VB.Label Label8 
      Caption         =   "Precio FOB (S/.):"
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
      Left            =   8640
      TabIndex        =   9
      Top             =   1080
      Width           =   1575
   End
   Begin VB.Label LblFOB 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0C0C0&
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
      Height          =   375
      Left            =   10320
      TabIndex        =   8
      Top             =   960
      Width           =   855
   End
   Begin VB.Label Label6 
      Caption         =   "Prendas Despachadas % :"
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
      Left            =   5040
      TabIndex        =   7
      Top             =   1080
      Width           =   2175
   End
   Begin VB.Label LblPrendasDesp 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0C0C0&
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
      Height          =   375
      Left            =   7320
      TabIndex        =   6
      Top             =   960
      Width           =   855
   End
   Begin VB.Label Label4 
      Caption         =   "Prendas Habilitadas % :"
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
      Top             =   1080
      Width           =   1935
   End
   Begin VB.Label LblPrendasHab 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0C0C0&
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
      Height          =   375
      Left            =   3840
      TabIndex        =   4
      Top             =   960
      Width           =   855
   End
   Begin VB.Label LblOP 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0C0C0&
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
      Height          =   375
      Left            =   600
      TabIndex        =   3
      Top             =   960
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "OP :"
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
      TabIndex        =   2
      Top             =   1080
      Width           =   495
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Analitica Costo Manufactura por O/P (Soles)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   3240
      TabIndex        =   0
      Top             =   120
      Width           =   5535
   End
End
Attribute VB_Name = "FrmAnaliticaOP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public OP As String
Public SCod_Fabrica As String

Public Sub CARGAR()
Dim strSQL As String


strSQL = "COSTOS_ANALITICO_MANUFACTURA_POR_OP '" & OP & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("ANO_MES").Width = 800
GridEX1.Columns("ANO_MES").Caption = "AÑO-MES"

GridEX1.Columns("COD_ORDPRO").Width = 0

GridEX1.Columns("SALDO_INICIAL").Caption = "SALDO INICIAL"
GridEX1.Columns("MANO_OBRA").Caption = "MANO OBRA"
GridEX1.Columns("SERVICIOS_CONFECCION").Caption = "SERVICIOS"

GridEX1.Columns("COSTOS_INDIRECTOS").Caption = "COSTOS INDIRECTOS"
GridEX1.Columns("INGRESOS_APT").Caption = "INGRESOS APT"
GridEX1.Columns("DEVOLUCIONES_APT").Caption = "DEVOLUCIONES APT"
GridEX1.Columns("SERVICIOS_CONFECCION").Caption = "SERVICIOS_CONFECCION"
GridEX1.Columns("TOTAL_CALCULADO").Caption = "TOTAL CALCULADO"
GridEX1.Columns("SALDO_SOLES").Caption = "SALDO SOLES"
GridEX1.Columns("LAVANDERIA").Caption = "LAVANDERIA"
GridEX1.Columns("disponible").Caption = "DISPONIBLE"

End Sub


Sub Reporte_AnaliticaOP()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    
    '''strSQL = "COSTOS_ANALITICO_MANUFACTURA_POR_OP '" & GridEX1.Value(GridEX1.Columns("OP").Index) & "'"
    strSQL = "COSTOS_ANALITICO_MANUFACTURA_POR_OP '" & OP & "'"

    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptAnaliticaOP.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, LblPrendasHab.Caption, LblPrendasDesp.Caption, LblFOB.Caption
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Form_Load()
    LblOP.Caption = OP
    GridEX1.ReadOnly = True
    LblFOB.Caption = DevuelveCampo("SELECT dbo.TG_OBTIENE_PRECIO_FOB_OP('" & SCod_Fabrica & "','" & OP & "')", cCONNECT)
    LblPrendasHab.Caption = DevuelveCampo("SELECT dbo.cf_muestra_porcentaje_avance_manufactura_op_corte('" & OP & "')", cCONNECT)
    LblPrendasDesp.Caption = DevuelveCampo("SELECT dbo.cf_muestra_porcentaje_avance_manufactura_op_despacho('" & OP & "')", cCONNECT)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte_AnaliticaOP
        Case "SALIR"
            Unload Me
    End Select
End Sub
