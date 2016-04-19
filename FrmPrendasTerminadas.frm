VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmPrendasTerminadas 
   Caption         =   "Margen Bruto Prendas Terminadas"
   ClientHeight    =   2520
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4185
   LinkTopic       =   "Form1"
   ScaleHeight     =   2520
   ScaleWidth      =   4185
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1965
      Left            =   195
      TabIndex        =   2
      Top             =   0
      Width           =   3795
      Begin VB.OptionButton optcliente 
         Caption         =   "Cliente"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   6
         Top             =   1122
         Width           =   3075
      End
      Begin VB.OptionButton optdetallado 
         Caption         =   "Detallado"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   5
         Top             =   840
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.TextBox txtMes 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2160
         MaxLength       =   2
         TabIndex        =   1
         Top             =   233
         Width           =   525
      End
      Begin VB.TextBox txtAno 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   570
         TabIndex        =   0
         Top             =   233
         Width           =   765
      End
      Begin VB.OptionButton optPrenda 
         Caption         =   "Tipo Prenda"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   4
         Top             =   1404
         Width           =   2505
      End
      Begin VB.OptionButton optPaisDestino 
         Caption         =   "Por Pais-Destino"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   3
         Top             =   1686
         Width           =   2655
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Mes"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   1560
         TabIndex        =   8
         Top             =   270
         Width           =   360
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   7
         Top             =   270
         Width           =   330
      End
      Begin VB.Line Line1 
         X1              =   120
         X2              =   3540
         Y1              =   600
         Y2              =   600
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   420
      Left            =   765
      TabIndex        =   9
      Top             =   2040
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   741
      Custom          =   $"FrmPrendasTerminadas.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   400
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   2040
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmPrendasTerminadas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sopcion As String
Public Codigo As String
Public Descripcion As String
Public snumcorre As String
Private strSQL As String

Private Sub Form_Load()
    txtAno.Text = Year(Date)
    txtMes.Text = StrZero(Month(Date), 2)
    sopcion = "1"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR": Reporte
        Case "SALIR": Unload Me
    End Select
End Sub

Private Sub optcliente_Click()
    sopcion = "2"
End Sub

Private Sub optdetallado_Click()
    sopcion = "1"
End Sub

Private Sub optPaisDestino_Click()
    sopcion = "4"
End Sub

Private Sub optPrenda_Click()
    sopcion = "3"
End Sub

Sub Reporte()
    Dim oRs As New Recordset
    Dim sPeriodo As String
    Dim sTitulo As String
    
    On Error GoTo SALTO_ERROR
    
    strSQL = "EXEC Gerencial_Costos_Margen_Bruto_Prendas_Terminadas '" & sopcion & "', '" & txtAno.Text & "', '" & txtMes.Text & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos bajo los" & vbNewLine & "criterios indicados......", vbExclamation
        Exit Sub
    End If
    Dim oo As Object
    Dim sRutaLogo As String

    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    If optdetallado.Value = True Then
        sTitulo = "Año: " & txtAno.Text & "  Mes :" & txtMes.Text
        oo.Workbooks.Open vRuta & "\rptMargenBrutoPrendasTerminadas.XLT"
    ElseIf optcliente.Value = True Then
        sTitulo = "Año: " & txtAno.Text & "  Mes :" & txtMes.Text
        oo.Workbooks.Open vRuta & "\rptMargenBrutoPrendasTerminadas2.XLT"
    ElseIf optPrenda.Value = True Then
        sTitulo = "Año: " & txtAno.Text & "  Mes :" & txtMes.Text
        oo.Workbooks.Open vRuta & "\rptMargenBrutoPrendasTerminadas3.XLT"
    Else
        sTitulo = "Año: " & txtAno.Text & "  Mes :" & txtMes.Text
        oo.Workbooks.Open vRuta & "\rptMargenBrutoPrendasTerminadas4.XLT"
    End If
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    
    Exit Sub
SALTO_ERROR:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub
