VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmStockConfecciones 
   Caption         =   "Stock de Confeccciones"
   ClientHeight    =   2550
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3615
   LinkTopic       =   "Form1"
   ScaleHeight     =   2550
   ScaleWidth      =   3615
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   3375
      Begin VB.OptionButton optAcabados 
         Caption         =   "Acabados"
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   1440
         Width           =   2895
      End
      Begin VB.OptionButton optcostura2 
         Caption         =   "Costura Segundo Nivel"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   1080
         Width           =   2895
      End
      Begin VB.OptionButton optCostura 
         Caption         =   "Costura"
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   720
         Width           =   2895
      End
      Begin VB.OptionButton optcorte 
         Caption         =   "Corte"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Value           =   -1  'True
         Width           =   2895
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   577
      TabIndex        =   5
      Top             =   1920
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmStockConfecciones.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   1920
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmStockConfecciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sopcion As String
Public CODIGO As String
Public DESCRIPCION As String
Dim strSQL As String
Dim sTitulo As String

Private Sub Form_Load()
    sopcion = "CO"
    sTitulo = "Corte"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Reporte()
    Dim oRs As New Recordset
    Dim sPeriodo As String
    
    On Error GoTo SALTO_ERROR

    strSQL = "EXEC costos_muestra_stock_confecciones '" & sopcion & "'"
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
    If sopcion = "CO" Then
        oo.Workbooks.Open vRuta & "\rptStockConfeccionesCorte.XLT"
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "reporte", sRutaLogo, oRs, sTitulo
    ElseIf sopcion = "CS" Or sopcion = "C2" Then
        oo.Workbooks.Open vRuta & "\rptStockConfeccionesCostura.XLT"
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "reporte", sRutaLogo, oRs, sTitulo
    ElseIf sopcion = "AC" Then
        oo.Workbooks.Open vRuta & "\rptStockConfeccionesAcabados.XLT"
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "reporte", sRutaLogo, oRs, sTitulo
    End If
    Set oo = Nothing
    
    Exit Sub
SALTO_ERROR:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
    


End Sub

Private Sub optAcabados_Click()
  sopcion = "AC"
  sTitulo = "Acabados"
End Sub

Private Sub optcorte_Click()
  sopcion = "CO"
  sTitulo = "Corte"
End Sub

Private Sub optCostura_Click()
  sopcion = "CS"
  sTitulo = "Costura"
End Sub

Private Sub optcostura2_Click()
  sopcion = "C2"
  sTitulo = "Costura Segundo Nivel"
End Sub
