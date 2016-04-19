VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmValTinHilosCosto 
   Caption         =   "Salidas Valorizadas Tinto Hilos por Centro de Costos"
   ClientHeight    =   1845
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5580
   LinkTopic       =   "Form1"
   ScaleHeight     =   1845
   ScaleWidth      =   5580
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraAnoMes 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   240
      TabIndex        =   3
      Top             =   120
      Width           =   5055
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   1680
         MaxLength       =   4
         TabIndex        =   0
         Top             =   360
         Width           =   735
      End
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   3240
         MaxLength       =   2
         TabIndex        =   1
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label3 
         Caption         =   "Mes: "
         Height          =   255
         Left            =   2760
         TabIndex        =   5
         Top             =   390
         Width           =   375
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año: "
         Height          =   195
         Left            =   1200
         TabIndex        =   4
         Top             =   390
         Width           =   375
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1680
      TabIndex        =   2
      Top             =   1200
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmValTinHilosCosto.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   1200
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmValTinHilosCosto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String

Private Sub Form_Load()
txtAno.Text = Format(Date, "yyyy")
txtMes.Text = Format(Date, "MM")
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo hand
Select Case ActionName
Case "IMPRIMIR"
  ImprimirReporte
Case "CANCELAR"
Unload Me
End Select
 
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub

 Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " EXEC costos_muestra_salidas_valorizadas_tint_hilos_mensual_centro_costo '" & txtAno.Text & "','" & txtMes.Text & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.workbooks.Open vRuta & "\Rpt_Valorizacion_Tinto_Hilos_Centro_Costo.XLT"
    oo.Visible = True
    oo.displayalerts = False
    oo.run "Reporte", Adors1, rutaLogo, txtAno.Text, txtMes.Text
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

Private Sub txtAno_GotFocus()
SelectionText txtAno
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}", True

End Sub

Private Sub txtMes_GotFocus()
SelectionText txtMes
End Sub

Private Sub txtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}", True

End Sub


