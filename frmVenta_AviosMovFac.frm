VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmVenta_AviosMovFac 
   Caption         =   "Venta Avios - Mensual (Mov. vs Factura)"
   ClientHeight    =   1545
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5100
   LinkTopic       =   "Form1"
   ScaleHeight     =   1545
   ScaleWidth      =   5100
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraAnoMes 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   735
      Left            =   705
      TabIndex        =   0
      Top             =   120
      Width           =   3735
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   2520
         MaxLength       =   2
         TabIndex        =   2
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   960
         MaxLength       =   4
         TabIndex        =   1
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año: "
         Height          =   195
         Left            =   480
         TabIndex        =   4
         Top             =   270
         Width           =   375
      End
      Begin VB.Label Label3 
         Caption         =   "Mes: "
         Height          =   255
         Left            =   2040
         TabIndex        =   3
         Top             =   270
         Width           =   375
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1440
      TabIndex        =   5
      Top             =   960
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmVenta_AviosMovFac.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   960
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmVenta_AviosMovFac"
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

strSQL = " EXEC lg_revisa_venta_items_factura_ano_mes '" & txtAno.Text & "','" & txtMes.Text & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Venta_Avios_Mensual_Mov.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAno.Text, txtMes.Text
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}", True

End Sub

Private Sub txtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}", True

End Sub

