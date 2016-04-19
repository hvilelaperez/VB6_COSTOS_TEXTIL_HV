VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmEvoCosAnualUDPTextil 
   Caption         =   "Evolucion Costos Anual UDP-Desarrollo Textil"
   ClientHeight    =   2370
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5460
   LinkTopic       =   "Form1"
   ScaleHeight     =   2370
   ScaleWidth      =   5460
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   240
      TabIndex        =   1
      Top             =   120
      Width           =   4935
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   2040
         MaxLength       =   4
         TabIndex        =   0
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año: "
         Height          =   195
         Left            =   1560
         TabIndex        =   2
         Top             =   600
         Width           =   375
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   840
      TabIndex        =   3
      Top             =   1680
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmEvoCosAnualUDPTextil.frx":0000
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
      Top             =   2640
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmEvoCosAnualUDPTextil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String

Private Sub Form_Load()
txtAno.Text = Format(Date, "yyyy")
End Sub


 Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " EXEC GERENCIAL_COSTOS_COSTOS_DESARROLLO_UDP_MO_TELAS_AVIOS '" & txtAno.Text & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Evo_Costos_Anual_UDP_DesarrolloTextil.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAno.Text
Set oo = Nothing
 
Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        ImprimirReporte
        
    Case "CANCELAR"
        Unload Me
        
    Case "VERDETALLETELA"
        Load frmReporteDetalleEvoCostAnuUDP
            frmReporteDetalleEvoCostAnuUDP.sAnio = txtAno.Text
            frmReporteDetalleEvoCostAnuUDP.Show 1
        Set frmReporteDetalleEvoCostAnuUDP = Nothing
End Select
End Sub




Private Sub TxtAno_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
  FunctButt1.SetFocus
 Else

   Call SoloNumeros(txtAno, KeyAscii)
 End If
End Sub
