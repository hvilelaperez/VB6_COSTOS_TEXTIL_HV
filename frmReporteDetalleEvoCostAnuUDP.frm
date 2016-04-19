VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmReporteDetalleEvoCostAnuUDP 
   Caption         =   "REPORTE EVOLUCION COSTOS ANUAL UDP"
   ClientHeight    =   2040
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3750
   LinkTopic       =   "Form1"
   ScaleHeight     =   2040
   ScaleWidth      =   3750
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   360
      TabIndex        =   3
      Top             =   240
      Width           =   3015
      Begin VB.OptionButton optSoles 
         Caption         =   "Por Soles"
         Height          =   255
         Left            =   1680
         TabIndex        =   2
         Top             =   240
         Width           =   975
      End
      Begin VB.OptionButton optKilo 
         Caption         =   "Por Kilos"
         Height          =   255
         Left            =   240
         TabIndex        =   0
         Top             =   240
         Width           =   975
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   600
      TabIndex        =   1
      Top             =   1200
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmReporteDetalleEvoCostAnuUDP.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmReporteDetalleEvoCostAnuUDP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sopcion As String
Public sAnio As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        ImprimirReporte
        
    Case "CANCELAR"
        Unload Me
End Select
End Sub

Public Sub ImprimirReporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String

If optKilo Then
    sopcion = "K"
Else
    sopcion = "S"
End If

rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

''''strSQL = "EXEC costos_muestra_detalle_telas_udp_muestras_anual_cliente '" & frmEvoCosAnualUDPTextil.txtAno.Text & "', '" & sopcion & "'"
strSQL = "EXEC costos_muestra_detalle_telas_udp_muestras_anual_cliente '" & sAnio & "', '" & sopcion & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Evo_Costos_Anual_UDP_DesarrolloTextil2.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    '''oo.Run "Reporte", Adors1, rutaLogo, frmEvoCosAnualUDPTextil.txtAno.Text, sopcion
    oo.Run "Reporte", Adors1, rutaLogo, sAnio, sopcion
Set oo = Nothing
 
Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub
