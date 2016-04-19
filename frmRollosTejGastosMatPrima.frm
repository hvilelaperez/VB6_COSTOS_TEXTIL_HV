VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmRollosTejGastosMatPrima 
   Caption         =   "Rollos Tejeduria sin Gatos de Materima Prima Asignada"
   ClientHeight    =   2115
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2115
   ScaleWidth      =   6000
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   5895
      Begin VB.TextBox txtAno 
         Height          =   330
         Left            =   1800
         TabIndex        =   0
         Top             =   360
         Width           =   570
      End
      Begin VB.TextBox txtmes 
         Height          =   330
         Left            =   3360
         TabIndex        =   1
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   1200
         TabIndex        =   4
         Top             =   435
         Width           =   330
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Mes :"
         Height          =   195
         Left            =   2640
         TabIndex        =   3
         Top             =   435
         Width           =   390
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1680
      TabIndex        =   5
      Top             =   1440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmRollosTejGastosMatPrima.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   360
      Top             =   1680
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRollosTejGastosMatPrima"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Public strSQL As String

Private Sub Form_Load()
txtAno.Text = Format(Date, "yyyy")
txtmes.Text = Format(Date, "MM")

End Sub



 Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " EXEC COSTOS_encuentra_rollos_sin_costo_materia_prima_asignado '" & txtAno.Text & "','" & txtmes.Text & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Rollos_Tej_Mat_Prima_Asiganada.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAno.Text, txtmes.Text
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
        Call ImprimirReporte
       
        
    Case "CANCELAR"
        Unload Me
    End Select
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
   txtmes.SetFocus
 Else

   Call SoloNumeros(txtAno, KeyAscii, True, 0, 4)
 End If
End Sub

Private Sub TxtMes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
   FunctButt1.SetFocus
  Else
  Call SoloNumeros(txtmes, KeyAscii, False, 0, 2)
 End If
End Sub

