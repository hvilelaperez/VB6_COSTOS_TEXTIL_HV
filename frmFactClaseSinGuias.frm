VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmFactClaseSinGuias 
   Caption         =   "Facturas Registradas en la Cuenta 63 Sin Guias"
   ClientHeight    =   2325
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5295
   LinkTopic       =   "Form1"
   ScaleHeight     =   2325
   ScaleWidth      =   5295
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   4935
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   1200
         MaxLength       =   4
         TabIndex        =   0
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   2760
         MaxLength       =   2
         TabIndex        =   1
         Top             =   600
         Width           =   615
      End
      Begin VB.Label Label3 
         Caption         =   "Mes: "
         Height          =   255
         Left            =   2280
         TabIndex        =   4
         Top             =   600
         Width           =   375
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año: "
         Height          =   195
         Left            =   720
         TabIndex        =   3
         Top             =   600
         Width           =   375
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1320
      TabIndex        =   5
      Top             =   1680
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmFactClaseSinGuias.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmFactClaseSinGuias"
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


 Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " EXEC costos_busca_documentos_clase_63_sin_guias_asociadas '" & txtAno.Text & "','" & txtMes.Text & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Facturas_Clase_Sin_Guias.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", rutaLogo, Adors1, txtAno.Text, txtMes.Text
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
End Select
End Sub

Private Sub txtAno_GotFocus()
SelectionText txtAno
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
 
txtMes.SetFocus

Else

 Call SoloNumeros(txtAno, KeyAscii)
End If

  

End Sub

Private Sub txtMes_GotFocus()
SelectionText txtMes
End Sub

Private Sub TxtMes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
   FunctButt1.SetFocus
  Else
  Call SoloNumeros(txtMes, KeyAscii)
 End If
End Sub
