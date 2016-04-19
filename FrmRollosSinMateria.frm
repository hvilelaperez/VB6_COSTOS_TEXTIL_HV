VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmRollosSinMateria 
   Caption         =   "Rollos Sin Materia Prima"
   ClientHeight    =   2025
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   2025
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4455
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   2880
         MaxLength       =   2
         TabIndex        =   2
         Top             =   360
         Width           =   615
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   1200
         MaxLength       =   4
         TabIndex        =   1
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label3 
         Caption         =   "Mes:"
         Height          =   255
         Left            =   2400
         TabIndex        =   4
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label2 
         Caption         =   "Ano :"
         Height          =   255
         Left            =   600
         TabIndex        =   3
         Top             =   360
         Width           =   735
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   1080
      TabIndex        =   5
      Top             =   1320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmRollosSinMateria.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   4080
      Top             =   1080
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmRollosSinMateria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
txtAno.Text = Format(Date, "yyyy")
txtMes.Text = Format(Date, "MM")
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"

If txtAno.Text = "" Then
MsgBox "Ingrese El Año", vbExclamation, "Mensaje"
txtAno.SetFocus
Exit Sub
End If


If txtMes.Text = "" Then
MsgBox "Ingrese El Mes", vbExclamation, "Mensaje"
txtMes.SetFocus
Exit Sub
End If
    Call Reporte
Case "SALIR"
    Unload Me
End Select

End Sub

Private Sub txtAno_GotFocus()
SelectionText txtAno
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtMes.SetFocus
End If
End Sub

Private Sub txtMes_GotFocus()
SelectionText txtMes
End Sub


Private Sub txtMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
FunctButt3.SetFocus
End If
End Sub



Sub Reporte()
On Error GoTo errReporte
Dim oo As Object
Dim sRuta_Logo As String
Dim strSQL As String


Set oo = CreateObject("excel.application")
oo.workbooks.Open vRuta & "\RptRollosSinMateriaPrima.XLT"
oo.Visible = True
oo.displayalerts = False

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)


strSQL = "COSTOS_REVISA_ROLLOS_SIN_COSTO_MATERIA_PRIMA_TEJEDURIA '" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "'"
oo.Visible = True
oo.displayalerts = False
oo.run "reporte", strSQL, cCONNECT, rutaLogo, txtAno.Text, txtMes.Text

Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

