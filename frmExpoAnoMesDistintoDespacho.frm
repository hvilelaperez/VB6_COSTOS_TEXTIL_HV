VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmExpoAnoMesDistintoDespacho 
   Caption         =   "Factura Exportación Distinto Despacho"
   ClientHeight    =   2865
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5235
   LinkTopic       =   "Form1"
   ScaleHeight     =   2865
   ScaleWidth      =   5235
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "Imprimir"
      Height          =   495
      Left            =   840
      TabIndex        =   6
      Top             =   1920
      Width           =   1575
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   495
      Left            =   2880
      TabIndex        =   5
      Top             =   1920
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   720
      TabIndex        =   0
      Top             =   120
      Width           =   4215
      Begin VB.TextBox TxtMes 
         Height          =   285
         Left            =   960
         MaxLength       =   4
         TabIndex        =   3
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox TxtAno 
         Height          =   285
         Left            =   960
         MaxLength       =   4
         TabIndex        =   1
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Mes:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Año:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   480
         Width           =   1215
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   2400
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmExpoAnoMesDistintoDespacho"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAceptar_Click()
Call ImprimirReporte
End Sub

Private Sub cmdCancelar_Click()
Unload Me
End Sub

Private Sub Form_Load()
TxtAno.Text = Format(Date, "yyyy")
TxtMes.Text = Format(Date, "MM")

End Sub


 Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Factura_Expo_Distinto_Despacho.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", rutaLogo, TxtAno.Text, TxtMes.Text, cCONNECT
Set oo = Nothing

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub



Private Sub TxtAno_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
   TxtMes.SetFocus
 Else

   Call SoloNumeros(TxtAno, KeyAscii, True, 0, 4)
 End If
End Sub

Private Sub TxtMes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
   cmdAceptar.SetFocus
  Else
  Call SoloNumeros(TxtMes, KeyAscii, False, 0, 2)
 End If
End Sub
    
