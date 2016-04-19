VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmKardexDetMenAPTManu 
   Caption         =   "Kardex Detallado Mensual APT - Manufactura"
   ClientHeight    =   1575
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5655
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   1575
   ScaleWidth      =   5655
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5535
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   3600
         MaxLength       =   2
         TabIndex        =   2
         Top             =   300
         Width           =   855
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   1680
         MaxLength       =   4
         TabIndex        =   1
         Top             =   300
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Mes"
         Height          =   255
         Left            =   3120
         TabIndex        =   5
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año: "
         Height          =   195
         Left            =   1200
         TabIndex        =   4
         Top             =   360
         Width           =   375
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1560
      TabIndex        =   3
      Top             =   960
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~IMPRIMIR~True~True~&Imprimir~0~0~1~~0~False~False~&Imprimir~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   480
      Top             =   1080
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmKardexDetMenAPTManu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
txtAno.Text = Format(Date, "yyyy")
txtMes.Text = Format(Date, "mm")
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
    
    If Trim(txtAno.Text) = "" Then
        MsgBox "Debe ingresar el año", vbInformation
        Exit Sub
    End If
    If Trim(txtMes.Text) = "" Then
        MsgBox "Debe ingresar el mes", vbInformation
        Exit Sub
    End If
    Dim s As Integer

    If CInt(Trim(txtMes.Text)) > 12 Or CInt(Trim(txtMes.Text)) < 1 Then
        MsgBox "Debe ingresar un mes valido", vbInformation
        Exit Sub
    End If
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
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSql = " EXEC COSTOS_KARDEX_VALORIZADO_DETALLE_APT_MANUFACTURA '62','" & txtAno.Text & "','" & txtMes.Text & "'"

Set Adors1 = CargarRecordSetDesconectado(strSql, cCONNECT)


Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Kardex_Detallado_Mensual_APT_Manufactura.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAno.Text, Format(CDate(Trim(txtAno.Text & "/" & txtMes.Text)), "mmmm")
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      txtMes.SetFocus
    Else
      Call SoloNumeros(txtAno, KeyAscii)
    End If
End Sub

Private Sub txtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      FunctButt1.SetFocus
    Else
      Call SoloNumeros(txtMes, KeyAscii)
    End If
End Sub
