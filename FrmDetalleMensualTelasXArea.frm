VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmDetalleMensualTelasXArea 
   Caption         =   "Reporte Detalle Mensual - Telas por Area"
   ClientHeight    =   2130
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5190
   LinkTopic       =   "Form1"
   ScaleHeight     =   2130
   ScaleWidth      =   5190
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   184
      TabIndex        =   0
      Top             =   0
      Width           =   4935
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   1200
         TabIndex        =   2
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   2760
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
      Left            =   1331
      TabIndex        =   5
      Top             =   1560
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmDetalleMensualTelasXArea.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   71
      Top             =   1560
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmDetalleMensualTelasXArea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub Form_Load()
txtAno.Text = Format(Date, "yyyy")
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
    Reporte
       
    Case "SALIR"
        Unload Me
End Select
End Sub



 Public Sub Reporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 Dim sOpcion As String
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
Dim varCod_Fabrica As String

rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
  
strSQL = " EXEC costos_detalle_centros_costos_tela_tenida_area_mensual '38','" & txtAno.Text & "','" & txtMes.Text & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\RptDetalleMensualTelasXArea.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAno, txtMes
Set oo = Nothing
 
Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

Private Sub txtMes_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
   FunctButt1.SetFocus

 End If

End Sub

