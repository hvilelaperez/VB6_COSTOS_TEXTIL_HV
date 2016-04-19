VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmDespachoAviosXcc 
   Caption         =   "Descpachos Avios por Centro de Costos"
   ClientHeight    =   2505
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5475
   LinkTopic       =   "Form1"
   ScaleHeight     =   2505
   ScaleWidth      =   5475
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5295
      Begin VB.Frame Frame2 
         Height          =   975
         Left            =   1170
         TabIndex        =   4
         Top             =   600
         Width           =   3135
         Begin VB.OptionButton optitems 
            Caption         =   "Solicitud Items de Consolido Produc."
            Height          =   255
            Left            =   120
            TabIndex        =   6
            Top             =   600
            Width           =   2895
         End
         Begin VB.OptionButton opttodos 
            Caption         =   "Todos"
            Height          =   255
            Left            =   120
            TabIndex        =   5
            Top             =   240
            Value           =   -1  'True
            Width           =   1815
         End
      End
      Begin VB.TextBox txtAno 
         Height          =   300
         Left            =   2400
         TabIndex        =   1
         Top             =   240
         Width           =   816
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   1800
         TabIndex        =   2
         Top             =   240
         Width           =   330
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1507
      TabIndex        =   3
      Top             =   1920
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmDespachoAviosXcc.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   2160
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmDespachoAviosXcc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String, sopcion As String


Private Sub Form_Load()
txtAno.Text = Format(Date, "yyyy")
sopcion = "N"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
   ImprimirReporte
Case "CANCELAR"
    Unload Me
End Select
End Sub

Private Sub optitems_Click()
sopcion = "S"
End Sub

Private Sub opttodos_Click()
sopcion = "N"
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
   FunctButt1.SetFocus
 Else

   Call SoloNumeros(txtAno, KeyAscii, True, 0, 4)
 End If

End Sub


 Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 Dim sTitulo As String
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " EXEC costos_detalle_salidas_centros_costos_avios_anual_soles '" & txtAno.Text & "','" & sopcion & "'"

If sopcion = "N" Then
    sTitulo = "Todos"
Else
    sTitulo = "Solicitud Items de Consolidado Produc."
End If

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Despachos_Avios.XLT "
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAno.Text, sTitulo
Set oo = Nothing
 
Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub
