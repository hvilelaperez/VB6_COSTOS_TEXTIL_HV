VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmEvolucionComponente 
   Caption         =   "Evolucion Componentes Costo Manufactura - Detalle Indirectos"
   ClientHeight    =   2430
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6525
   LinkTopic       =   "Form1"
   ScaleHeight     =   2430
   ScaleWidth      =   6525
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   840
      TabIndex        =   0
      Top             =   240
      Width           =   5295
      Begin VB.TextBox txtAnio 
         Height          =   285
         Left            =   1680
         MaxLength       =   4
         TabIndex        =   2
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Año :"
         Height          =   255
         Left            =   840
         TabIndex        =   1
         Top             =   405
         Width           =   615
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   1440
      TabIndex        =   3
      Top             =   1560
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   1191
      Custom          =   $"FrmEvolucionComponente.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   650
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   2040
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmEvolucionComponente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
Private Sub Form_Load()
txtAnio.Text = Format(Date, "yyyy")
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
        Case "IMPRIMIR"
        If txtAnio.Text <> "" Then
            Call IMPRIMIR
         Else
            MsgBox "Ingrese el Año ", vbCritical, "Advertencia"
        End If
        
        Case "IMPDETINDIRECTO"
        If txtAnio.Text <> "" Then
            Call ImprimirReporte
         Else
            MsgBox "Ingrese el Año ", vbCritical, "Advertencia"
        End If
        
        Case "SALIR"
            Unload Me
    End Select
End Sub

Sub IMPRIMIR()

Dim oo As Object
Dim sRuta_Logo As String
Dim strSQL As String

Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\RptEvolucionComponenteCosto.XLT"
oo.Visible = True
oo.DisplayAlerts = False

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)


strSQL = "Costos_Analitico_Anual_Produccion_vs_Costos '" & txtAnio.Text & "'"
oo.Visible = True
oo.DisplayAlerts = False
oo.Run "reporte", strSQL, cCONNECT, rutaLogo

Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler err, "Reporte"

End Sub



Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " EXEC COSTOS_DETALLE_MANUFACTURA_OTROS_INDIRECTOS '" & txtAnio.Text & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Costos_Indirectos_ManufDetalle.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAnio.Text
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub


Private Sub txtAnio_GotFocus()
   ' SelectionText txtAnio
End Sub

Private Sub txtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
    SoloNumeros txtAnio, KeyAscii
End Sub

