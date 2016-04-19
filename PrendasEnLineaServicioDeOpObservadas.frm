VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form PrendasEnLineaServicioDeOpObservadas 
   Caption         =   "Prendas en Linea Servicio de OP Canceladas"
   ClientHeight    =   1590
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6075
   LinkTopic       =   "Form1"
   ScaleHeight     =   1590
   ScaleWidth      =   6075
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   5655
      Begin VB.CommandButton cmdPaquetes 
         Caption         =   "Paquetes no Enviados a Talleres"
         Height          =   615
         Left            =   2160
         TabIndex        =   3
         Top             =   480
         Width           =   1335
      End
      Begin VB.CommandButton cmdSalir 
         Caption         =   "Salir"
         Height          =   615
         Left            =   3480
         TabIndex        =   2
         Top             =   480
         Width           =   1335
      End
      Begin VB.CommandButton btnAceptar 
         Caption         =   "Imprimir"
         Height          =   615
         Left            =   840
         TabIndex        =   1
         Top             =   480
         Width           =   1335
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   5040
      Top             =   1320
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "PrendasEnLineaServicioDeOpObservadas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAceptar_Click()
Call Reporte
End Sub

Private Sub cmdPaquetes_Click()
Call ReporteTalleres
End Sub


Sub ReporteTalleres()
On Error GoTo errReporte
Dim oo As Object
Dim sRuta_Logo As String
Dim strSQL As String
 
Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\RptDetallePaquetesTerceros.XLT"
oo.Visible = True
oo.DisplayAlerts = False

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)


strSQL = "cf_muestra_prendas_proceso_ops_canceladas_PAQUETES"
oo.Visible = True
oo.DisplayAlerts = False
oo.Run "reporte", strSQL, cCONNECT, rutaLogo

Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub


Private Sub cmdSalir_Click()
Unload Me
End Sub


Sub Reporte()
On Error GoTo errReporte
Dim oo As Object
Dim sRuta_Logo As String
Dim strSQL As String
 
Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\RptPrendasLineaServicioOpObservadas.XLT"
oo.Visible = True
oo.DisplayAlerts = False

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)


strSQL = "cf_muestra_prendas_proceso_ops_canceladas"
oo.Visible = True
oo.DisplayAlerts = False
oo.Run "reporte", strSQL, cCONNECT, rutaLogo

Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub



