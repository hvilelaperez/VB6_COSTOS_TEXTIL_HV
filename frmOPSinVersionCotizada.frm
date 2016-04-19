VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmOPSinVersionCotizada 
   Caption         =   "OP'S sin Version Costos Cotizada"
   ClientHeight    =   2265
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5670
   LinkTopic       =   "Form1"
   ScaleHeight     =   2265
   ScaleWidth      =   5670
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2175
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5655
      Begin MSComCtl2.DTPicker dtpFecFactory 
         Height          =   285
         Left            =   2760
         TabIndex        =   2
         Top             =   480
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   55640067
         CurrentDate     =   38983
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   1440
         TabIndex        =   3
         Top             =   1440
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmOPSinVersionCotizada.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label1 
         Caption         =   "Fec. Ex-Factory Desde :"
         Height          =   405
         Left            =   1440
         TabIndex        =   1
         Top             =   480
         Width           =   1155
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   2400
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmOPSinVersionCotizada"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String


Private Sub Form_Load()
dtpFecFactory.Value = Date
End Sub




 Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " EXEC gerencial_muestra_ops_version_cotizacion '" & dtpFecFactory.Value & "','s'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_OP_Sin_VersionCotizada.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, dtpFecFactory
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo hand
Select Case ActionName
Case "IMPRIMIR"
  ImprimirReporte
Case "CANCELAR"
Unload Me
End Select
 
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub
