VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMovTextPorAsigFactProv 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Movimientos Textiles por Asignar Factura Proveedor"
   ClientHeight    =   1200
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5175
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1200
   ScaleWidth      =   5175
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin MSComCtl2.DTPicker DTAnoMes 
      Height          =   345
      Left            =   1350
      TabIndex        =   1
      Top             =   210
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   609
      _Version        =   393216
      CustomFormat    =   "MMMM yyyy"
      Format          =   18743299
      CurrentDate     =   40155
   End
   Begin FunctionsButtons.FunctButt fnbOperacion 
      Height          =   525
      Left            =   1320
      TabIndex        =   0
      Top             =   630
      Width           =   2475
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmMovTextPorAsigFactProv.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   60
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmMovTextPorAsigFactProv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub fnbOperacion_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Call Reporte
Case "CANCELAR"
    Unload Me
End Select
End Sub

Sub Reporte()
On Error GoTo lblError
Dim oo As Object
Dim adoRs As ADODB.Recordset
Dim strSql As String
Dim sRuta_Logo As String

sRuta_Logo = DevuelveCampo("SELECT Ruta_Logo = ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

strSql = "EXEC COSTOS_MOVIMIENTOS_TEXTILES_SIN_FACTURA_ASOCIADA '" & DTAnoMes.Year & "','" & Format(Month(DTAnoMes), "00") & "'"
Set adoRs = CargarRecordSetDesconectado(strSql, cCONNECT)
Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\rptMovTextPorAsigFactProv.XLT"
oo.Visible = True
oo.DisplayAlerts = False
    
oo.Run "reporte", sRuta_Logo, adoRs, Format(Month(DTAnoMes), "00") & "/" & Year(DTAnoMes)
    Set oo = Nothing
    Exit Sub
lblError:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

Private Sub Form_Load()
DTAnoMes.Value = Date
End Sub
