VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmCostosMuestraLavanderiaProduccionAnoMes 
   Caption         =   "Costos Muestra Lavanderia Produccion Año-Mes"
   ClientHeight    =   900
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4785
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   900
   ScaleWidth      =   4785
   StartUpPosition =   3  'Windows Default
   Begin MSComCtl2.DTPicker dtpAnoMes 
      Height          =   285
      Left            =   1140
      TabIndex        =   0
      Top             =   90
      Width           =   1755
      _ExtentX        =   3096
      _ExtentY        =   503
      _Version        =   393216
      CustomFormat    =   "yyyy MMMM"
      Format          =   96075779
      CurrentDate     =   40056
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   480
      Left            =   270
      TabIndex        =   2
      Top             =   420
      Width           =   4245
      _ExtentX        =   7488
      _ExtentY        =   847
      Custom          =   $"frmCostosMuestraLavanderiaProduccionAnoMes.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1050
      ControlHeigth   =   450
      ControlSeparator=   0
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   -60
      Top             =   960
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      Caption         =   "Año/Mes :"
      Height          =   225
      Left            =   330
      TabIndex        =   1
      Top             =   120
      Width           =   705
   End
End
Attribute VB_Name = "frmCostosMuestraLavanderiaProduccionAnoMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
Dim sSeguridad As String
    
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt1.FunctionsUser = sSeguridad
dtpAnoMes.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "IMPACUMU"
    Call ReporteAculumado
Case "PROCESAR"
    Procesar
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Procesar()
On Error GoTo lblError
Dim sSql As String
    sSql = "COSTOS_LAVANDERIA_CALCULA_HORAS_POR_OP_MENSUAL '" & dtpAnoMes.Year & "','" & Format(dtpAnoMes.Month, "00") & "'"
    Call ExecuteCommandSQL(cCONNECT, sSql)
    MsgBox "Proceso correctamente realizado", vbInformation, "Mensaje del Sistema"
Exit Sub
lblError:
    MsgBox err.Description, vbCritical, "Mensaje del Sistema"
End Sub


Sub ReporteAculumado()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim strSql As String
Dim sRuta_Logo As String

sRuta_Logo = DevuelveCampo("SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
strSql = "COSTOS_MUESTRA_Lavanderia_Produccion_ACUMULADO '" & dtpAnoMes.Year & "','" & Format(dtpAnoMes.Month, "00") & "'"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\rptCostosMuestraLavanderiaProduccionAnoMesAcumulado.XLT"
oo.Visible = True
oo.DisplayAlerts = False

Dim adoRs As ADODB.Recordset
Set adoRs = CargarRecordSetDesconectado(strSql, cCONNECT)
oo.Run "reporte", sRuta_Logo, adoRs, dtpAnoMes.Value
Set oo = Nothing
Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim strSql As String
Dim sRuta_Logo As String

sRuta_Logo = DevuelveCampo("SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
strSql = "COSTOS_MUESTRA_Lavanderia_Produccion_Ano_Mes '" & dtpAnoMes.Year & "','" & Format(dtpAnoMes.Month, "00") & "'"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\rptCostosMuestraLavanderiaProduccionAnoMes.XLT"
oo.Visible = True
oo.DisplayAlerts = False

Dim adoRs As ADODB.Recordset
Set adoRs = CargarRecordSetDesconectado(strSql, cCONNECT)
oo.Run "reporte", sRuta_Logo, adoRs, dtpAnoMes.Value
Set oo = Nothing
Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub
