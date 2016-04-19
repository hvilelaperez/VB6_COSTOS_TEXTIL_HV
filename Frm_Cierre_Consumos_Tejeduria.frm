VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Cierre_Consumos_Tejeduria 
   Caption         =   "Cierre Cons. Mensual Tejeduria"
   ClientHeight    =   1800
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6105
   LinkTopic       =   "Form1"
   ScaleHeight     =   1800
   ScaleWidth      =   6105
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6015
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   405
         Left            =   4200
         TabIndex        =   5
         Top             =   360
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   714
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "MMM yyyy"
         Format          =   95485955
         CurrentDate     =   37887
      End
      Begin VB.Label Label2 
         Caption         =   "Periodo"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2880
         TabIndex        =   3
         Top             =   360
         Width           =   1275
      End
      Begin VB.Label Label3 
         Caption         =   "Ultimo Cierre"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   690
         Left            =   240
         TabIndex        =   2
         Top             =   240
         Width           =   1035
      End
      Begin VB.Label lblFecCierre 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   1320
         TabIndex        =   1
         Top             =   480
         Width           =   1440
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   0
      TabIndex        =   4
      Top             =   1200
      Width           =   7530
      _ExtentX        =   13282
      _ExtentY        =   1005
      Custom          =   $"Frm_Cierre_Consumos_Tejeduria.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   550
      ControlSeparator=   120
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   720
      Top             =   2040
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Cierre_Consumos_Tejeduria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String, rstAux As ADODB.Recordset, bFillingAlm As Boolean, Reg As ADODB.Recordset

Private Sub Form_Load()
strSQL = "SELECT dateadd(mm,1, convert(varchar, ('01'+'/'+mes_cierre_consumos_tejeduria+'/'+Ano_cierre_consumos_tejeduria),103)) as Cierre, convert(varchar, ('01'+'/'+mes_cierre_consumos_tejeduria+'/'+Ano_cierre_consumos_tejeduria),103) as Cierre2 FROM tx_control "
Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
With rstAux
    If .RecordCount > 0 Then
      dtpAnoMes = rstAux!Cierre
      lblFecCierre = Format(rstAux!Cierre2, "MMM yyyy")
    End If
End With
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
       Case "CERRAR"
            CerrarMes
       Case "APERTURA"
            APERTURARMes
       Case "REPORTE"
            ReporteConsumos
       Case "REPORTECRUDO"
            ReporteCrudo
       Case "SALIR"
            Unload Me
End Select
End Sub

Sub ReporteConsumos()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String

strSQL = "UP_REPORTE_CIERRE_CONSUMO_HILO_MES '" & Year(dtpAnoMes) & "','" & Format(Month(dtpAnoMes), "00") & "'"
Set Reg = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
oo.Workbooks.Open vRuta & "\RptCierreConsumosHilo.XLT"
oo.Visible = True
oo.DisplayAlerts = False
oo.Run "Reporte", Reg, dtpAnoMes
Set oo = Nothing
Exit Sub
ErrorImpresion:
Set oo = Nothing
MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Sub ReporteCrudo()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptConsumoCrudo.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    strSQL = "UP_REPORTE_CIERRE_CONSUMO_crudo_MES '" & Year(dtpAnoMes) & "','" & Format(Month(dtpAnoMes), "00") & "'"
    Set Reg = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If Reg.RecordCount = 0 Then
      MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
      Exit Sub
    End If
    
    oo.Run "reporte", Reg, dtpAnoMes
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub CerrarMes()
On Error GoTo Fin
Dim sTit As String, iAlm As Long
sTit = "Cierre Mensual Consumos Hilo"
    
If lblFecCierre = "" Then
  MsgBox "No se puede determinar el ultimo cierre para este Almacen, no se puede continuar", vbExclamation + vbOKOnly, sTit
  Exit Sub
End If

Screen.MousePointer = 11

strSQL = "EXEC UP_CIERRE_CONSUMO_HILO_MES  '" & Year(dtpAnoMes) & "','" & Format(Month(dtpAnoMes), "00") & "'"
ExecuteCommandSQL cCONNECT, strSQL

Screen.MousePointer = 0

MsgBox "Proceso Terminado Satisfactoriamente", vbInformation + vbOKOnly, sTit
Form_Load

Exit Sub
Fin:
Screen.MousePointer = 0
MsgBox err.Description, vbCritical + vbOKOnly, sTit
End Sub
Private Sub APERTURARMes()
On Error GoTo Fin
Dim sTit As String, iAlm As Long
sTit = "Cierre Mensual Consumos Hilo"
    
If dtpAnoMes = "" Then
  MsgBox "Debes seleccionar una fecha valida.", vbExclamation + vbOKOnly, sTit
  Exit Sub
End If
    
Screen.MousePointer = 11

strSQL = "EXEC UP_APERTURA_CONSUMO_HILO_MES  '" & Year(dtpAnoMes) & "','" & Format(Month(dtpAnoMes), "00") & "'"
ExecuteCommandSQL cCONNECT, strSQL

Screen.MousePointer = 0

MsgBox "Proceso Terminado Satisfactoriamente", vbInformation + vbOKOnly, sTit
Form_Load

Exit Sub
Fin:
Screen.MousePointer = 0
MsgBox err.Description, vbCritical + vbOKOnly, sTit
End Sub
