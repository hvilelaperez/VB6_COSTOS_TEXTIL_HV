VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmReporteDiario 
   Caption         =   "Reporte Diario"
   ClientHeight    =   1800
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   3060
   LinkTopic       =   "Form1"
   ScaleHeight     =   1800
   ScaleWidth      =   3060
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Elija una Fecha"
      Height          =   1095
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   3015
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   405
         Left            =   1320
         TabIndex        =   2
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
         Format          =   83361795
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
         Left            =   120
         TabIndex        =   3
         Top             =   360
         Width           =   1275
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   0
      TabIndex        =   0
      Top             =   1200
      Width           =   2970
      _ExtentX        =   5239
      _ExtentY        =   1005
      Custom          =   $"FrmReporteDiario.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   550
      ControlSeparator=   120
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   600
      Top             =   2040
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmReporteDiario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String, rstAux As ADODB.Recordset, bFillingAlm As Boolean, Reg As ADODB.Recordset, Reg2 As ADODB.Recordset, oo As Object, lvSql As String

Private Sub Form_Load()
dtpAnoMes = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
       Case "REPORTE"
            If dtpAnoMes = "" Then
              MsgBox "Debe seleccionar una fecha para poder imprimir el reporte...", vbExclamation + vbOKOnly, sTit
              dtpAnoMes.SetFocus
              Exit Sub
            End If
            ReporteConsumos
       Case "SALIR"
            Unload Me
End Select
End Sub

Sub ReporteConsumos()
On Error GoTo ErrorImpresion

strSQL = "USP_REPORTE_PRODUCCION_ACABADOS_REAL '" & dtpAnoMes & "'"
Set Reg = CargarRecordSetDesconectado(strSQL, cCONNECT)

strSQL = "USP_REPORTE_PRODUCCION_ACABADOS_REAL '" & dtpAnoMes & "','R'"
Set Reg2 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
oo.Workbooks.Open vRuta & "\RptProduccionDiaria.XLT"
oo.Visible = True
oo.DisplayAlerts = False
oo.Run "Reporte", Reg, Reg2, dtpAnoMes
Set oo = Nothing
Exit Sub
ErrorImpresion:
Set oo = Nothing
MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub
