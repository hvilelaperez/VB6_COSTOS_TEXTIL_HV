VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRpt_QyC_ClasificacionABC 
   Caption         =   "Q y C Clasificacion ABC"
   ClientHeight    =   1890
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4365
   LinkTopic       =   "Form1"
   ScaleHeight     =   1890
   ScaleWidth      =   4365
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   840
      TabIndex        =   2
      Top             =   1320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmRpt_QyC_ClasificacionABC.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Caption         =   "Rango Periodo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   4335
      Begin MSComCtl2.DTPicker DTAnoMesDesde 
         Height          =   330
         Left            =   2280
         TabIndex        =   0
         Top             =   240
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   62128131
         CurrentDate     =   37987
      End
      Begin MSComCtl2.DTPicker DTAnoMesHasta 
         Height          =   330
         Left            =   2280
         TabIndex        =   1
         Top             =   720
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   62128131
         CurrentDate     =   37987
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Mes/Año Hasta:"
         Height          =   195
         Left            =   480
         TabIndex        =   5
         Top             =   795
         Width           =   1170
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Mes/Año Desde:"
         Height          =   195
         Left            =   480
         TabIndex        =   4
         Top             =   360
         Width           =   1215
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   1440
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmRpt_QyC_ClasificacionABC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub Form_Load()
DTAnoMesDesde.Value = Date
DTAnoMesHasta.Value = Date
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    lvSql = "costos_ingresos_valorizados_abc '" & Year(DTAnoMesDesde) & "','" & Format(Month(DTAnoMesDesde), "00") & "','" & Year(DTAnoMesHasta) & "','" & Format(Month(DTAnoMesHasta), "00") & "'"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptQyCClasificacionABC.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", lvSql, Year(DTAnoMesDesde) & "/" & Format(Month(DTAnoMesDesde), "00") & " - " & Year(DTAnoMesHasta) & "/" & Format(Month(DTAnoMesHasta), "00"), cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub

