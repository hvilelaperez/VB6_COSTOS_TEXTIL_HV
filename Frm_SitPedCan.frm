VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_SitPedCan 
   Caption         =   "Situación de Pedidos Cancelados"
   ClientHeight    =   1260
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5925
   LinkTopic       =   "Form1"
   ScaleHeight     =   1260
   ScaleWidth      =   5925
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1050
      Left            =   4560
      TabIndex        =   5
      Top             =   120
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   1852
      Custom          =   $"Frm_SitPedCan.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   50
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
      TabIndex        =   0
      Top             =   0
      Width           =   4335
      Begin MSComCtl2.DTPicker DTAnoMesDesde 
         Height          =   330
         Left            =   2280
         TabIndex        =   1
         Top             =   240
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   16449537
         CurrentDate     =   40179
      End
      Begin MSComCtl2.DTPicker DTAnoMesHasta 
         Height          =   330
         Left            =   2280
         TabIndex        =   2
         Top             =   720
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   16449537
         CurrentDate     =   40179
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Inicio:"
         Height          =   195
         Left            =   480
         TabIndex        =   4
         Top             =   360
         Width           =   915
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Fin:"
         Height          =   195
         Left            =   480
         TabIndex        =   3
         Top             =   795
         Width           =   750
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   5760
      Top             =   840
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_SitPedCan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        Call Imprimir
    Case "SALIR"
        Unload Me
End Select
End Sub

Sub Imprimir()
Dim Adors As New ADODB.Recordset
Dim strSQL As String
Dim sEmpresa As String
Dim vFecha_Ini As String
Dim vFecha_Fin As String
Dim uu As Object
On Error GoTo Fall
    vFecha_Ini = Me.DTAnoMesDesde.Value
    vFecha_Fin = Me.DTAnoMesHasta.Value
    strSQL = "SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sEmpresa = DevuelveCampo(strSQL, cCONNECT)
    strSQL = "EXEC GERENCIAL_COSTOS_SITUACION_PEDIDOS_CANCELADOS '" & vFecha_Ini & "','" & vFecha_Fin & "'"
Set Adors = CargarRecordSetDesconectado(strSQL, cCONNECT)
Set uu = CreateObject("excel.application")
    uu.workbooks.Open vRuta & "\Rpt_SitPedCancelados.XLT"
    uu.Visible = True
    uu.displayalerts = False
    uu.run "Reporte", Adors, sEmpresa, vFecha_Ini, vFecha_Fin
Exit Sub
Fall:
    MsgBox err.Description
End Sub
