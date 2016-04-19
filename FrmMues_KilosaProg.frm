VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmMues_KilosaProg 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "NPs Kilos a Programar"
   ClientHeight    =   2190
   ClientLeft      =   4785
   ClientTop       =   3825
   ClientWidth     =   3390
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   2190
   ScaleWidth      =   3390
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   360
      TabIndex        =   0
      Top             =   1320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmMues_KilosaProg.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MSComCtl2.DTPicker DTAnoMesIni 
      Height          =   330
      Left            =   1680
      TabIndex        =   1
      Top             =   120
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   582
      _Version        =   393216
      CustomFormat    =   "MM / yyyy"
      Format          =   64749571
      CurrentDate     =   37987
   End
   Begin MSComCtl2.DTPicker DTAnoMesFin 
      Height          =   330
      Left            =   1680
      TabIndex        =   3
      Top             =   615
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   582
      _Version        =   393216
      CustomFormat    =   "MM / yyyy"
      Format          =   64749571
      CurrentDate     =   37987
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Año/Mes Final  :"
      Height          =   195
      Left            =   240
      TabIndex        =   4
      Top             =   690
      Width           =   1170
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Año/Mes Inicial  :"
      Height          =   195
      Left            =   240
      TabIndex        =   2
      Top             =   195
      Width           =   1245
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6240
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmMues_KilosaProg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public TipoAdd As String
Dim sCod_Almacen, sDes_Almacen As String


Private Sub DTAnoMesFin_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub DTAnoMesIni_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub
 
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 
Dim sFecha As Date, strSQL As String
On Error GoTo hand
 
Select Case ActionName
Case "IMPRIMIR"
  REPORTE
  Unload Me
Case "SALIR"
Unload Me
End Select
 
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub
 
Sub REPORTE()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String, rs As New ADODB.Recordset
Dim sFecha As Date

  sFecha = "01 " & Format(DTAnoMesIni, "MMM yyyy")
  sFecha = DateAdd("m", 1, sFecha)
  sFecha = DateAdd("d", -1, sFecha)
  
  sFecha = "01 " & Format(DTAnoMesFin, "MMM yyyy")
  sFecha = DateAdd("m", 1, sFecha)
  sFecha = DateAdd("d", -1, sFecha)


  lvSql = "ti_muestra_nps_kilos_por_intensidad '" & Year(DTAnoMesIni) & "','" & Format(Month(DTAnoMesIni), "00") & "','" & Year(DTAnoMesFin) & "','" & Format(Month(DTAnoMesFin), "00") & "'"
  Set rs = CargarRecordSetDesconectado(lvSql, cCONNECT)

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptNpsKilosProg.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", "Desde " & Format(DTAnoMesIni, " mmmm yyyy") & " Hasta " & Format(DTAnoMesFin, " mmmm yyyy"), rs
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

