VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmResumenAnual_confecc 
   Caption         =   "Resumen Anual de Confecciones"
   ClientHeight    =   2820
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   2820
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1080
      TabIndex        =   5
      Top             =   2160
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmResumenAnual_confecc.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.OptionButton OptAvios 
      Caption         =   "Avios"
      Height          =   255
      Left            =   1560
      TabIndex        =   4
      Top             =   1680
      Width           =   1575
   End
   Begin VB.OptionButton OptTelas 
      Caption         =   "Telas"
      Height          =   255
      Left            =   1560
      TabIndex        =   3
      Top             =   1320
      Value           =   -1  'True
      Width           =   1575
   End
   Begin VB.TextBox TxtAnio 
      Height          =   285
      Left            =   2040
      TabIndex        =   2
      Top             =   840
      Width           =   1095
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label2 
      Caption         =   "Año :"
      Height          =   255
      Left            =   1200
      TabIndex        =   1
      Top             =   840
      Width           =   615
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Resumen Anual de Confecciones"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   480
      TabIndex        =   0
      Top             =   120
      Width           =   3375
   End
End
Attribute VB_Name = "FrmResumenAnual_confecc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub



Private Sub Reporte()
On Error GoTo Fin
Dim oo As Object, vRutaLogo As String
Dim STRSQL As String
Dim oRs As ADODB.Recordset
    
    If OptTelas Then
        STRSQL = "COSTOS_MUESTRA_CONSUMOS_TELAS_NP_ANUAL '" & TxtAnio.Text & "'"
    Else
        STRSQL = "COSTOS_MUESTRA_CONSUMOS_AVIOS_NP_ANUAL '" & TxtAnio.Text & "'"
    End If
    
    
    Set oRs = GetRecordset(cCONNECT, STRSQL)
    
    
    
    
    If oRs.RecordCount = 0 Then
        MsgBox "No Existen Registros"
        Exit Sub
    End If
    
    STRSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS " & _
             "WHERE Cod_Empresa = '" & vemp & "'"
    vRutaLogo = DevuelveCampo(STRSQL, cCONNECT)
    
    Screen.MousePointer = 11
    
    Set oo = CreateObject("excel.application")
    
    If OptTelas Then
        oo.Workbooks.Open vRuta & "\rptconsumo_Telas.xlt"
    Else
        oo.Workbooks.Open vRuta & "\rptconsumo_Avios.xlt"
    End If
    
    
        oo.DisplayAlerts = False
        oo.Visible = True
    oo.Run "REPORTE", vRutaLogo, oRs, TxtAnio.Text
    
    
            
    Screen.MousePointer = vbNormal
    Set oo = Nothing
Exit Sub
Fin:
    MsgBox err.Description
End Sub



Private Sub TxtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub
