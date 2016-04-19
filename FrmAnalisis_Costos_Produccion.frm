VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmAnalisis_Costos_Produccion 
   Caption         =   "Analisis de Costos de Producción"
   ClientHeight    =   2055
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4530
   LinkTopic       =   "Form1"
   ScaleHeight     =   2055
   ScaleWidth      =   4530
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtMes 
      Height          =   285
      Left            =   1800
      TabIndex        =   3
      Top             =   840
      Width           =   1215
   End
   Begin VB.TextBox TxtAnio 
      Height          =   285
      Left            =   1800
      TabIndex        =   0
      Top             =   480
      Width           =   1215
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   960
      TabIndex        =   1
      Top             =   1320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmAnalisis_Costos_Produccion.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   677
      _cy             =   677
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label2 
      Caption         =   "Mes :"
      Height          =   255
      Left            =   1200
      TabIndex        =   4
      Top             =   840
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "Año :"
      Height          =   255
      Left            =   1200
      TabIndex        =   2
      Top             =   480
      Width           =   495
   End
End
Attribute VB_Name = "FrmAnalisis_Costos_Produccion"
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
    
    
    STRSQL = "costos_muestra_costos_produccion '" & TxtAnio.Text & "','" & TxtMes.Text & "'"
    
    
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
    
    oo.Workbooks.Open vRuta & "\rptAnalisis_Costos_produccion.xlt"
    
    oo.DisplayAlerts = False
    oo.Visible = True
    oo.Run "REPORTE", vRutaLogo, oRs, "AÑO : " & TxtAnio.Text & "  MES : " & TxtMes.Text
    
    
            
    Screen.MousePointer = vbNormal
    Set oo = Nothing
Exit Sub
Fin:
    Screen.MousePointer = vbNormal
    MsgBox err.Description
End Sub


Private Sub TxtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtMes.SetFocus
    End If
End Sub



Private Sub TxtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtMes.Text = Format(TxtMes, "00")
        FunctButt1.SetFocus
    End If
End Sub
