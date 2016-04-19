VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmRevision_Costo_Indirecto 
   Caption         =   "Revisión de Costos"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4155
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   4155
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   840
      TabIndex        =   7
      Top             =   2400
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmRevision_Costo_Indirecto.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.OptionButton OptVer_Detalle 
      Caption         =   "Ver Detalle"
      Height          =   255
      Left            =   1440
      TabIndex        =   6
      Top             =   1920
      Width           =   1455
   End
   Begin VB.OptionButton OptVer_Cuentas 
      Caption         =   "Ver Cuentas"
      Height          =   255
      Left            =   1440
      TabIndex        =   5
      Top             =   1560
      Value           =   -1  'True
      Width           =   1455
   End
   Begin VB.TextBox TxtMes 
      Height          =   285
      Left            =   2640
      TabIndex        =   1
      Top             =   960
      Width           =   855
   End
   Begin VB.TextBox TxtAnio 
      Height          =   285
      Left            =   840
      TabIndex        =   0
      Top             =   960
      Width           =   855
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label3 
      Caption         =   "Mes :"
      Height          =   255
      Left            =   2160
      TabIndex        =   4
      Top             =   975
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "Año :"
      Height          =   255
      Left            =   360
      TabIndex        =   3
      Top             =   975
      Width           =   495
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Revisión de Costos Indirectos MO -Manufactura"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   720
      TabIndex        =   2
      Top             =   120
      Width           =   2655
   End
End
Attribute VB_Name = "frmRevision_Costo_Indirecto"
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


    
    
    STRSQL = "costos_muestra_otros_obreros_mo_indirecta_mensual '" & TxtAnio.Text & "','" & TxtMes.Text & "','" & IIf(OptVer_Cuentas, "1", "2") & "'"
        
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
    
    If OptVer_Cuentas Then
        oo.Workbooks.Open vRuta & "\rptRevision_Costos_indirectos_Cuentas.xlt"
    Else
        oo.Workbooks.Open vRuta & "\rptRevision_Costos_indirectos.xlt"
    End If
    
    
    
    oo.DisplayAlerts = False
    oo.Visible = True
    oo.Run "REPORTE", vRutaLogo, oRs, TxtAnio & "   MES :" & UCase(MonthName(TxtMes.Text))
      
    
    
    
            
    Screen.MousePointer = vbNormal
    Set oo = Nothing
Exit Sub
Fin:
    Screen.MousePointer = vbNormal
    MsgBox err.Number
End Sub


Private Sub TxtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtMes.SetFocus
    End If
    SoloNumeros TxtAnio, KeyAscii, False, 0, 4
End Sub

Private Sub TxtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
        TxtMes.Text = Format(TxtMes.Text, "00")
    End If
    SoloNumeros TxtMes, KeyAscii, False, 0, 2
End Sub
