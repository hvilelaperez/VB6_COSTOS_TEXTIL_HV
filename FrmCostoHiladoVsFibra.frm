VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmCostoHiladoVsFibra 
   Caption         =   "Hilado VS Fibra "
   ClientHeight    =   6765
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6030
   LinkTopic       =   "Form1"
   ScaleHeight     =   6765
   ScaleWidth      =   6030
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Escoja Opción a Imprimir :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3975
      Left            =   1080
      TabIndex        =   14
      Top             =   1920
      Width           =   3615
      Begin VB.OptionButton OptFibraSobraProceso 
         Caption         =   "Fibras Sobrantes en Proceso"
         Height          =   195
         Left            =   600
         TabIndex        =   16
         Top             =   3600
         Width           =   2895
      End
      Begin VB.OptionButton OptAsignadoCosteo 
         Caption         =   "Hilado vs Fibra Asignada Costeo"
         Height          =   195
         Left            =   600
         TabIndex        =   15
         Top             =   3240
         Width           =   2775
      End
      Begin VB.OptionButton OptCosFibraTenidaProceso 
         Caption         =   "Costo Fibra Teñida en Proceso"
         Height          =   195
         Left            =   600
         TabIndex        =   9
         Top             =   2880
         Width           =   2895
      End
      Begin VB.OptionButton OptHiladoSinFibra 
         Caption         =   "Hilados sin Fibra"
         Height          =   195
         Left            =   600
         TabIndex        =   2
         Top             =   360
         Width           =   1935
      End
      Begin VB.OptionButton OptMatriz 
         Caption         =   "Matriz Insumo Producto"
         Height          =   195
         Left            =   600
         TabIndex        =   3
         Top             =   720
         Width           =   2415
      End
      Begin VB.OptionButton OptFibraEnv 
         Caption         =   "Fibras Enviadas"
         Height          =   195
         Left            =   600
         TabIndex        =   4
         Top             =   1080
         Width           =   2415
      End
      Begin VB.OptionButton OptHilaVSfibraEnv 
         Caption         =   "Hilados VS Fibras Enviadas"
         Height          =   195
         Left            =   600
         TabIndex        =   5
         Top             =   1440
         Width           =   2415
      End
      Begin VB.OptionButton OptHilaHeather 
         Caption         =   "Hilados Heather"
         Height          =   195
         Left            =   600
         TabIndex        =   6
         Top             =   1800
         Width           =   2415
      End
      Begin VB.OptionButton OptValHilado 
         Caption         =   "Valorización De Hilados"
         Height          =   195
         Left            =   600
         TabIndex        =   7
         Top             =   2160
         Width           =   2895
      End
      Begin VB.OptionButton OptError 
         Caption         =   "Errores Valorización"
         Height          =   195
         Left            =   600
         TabIndex        =   8
         Top             =   2520
         Width           =   2415
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   540
      Left            =   120
      TabIndex        =   10
      Top             =   6120
      Width           =   5580
      _ExtentX        =   9843
      _ExtentY        =   953
      Custom          =   $"FrmCostoHiladoVsFibra.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   520
      ControlSeparator=   110
   End
   Begin VB.TextBox TxtMes 
      Height          =   285
      Left            =   3960
      TabIndex        =   1
      Top             =   1320
      Width           =   735
   End
   Begin VB.TextBox TxtAno 
      Height          =   285
      Left            =   1800
      TabIndex        =   0
      Top             =   1320
      Width           =   735
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   6000
      Y1              =   1800
      Y2              =   1800
   End
   Begin VB.Label Label3 
      Caption         =   "Mes :"
      Height          =   255
      Left            =   3240
      TabIndex        =   13
      Top             =   1320
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "Año :"
      Height          =   255
      Left            =   1080
      TabIndex        =   12
      Top             =   1320
      Width           =   495
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Revisión Costos Hilandería Hilado VS Fibra "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   960
      TabIndex        =   11
      Top             =   240
      Width           =   4335
   End
End
Attribute VB_Name = "FrmCostoHiladoVsFibra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "VALORIZAR"
                VALORIZAR
        Case "ERRORES"
            With FrmErroresVal
                .Sano = TxtAno.Text
                .SMes = TxtMes.Text
                .Cargar
                .Show 1
            End With
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub VALORIZAR()
Dim strSQL As String
On Error GoTo hand

If MsgBox("Desea seguir con el proceso ?", vbYesNo, "Proceso") = vbYes Then
    strSQL = "costos_determina_hilados_producidos_con_fibras_mensual '20','" & TxtAno.Text & "','" & TxtMes.Text & "','6'"
    Call ExecuteSQL(cCONNECT, strSQL)
    
    MsgBox "SE HA EFECTUADO CON EXITO LA OPERACION", vbInformation, "AVISO"

End If


Exit Sub
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName

End Sub

Private Sub Reporte()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    
    
    If OptHiladoSinFibra.Value = True Then
        strSQL = "costos_determina_hilados_producidos_con_fibras_mensual '20','" & TxtAno.Text & "','" & TxtMes.Text & "','1' "
    ElseIf OptMatriz.Value = True Then
        strSQL = "costos_determina_hilados_producidos_con_fibras_mensual '20','" & TxtAno.Text & "','" & TxtMes.Text & "','2' "
    ElseIf OptFibraEnv.Value = True Then
        strSQL = "costos_determina_hilados_producidos_con_fibras_mensual '20','" & TxtAno.Text & "','" & TxtMes.Text & "','3' "
    ElseIf OptHilaVSfibraEnv.Value = True Then
        strSQL = "costos_determina_hilados_producidos_con_fibras_mensual '20','" & TxtAno.Text & "','" & TxtMes.Text & "','4' "
    ElseIf OptHilaHeather.Value = True Then
        strSQL = "costos_determina_hilados_producidos_con_fibras_mensual '20','" & TxtAno.Text & "','" & TxtMes.Text & "','5' "
    ElseIf OptValHilado.Value = True Then
        strSQL = "costos_determina_hilados_producidos_con_fibras_mensual '20','" & TxtAno.Text & "','" & TxtMes.Text & "','7' "
    ElseIf OptError.Value = True Then
        strSQL = "costos_determina_hilados_producidos_con_fibras_mensual '20','" & TxtAno.Text & "','" & TxtMes.Text & "','8' "
    ElseIf OptCosFibraTenidaProceso.Value = True Then
        strSQL = "costos_muestra_detalle_fibra_tenida_en_proceso_hilatura '" & TxtAno.Text & "','" & TxtMes.Text & "'"
    ElseIf OptAsignadoCosteo.Value = True Then
        strSQL = "costos_revisa_matriz_uso_mp_segun_hilado_producido '" & TxtAno.Text & "','" & TxtMes.Text & "'"
    ElseIf OptFibraSobraProceso.Value = True Then
        strSQL = "costos_hilanderia_muestra_fibra_sobrantes_proceso  '" & TxtAno.Text & "','" & TxtMes.Text & "'"
    End If
    
    
    

    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
     If OptHiladoSinFibra.Value = True Then
        oo.Workbooks.Open vRuta & "\rptCostosHiladoSinFibra.XLT"
    ElseIf OptMatriz.Value = True Then
        oo.Workbooks.Open vRuta & "\rptCostosHilados_MatrizInsumoProd.XLT"
    ElseIf OptFibraEnv.Value = True Then
         oo.Workbooks.Open vRuta & "\rptCostosHilados_FibrasEnv.XLT"
    ElseIf OptHilaVSfibraEnv.Value = True Then
        oo.Workbooks.Open vRuta & "\rptCostosHilados_HilaVSfibras.XLT"
    ElseIf OptHilaHeather.Value = True Then
        oo.Workbooks.Open vRuta & "\rptCostosHilados_HilaHeather.XLT"
    ElseIf OptValHilado.Value = True Then
        oo.Workbooks.Open vRuta & "\rptCostosHilados_ValorizacionHila.XLT"
    ElseIf OptError.Value = True Then
        oo.Workbooks.Open vRuta & "\rptCostosHilados_ErroresVal.XLT"
    ElseIf OptCosFibraTenidaProceso.Value = True Then
        oo.Workbooks.Open vRuta & "\rptCosFibraTenidaProceso.XLT"
    ElseIf OptAsignadoCosteo.Value = True Then
        oo.Workbooks.Open vRuta & "\rptCostosHilados_AsignadoCosteo.XLT"
    ElseIf OptFibraSobraProceso.Value = True Then
       oo.Workbooks.Open vRuta & "\rptCostosHilados_FibraSobraProceso.XLT"
    End If
    
    
    oo.Visible = True
    oo.displayalerts = False
    oo.Run "reporte", sRutaLogo, oRs, TxtAno.Text, UCase(Fecha(TxtMes.Text)), "Almacén Hilo - Santuario"
    
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub











Private Sub OptAsignadoCosteo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub OptCosFibraTenidaProceso_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub OptError_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub OptFibraEnv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub



Private Sub OptFibraSobraProceso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub OptHiladoSinFibra_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub OptHilaHeather_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub OptHilaVSfibraEnv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub OptMatriz_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub


Private Sub OptValHilado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)


    If KeyAscii = 13 Then
        TxtMes.SetFocus
    End If
    Call SoloNumeros(TxtAno, KeyAscii, False, 0, 4)
End Sub



Private Sub TxtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        OptHiladoSinFibra.SetFocus
    End If
    Call SoloNumeros(TxtMes, KeyAscii, False, 0, 2)
End Sub
