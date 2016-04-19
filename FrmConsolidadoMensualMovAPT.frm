VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmConsolidadoMensualMovAPT 
   Caption         =   "Consolidad Mensual Movimientos APT Confecciones"
   ClientHeight    =   3240
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12420
   LinkTopic       =   "Form1"
   ScaleHeight     =   3240
   ScaleWidth      =   12420
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FramLocal_Externo 
      Height          =   1935
      Left            =   6000
      TabIndex        =   13
      Top             =   480
      Width           =   2775
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   120
         TabIndex        =   16
         Top             =   1200
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmConsolidadoMensualMovAPT.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.OptionButton optExterno 
         Caption         =   "Externo"
         Height          =   375
         Left            =   1440
         TabIndex        =   15
         Top             =   480
         Width           =   855
      End
      Begin VB.OptionButton optLocal 
         Caption         =   "Local"
         Height          =   375
         Left            =   240
         TabIndex        =   14
         Top             =   480
         Width           =   735
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   120
      TabIndex        =   12
      Top             =   2160
      Width           =   12255
      _ExtentX        =   21616
      _ExtentY        =   900
      Custom          =   $"FrmConsolidadoMensualMovAPT.frx":0090
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1500
      ControlHeigth   =   490
      ControlSeparator=   30
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   495
      Left            =   120
      TabIndex        =   11
      Top             =   2640
      Width           =   1545
      _ExtentX        =   2725
      _ExtentY        =   873
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~1~~0~Falso~Falso~&Salir~"
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1500
      ControlHeigth   =   490
      ControlSeparator=   500
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   1680
      TabIndex        =   4
      Top             =   0
      Width           =   8775
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   2955
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   240
         Width           =   4095
      End
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   2955
         TabIndex        =   6
         Top             =   720
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   98566147
         CurrentDate     =   37987
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         Height          =   195
         Index           =   2
         Left            =   1875
         TabIndex        =   8
         Top             =   315
         Width           =   660
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   1875
         TabIndex        =   7
         Top             =   840
         Width           =   750
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Opciones"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   1680
      TabIndex        =   0
      Top             =   1440
      Width           =   8775
      Begin VB.OptionButton OptKardex_Sunat_Resumido 
         Caption         =   "Kardex Sunat Resumido"
         Height          =   255
         Left            =   6360
         TabIndex        =   10
         Top             =   240
         Width           =   2055
      End
      Begin VB.OptionButton OptKardex_Sunat 
         Caption         =   "Kardex Sunat"
         Height          =   255
         Left            =   4560
         TabIndex        =   9
         Top             =   240
         Width           =   1335
      End
      Begin VB.OptionButton OptPrendas 
         Caption         =   "Prendas"
         Height          =   255
         Left            =   480
         TabIndex        =   3
         Top             =   240
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.OptionButton OptSoles 
         Caption         =   "Soles"
         Height          =   255
         Left            =   1920
         TabIndex        =   2
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton OptDolares 
         Caption         =   "Dolares"
         Height          =   255
         Left            =   3360
         TabIndex        =   1
         Top             =   240
         Width           =   1215
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   1920
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmConsolidadoMensualMovAPT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim STRSQL As String

Dim Tip_Item, Tip_Presentacion, Flg_Pre_Tenido As String
Dim sOpcion As Integer

Private Sub cboAlmacen_Click()
'Tip_Item = DevuelveCampo("select tip_item from tx_almacen where cod_almacen ='" & Mid(cboAlmacen.Text, 1, 2) & "'", cCONNECT)
'Tip_Presentacion = DevuelveCampo("select Tip_Presentacion from tx_almacen where cod_almacen ='" & Mid(cboAlmacen.Text, 1, 2) & "'", cCONNECT)
'Flg_Pre_Tenido = DevuelveCampo("select Flg_Pre_Tenido from tx_almacen where cod_almacen ='" & Mid(cboAlmacen.Text, 1, 2) & "'", cCONNECT)
End Sub

Private Sub Form_Load()
DTAnoMes.Value = Date
FillAlmacen

'Me.FunctButt3.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
FramLocal_Externo.Visible = False

End Sub

Private Sub FillAlmacen()
Dim rstAux As ADODB.Recordset
    
    STRSQL = "select cod_almacen, Nom_Almacen from cf_almacen where flg_apt='*' OR FLG_SALDOS_POR_INGRESAR ='*'"

    Set rstAux = CargarRecordSetDesconectado(STRSQL, cCONNECT)
    cboAlmacen.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            cboAlmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
            .MoveNext
        Loop
        .Close
    End With
    If cboAlmacen.ListCount > 0 Then cboAlmacen.ListIndex = 0
    Set rstAux = Nothing
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        If optLocal.Value = True Then
            Reporte_local_externo (1)
        Else
            Reporte_local_externo (2)
        End If
    Case "SALIR"
        FramLocal_Externo.Visible = False
End Select
End Sub
Sub Reporte_local_externo(tipo As Integer)
On Error GoTo ErrorImpresion
Dim oo As Object
Dim Cadena, Cadena1 As String
'    If OptPrendas Then
'        sOpcion = 0
'    ElseIf optSoles Then
'        sOpcion = 1
'    Else
'        sOpcion = 2
'    End If
'
'    Set oo = CreateObject("excel.application")
'    If tipo = 1 Then
'        Cadena = "Costos_Reporte_Consolidado_Mensual_Almacen_APT_Confecciones_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
'        Cadena1 = "Costos_Reporte_Consolidado_Mensual_Almacen_APT_Confecciones '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & sOpcion & "','S'"
'    Else
'        Cadena = "Costos_Reporte_Consolidado_Mensual_Almacen_APT_Confecciones_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
'        Cadena1 = "Costos_Reporte_Consolidado_Mensual_Almacen_APT_Confecciones '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & sOpcion & "','N'"
'    End If
        Cadena = "Costos_Reporte_Consolidado_Mensual_Almacen_APT_Confecciones_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        Cadena1 = "Costos_Reporte_Consolidado_Mensual_Almacen_APT_Confecciones '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
 
    oo.Workbooks.Open vRuta & "\RptConsolidadoMensualAPT.XLT"
   
    oo.Visible = True
    oo.DisplayAlerts = False
    
    Dim sDescripcionOpcion As String
    
    sDescripcionOpcion = Empty
    If OptPrendas.Value = True Then sDescripcionOpcion = OptPrendas.Caption
    If optSoles.Value = True Then sDescripcionOpcion = optSoles.Caption
    If OptDolares.Value = True Then sDescripcionOpcion = OptDolares.Caption
        
    oo.Run "reporte", Cadena, Cadena1, cCONNECT, cboAlmacen.Text, Year(DTAnoMes) & "/" & Format(Month(DTAnoMes), "00"), UCase(Trim(sDescripcionOpcion))
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "IMPRIMIR"
        If OptKardex_Sunat = True Then
            Call Reporte_Kardex_Sunat
        ElseIf OptKardex_Sunat_Resumido = True Then
            Call Reporte_Kardex_Sunat_Resumen
        Else
            FramLocal_Externo.Visible = True
'            Call Reporte
        End If
             
            
                   
    Case "CIERRE"
        Call Cierre
    Case "KARDEX"
       ' Load FrmClasificacionKardex
      
        FrmClasificacionKardex.sCodigo = Mid(cboAlmacen.Text, 1, 2)
        Set FrmClasificacionKardex.oParent = Me
        FrmClasificacionKardex.Show 1
          Set FrmClasificacionKardex = Nothing
          
    Case "VERGUIAS"
        Call ImprimirGUIASaREVISAR
        
    Case "REMEINSA"
        Call IMPRIMIR
    Case "SALDOVAL"
          Reporte_Saldos_Valorizados_Esperados
    Case "SALDOSFINALES"
        Reporte_Saldos_Finales
    
    Case "MOVSINVALORIZ"
        Call Reporte_MOVSINVALORIZACION
        
        
    End Select
End Sub

'Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
'Select Case ActionName
'Case "IMPRIMIR"
'    If OptKardex_Sunat = True Then
'        Call Reporte_Kardex_Sunat
'    ElseIf OptKardex_Sunat_Resumido = True Then
'        Call Reporte_Kardex_Sunat_Resumen
'    Else
'        Call Reporte
'    End If
'Case "CIERRE"
'    Call Cierre
'Case "KARDEX"
'   ' Load FrmClasificacionKardex
'
'    FrmClasificacionKardex.sCodigo = Mid(cboAlmacen.Text, 1, 2)
'    Set FrmClasificacionKardex.oparent = Me
'    FrmClasificacionKardex.Show 1
'      Set FrmClasificacionKardex = Nothing
'
'Case "VERGUIAS"
'    Call ImprimirGUIASaREVISAR
'
'Case "REMEINSA"
'    Call IMPRIMIR
'Case "SALDOVAL"
'      Reporte_Saldos_Valorizados_Esperados
'Case "SALDOSFINALES"
'    Reporte_Saldos_Finales
'
'Case "MOVSINVALORIZ"
'    Call Reporte_MOVSINVALORIZACION
'
'
'End Select
'End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "SALIR"
        Unload Me
    End Select
    
End Sub


Private Sub Reporte_Saldos_Finales()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim STRSQL As String
    
    STRSQL = "Costos_Reporte_Consolidado_Mensual_Almacen_APT_Confecciones_solo_stocks '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(CDate(DTAnoMes.Value)) & "','" & Format(Month(CDate(DTAnoMes.Value)), "00") & "'"

    Set oRs = CargarRecordSetDesconectado(STRSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    STRSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(STRSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\RptConsolidadoMensualAPT_Saldosfinales.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    
    Dim sDescripcionOpcion As String
    
    sDescripcionOpcion = Empty
    If OptPrendas.Value = True Then sDescripcionOpcion = OptPrendas.Caption
    If optSoles.Value = True Then sDescripcionOpcion = optSoles.Caption
    If OptDolares.Value = True Then sDescripcionOpcion = OptDolares.Caption
    
    oo.Run "reporte", oRs, cboAlmacen.Text, Year(DTAnoMes) & "/" & Format(Month(DTAnoMes), "00"), UCase(Trim(sDescripcionOpcion))
    
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



Sub Reporte_Saldos_Valorizados_Esperados()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim STRSQL As String
    Dim MES As String
    
    
    
    STRSQL = "COSTOS_MUESTRA_Asignacion_Saldos_Prendas_Esperadas '" & Year(CDate(DTAnoMes.Value)) & "','" & Format(Month(CDate(DTAnoMes.Value)), "00") & "'"

    Set oRs = CargarRecordSetDesconectado(STRSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    STRSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(STRSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptSaldosValor.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    MES = Format(Month(CDate(DTAnoMes.Value)), "00")
    oo.Run "reporte", sRutaLogo, oRs, Year(CDate(DTAnoMes.Value)), Fecha(MES)
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Sub Reporte_MOVSINVALORIZACION()
On Error GoTo Fin

Dim oo As Object, vRutaLogo As String
Dim STRSQL As String
Dim oRs As ADODB.Recordset
    'Year(CDate(DTAnoMes.Value)) & "','" & Format(Month(CDate(DTAnoMes.Value))
    ' Mid(cboAlmacen.Text, 1, 2)
    
    STRSQL = "EXEC COSTOS_MUESTRA_Valorizacion_TiposMov_Ano_Mes_Apt_SIN_DATOS '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(CDate(DTAnoMes.Value)) & "','" & Format(Month(CDate(DTAnoMes.Value)), "00") & "'"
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
    
    oo.Workbooks.Open vRuta & "\rpt_Costos_MuestraSinValorizacion.xlt"
    
    oo.DisplayAlerts = False
    oo.Visible = True
    oo.Run "REPORTE", vRutaLogo, oRs
    'oo.Run "REPORTE", vRutaLogo, oRs
    Screen.MousePointer = vbNormal
    Set oo = Nothing
Exit Sub
Fin:
    Screen.MousePointer = vbNormal
    MsgBox err.Description
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim Cadena, Cadena1 As String
    If OptPrendas Then
        sOpcion = 0
    ElseIf optSoles Then
        sOpcion = 1
    Else
        sOpcion = 2
    End If

    Set oo = CreateObject("excel.application")
    'If Tip_Item = "T" And Tip_Presentacion = "C" And Flg_Pre_Tenido = "N" Then
    Cadena = "Costos_Reporte_Consolidado_Mensual_Almacen_APT_Confecciones_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    Cadena1 = "Costos_Reporte_Consolidado_Mensual_Almacen_APT_Confecciones '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
    oo.Workbooks.Open vRuta & "\RptConsolidadoMensualAPT.XLT"
    'Else
    '    MsgBox "Consolidado no disponible para Almacén selecionado", vbInformation
    '    Exit Sub
    'End If
    oo.Visible = True
    oo.DisplayAlerts = False
    
    Dim sDescripcionOpcion As String
    
    sDescripcionOpcion = Empty
    If OptPrendas.Value = True Then sDescripcionOpcion = OptPrendas.Caption
    If optSoles.Value = True Then sDescripcionOpcion = optSoles.Caption
    If OptDolares.Value = True Then sDescripcionOpcion = OptDolares.Caption
        
    oo.Run "reporte", Cadena, Cadena1, cCONNECT, cboAlmacen.Text, Year(DTAnoMes) & "/" & Format(Month(DTAnoMes), "00"), UCase(Trim(sDescripcionOpcion))
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Sub Reporte_Kardex_Sunat()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim oRs As New ADODB.Recordset
Dim STRSQL As String
Dim sRutaLogo As String

    Set oo = CreateObject("excel.application")
    STRSQL = "COSTOS_KARDEX_VALORIZADO_DETALLE_APT_MANUFACTURA '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','S','N'"
    Set oRs = CargarRecordSetDesconectado(STRSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    oo.Workbooks.Open vRuta & "\RptConsolidadoMensualAPT_Manufactura_Kardex_Sunat.XLT"
       
    STRSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(STRSQL, cCONNECT)
    oo.Visible = True
    oo.DisplayAlerts = False
            
    oo.Run "reporte", sRutaLogo, oRs, cboAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00")
          
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte Kardex Sunat"
End Sub

Sub Reporte_Kardex_Sunat_Resumen()
       On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim oRs1 As New Recordset
    Dim STRSQL As String
    Dim strSQL1 As String
    Dim NOM_PLANTILLA As String
        
    '''''**************************************************************************
'    '''''ALMACEN  06
'    If Tip_Item = "T" And Tip_Presentacion = "C" Then
'        strSQL = "ct_kardex_mensual_telas_crudas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','s','N','S','1'"
'        strSQL1 = "ct_kardex_mensual_telas_crudas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','s','N','S','2'"
'        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_Tela_Cruda_SUNAT_Familia_resumido.XLTM"
'    ''''ALMACEN  07
'    ElseIf Tip_Item = "T" And Tip_Presentacion = "T" Then
'        strSQL = "ct_kardex_mensual_telas_acabadas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','s','N','S','1'"
'        strSQL1 = "ct_kardex_mensual_telas_acabadas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','s','N','S','2'"
'        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_Tela_Acabada_SUNAT_Familia_resumido.XLTM"
'    ElseIf Tip_Item = "I" Then
'        ''''''''strSQL = "ct_kardex_mensual_items_avios '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','S','N'"
'        ''''''''NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_SUNAT.XLTM"
'    ''''ALAMCEN  04
'    ElseIf Tip_Item = "H" And Tip_Presentacion = "C" Then
        STRSQL = "COSTOS_KARDEX_VALORIZADO_DETALLE_APT_MANUFACTURA '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','s','N','S','1'"
        strSQL1 = "COSTOS_KARDEX_VALORIZADO_DETALLE_APT_MANUFACTURA '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','s','N','S','2'"
'        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_hILO_CRUDO_SUNAT_Familia_resumido_INKA.XLTM"
    ''''ALMACEN   05
'    ElseIf Tip_Item = "H" And Tip_Presentacion = "T" Then
'        'NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_saldo_final_05.XLT"
'    Else
'        MsgBox "Consolidado no disponible para Almacén selecionado", vbInformation
'        Exit Sub
'    End If
    '''*******************************''''**********
    
            Set oRs = CargarRecordSetDesconectado(STRSQL, cCONNECT)
            If oRs.RecordCount = 0 Then
                MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
                Exit Sub
            End If

            Set oRs1 = CargarRecordSetDesconectado(strSQL1, cCONNECT)
            
            Dim oo As Object
            Dim sRutaLogo As String, sTitulo As String
            
            Set oo = CreateObject("excel.application")
            STRSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
            sRutaLogo = DevuelveCampo(STRSQL, cCONNECT)
            oo.Workbooks.Open vRuta & "\RptConsolidadoMensualAPT_Manufactura_Kardex_Sunat_resumido.xltm"
            oo.Visible = True
            oo.DisplayAlerts = False
                                
            oo.Run "reporte", sRutaLogo, oRs, oRs1, cboAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00")
            Set oo = Nothing
    Exit Sub
                        
SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Cierre()
On Error GoTo errx

If Mid(cboAlmacen.Text, 1, 2) = "61" Or Mid(cboAlmacen.Text, 1, 2) = "69" Then
    ExecuteCommandSQL cCONNECT, "Costos_Cierre_Almacen_Apt_Confecciones '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
Else
    Aviso "Almacén Incorrecto", 1
    Exit Sub
End If

Aviso "Proceso Culminó satisfactoriamente", 2

Exit Sub
errx:
    ErrorHandler err, "Reporte"
End Sub


Private Sub ImprimirGUIASaREVISAR()
   On Error GoTo ERROR
   
   Dim oRs As Recordset
   STRSQL = "EXEC costos_revisa_guias_con_fecha_distinta_al_movimiento_apt '" & Mid(cboAlmacen.Text, 1, 2) & "', '" & Year(DTAnoMes) & "', '" & Format(Month(DTAnoMes), "00") & "' "
   Set oRs = CargarRecordSetDesconectado(STRSQL, cCONNECT)
      
   If oRs.RecordCount > 0 Then
        Dim oo As Object, vRutaLogo As Variant
        Dim sRutaLogo As String
        Dim sTitulo As String
    
        STRSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
        sRutaLogo = DevuelveCampo(STRSQL, cCONNECT)
        sRutaLogo = CStr(IIf(IsNull(sRutaLogo), "", sRutaLogo))
        
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\RptGUIASconFACTURASporREVISAR.XLT"
        oo.DisplayAlerts = False
        oo.Visible = True
        
        oo.Run "REPORTE", sRutaLogo, oRs, cboAlmacen.Text, CStr(Month(DTAnoMes.Value)) & " / " & CStr(Year(DTAnoMes.Value))
        Set oo = Nothing
   Else
        MsgBox "No se han encontrado datos para imprirmir....", vbInformation
   End If
   Exit Sub
   
ERROR:
    ErrorHandler err, "[COSTOS] : Guias con facturas por Revisar"
End Sub


Private Sub IMPRIMIR()
   On Error GoTo ERROR
   
   Dim oRs As Recordset
   STRSQL = "EXEC CF_MUESTRA_INGRESO_SALDOS_ALMACEN_MENSUAL '" & Year(DTAnoMes) & "', '" & Format(Month(DTAnoMes), "00") & "' "
   Set oRs = CargarRecordSetDesconectado(STRSQL, cCONNECT)
      
   If oRs.RecordCount > 0 Then
        Dim oo As Object, vRutaLogo As Variant
        Dim sRutaLogo As String
        Dim sTitulo As String
    
        STRSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
        sRutaLogo = DevuelveCampo(STRSQL, cCONNECT)
        sRutaLogo = CStr(IIf(IsNull(sRutaLogo), "", sRutaLogo))
        
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\RptResumenMensualIngSaldos.XLT"
        oo.DisplayAlerts = False
        oo.Visible = True
        
        oo.Run "REPORTE", sRutaLogo, oRs, CStr(Month(DTAnoMes.Value)) & " / " & CStr(Year(DTAnoMes.Value))
        Set oo = Nothing
   Else
        MsgBox "No se han encontrado datos para imprirmir....", vbInformation
   End If
   Exit Sub
   
ERROR:
    ErrorHandler err, "[COSTOS] : Guias con facturas por Revisar"
End Sub



