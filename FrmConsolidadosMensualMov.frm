VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmConsolidadosMensualMov 
   Caption         =   "Consolidados Mensuales Mov. Almacenes Textiles"
   ClientHeight    =   4500
   ClientLeft      =   3075
   ClientTop       =   2685
   ClientWidth     =   8115
   LinkTopic       =   "Form1"
   ScaleHeight     =   4500
   ScaleWidth      =   8115
   Begin VB.Frame Fra_mov 
      Caption         =   "Movimiento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   1320
      TabIndex        =   14
      Top             =   2760
      Visible         =   0   'False
      Width           =   5055
      Begin VB.TextBox TxtDes_TipMov 
         Height          =   315
         Left            =   1860
         TabIndex        =   16
         Top             =   240
         Width           =   2925
      End
      Begin VB.TextBox TxtCod_TipMov 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1080
         MaxLength       =   12
         TabIndex        =   15
         Top             =   240
         Width           =   765
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Mov:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   17
         Top             =   240
         Width           =   720
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Tipo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   0
      TabIndex        =   10
      Top             =   1200
      Width           =   8055
      Begin VB.OptionButton OptKardexSunat 
         Caption         =   "Kardex Sunat"
         Height          =   255
         Left            =   240
         TabIndex        =   21
         Top             =   960
         Width           =   2415
      End
      Begin VB.OptionButton OptKardexSunat_Resumido 
         Caption         =   "Kardex Sunat Resumido"
         Height          =   255
         Left            =   2715
         TabIndex        =   20
         Top             =   975
         Width           =   2895
      End
      Begin VB.OptionButton OptSoles_Stock 
         Caption         =   "Saldos Finales"
         Height          =   255
         Left            =   5880
         TabIndex        =   19
         Top             =   240
         Width           =   1575
      End
      Begin VB.OptionButton optFamilia 
         Caption         =   "Resumido por Familia"
         Height          =   255
         Left            =   2715
         TabIndex        =   18
         Top             =   615
         Width           =   2895
      End
      Begin VB.OptionButton Opt_Resumen 
         Caption         =   "Resumido por tipo movimiento"
         Height          =   255
         Left            =   240
         TabIndex        =   13
         Top             =   600
         Width           =   2895
      End
      Begin VB.OptionButton OptDetallado 
         Caption         =   "Consolidado Detallado"
         Height          =   255
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Value           =   -1  'True
         Width           =   1935
      End
      Begin VB.OptionButton OptResumido 
         Caption         =   "Resumido por tipo movimiento(T03)"
         Height          =   255
         Left            =   2715
         TabIndex        =   11
         Top             =   240
         Width           =   2895
      End
   End
   Begin VB.Frame FraOpcion 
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
      Left            =   1440
      TabIndex        =   6
      Top             =   2805
      Width           =   4815
      Begin VB.OptionButton OptDolares 
         Caption         =   "Dolares"
         Height          =   255
         Left            =   3240
         TabIndex        =   9
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton OptSoles 
         Caption         =   "Soles"
         Height          =   255
         Left            =   1920
         TabIndex        =   8
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton OptKilos 
         Caption         =   "Kilos"
         Height          =   255
         Left            =   480
         TabIndex        =   7
         Top             =   240
         Value           =   -1  'True
         Width           =   975
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   825
      Left            =   2190
      TabIndex        =   5
      Top             =   3600
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   1455
      Custom          =   $"FrmConsolidadosMensualMov.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   800
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8055
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   4095
      End
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   1560
         TabIndex        =   3
         Top             =   720
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   60817411
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   480
         TabIndex        =   4
         Top             =   840
         Width           =   750
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         Height          =   195
         Index           =   2
         Left            =   480
         TabIndex        =   2
         Top             =   315
         Width           =   660
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   3480
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmConsolidadosMensualMov"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim STRSQL As String

Dim Tip_Item, Tip_Presentacion, Flg_Pre_Tenido As String, Flg_Hilados_Propios As String, Flg_Almacen_Produccion_Tint_Hilos As String
Dim sOpcion As Integer
Public CODIGO As String
Public DESCRIPCION As String


Private Sub cboAlmacen_Click()
Dim Rs As New ADODB.Recordset

Set Rs = CargarRecordSetDesconectado("select * from tx_almacen where cod_almacen ='" & Mid(cboAlmacen.Text, 1, 2) & "'", cCONNECT)
With Rs
  If Not (.BOF And .EOF) Then
    Tip_Item = !Tip_Item
    Tip_Presentacion = !Tip_Presentacion
    Flg_Pre_Tenido = !Flg_Pre_Tenido
    Flg_Hilados_Propios = !Flg_Hilados_Propios
    Flg_Almacen_Produccion_Tint_Hilos = !Flg_Almacen_Produccion_Tint_Hilos
  End If
End With
End Sub

Private Sub Form_Load()
DTAnoMes.Value = Date
FillAlmacen
End Sub

Private Sub FillAlmacen()
Dim rstAux As ADODB.Recordset
    
    STRSQL = "SELECT Cod_Almacen, Nom_Almacen FROM TX_ALMACEN "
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
If Not oparent Is Nothing Then oparent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    If Me.OptDetallado Or Me.optFamilia Then
        Call Reporte
    End If

    If Me.OptResumido Then
        Call Reporte_Resumido
    End If
    If Me.Opt_Resumen Then
        Call Reporte_OTRO
    End If
    
    If OptSoles_Stock Then
        Reporte_stock_soles
    End If
    
    If OptKardexSunat Then
        Reporte_Sunat_detallado
    End If
    
    If OptKardexSunat_Resumido Then
        Reporte_Sunat_resumido
    End If

Case "IMPDETA"
    If Trim(Mid(cboAlmacen, 1, 2)) <> "38" Then MsgBox "Esta opción solo funciona para el almacén 38": Exit Sub
    Reporte_DETALLE
    
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub Reporte_DETALLE()

On Error GoTo Fin

Dim oo As Object, vRutaLogo As String
Dim STRSQL As String
Dim oRs As ADODB.Recordset
    
    
    STRSQL = "EXEC COSTOS_DETALLE_SALIDAS_TELA_ALMACEN_DESARROLLO '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    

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
    
    oo.Workbooks.Open vRuta & "\rptDetalle_MovT60.xlt"
    
    oo.DisplayAlerts = False
    oo.Visible = True
    oo.Run "REPORTE", vRutaLogo, oRs, "AÑO : " & Year(DTAnoMes) & "  MES :" & MonthName(Month(DTAnoMes)) & ""
    ''' Format(Month(DTAnoMes), "00") & "'
    
    
            
    Screen.MousePointer = vbNormal
    Set oo = Nothing
Exit Sub
Fin:
    Screen.MousePointer = vbNormal
    MsgBox err.Description
End Sub



Private Sub Reporte_Sunat_detallado()
  On Error GoTo SALTO_ERROR
Dim STRSQL As String
Dim oRs As ADODB.Recordset

If Mid(cboAlmacen, 1, 2) = "30" Then
    STRSQL = "ct_kardex_mensual_textil_tejeduria_hilo_crudo '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','N'"
ElseIf Mid(cboAlmacen, 1, 2) = "38" Then
    STRSQL = "ct_kardex_mensual_textil_telas_acabadas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','N'"
ElseIf Mid(cboAlmacen, 1, 2) = "25" Or Mid(cboAlmacen, 1, 2) = "28" Then
    STRSQL = "ct_kardex_mensual_textil_telas_acabadas_crudo_pretenido '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','N'"
ElseIf Mid(cboAlmacen, 1, 2) = "50" Then
    STRSQL = "ct_kardex_mensual_textil_telas_crudas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','N'"
ElseIf Mid(cboAlmacen, 1, 2) = "20" Then
    STRSQL = "ct_kardex_mensual_textil_telas_Hilado_Crudo '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','N'"
ElseIf Mid(cboAlmacen, 1, 2) = "21" Then
    STRSQL = "ct_kardex_mensual_textil_tinto_hilo_tenido '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','N'"
End If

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
            
            If Mid(cboAlmacen, 1, 2) = "30" Then
                oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Hilo_Crudo_SUNAT_Familia_detallado_tej.XLTM"
            ElseIf Mid(cboAlmacen, 1, 2) = "38" Then
                oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Telas_Acabadas_SUNAT_Familia_Detallado.XLTM"
            ElseIf Mid(cboAlmacen, 1, 2) = "25" Or Mid(cboAlmacen, 1, 2) = "28" Then
                 oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Hilo_Crudo_Pretenido_SUNAT_Familia_Detallado.XLTM"
            ElseIf Mid(cboAlmacen, 1, 2) = "50" Then
                 oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Item_Telas_Crudas_SUNAT.XLT"
            ElseIf Mid(cboAlmacen, 1, 2) = "20" Then
                 oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Telas_Hilado_Crudo_SUNAT_Familia_Detallado.XLTM"
            ElseIf Mid(cboAlmacen, 1, 2) = "21" Then
                 oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Hilo_Tenido_SUNAT_Familia_Detallado_tinto.XLTM"
            End If
            
            oo.Visible = True
            oo.DisplayAlerts = False
            
            oo.Run "reporte", sRutaLogo, oRs, cboAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00")
            
            
            Set oo = Nothing
    
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption

End Sub

Private Sub Reporte_Sunat_resumido()
  On Error GoTo SALTO_ERROR
Dim STRSQL As String
Dim oRs As ADODB.Recordset
Dim oRs1 As ADODB.Recordset

If Mid(cboAlmacen, 1, 2) = "30" Then
    STRSQL = "ct_kardex_mensual_textil_tejeduria_hilo_crudo '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','1'"
ElseIf Mid(cboAlmacen, 1, 2) = "38" Then
    STRSQL = "ct_kardex_mensual_textil_telas_acabadas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','1'"
ElseIf Mid(cboAlmacen, 1, 2) = "25" Or Mid(cboAlmacen, 1, 2) = "28" Then
    STRSQL = "ct_kardex_mensual_textil_telas_acabadas_crudo_pretenido '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','1'"
ElseIf Mid(cboAlmacen, 1, 2) = "50" Then
    STRSQL = "ct_kardex_mensual_textil_telas_crudas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','1'"
ElseIf Mid(cboAlmacen, 1, 2) = "20" Then
    STRSQL = "ct_kardex_mensual_textil_telas_Hilado_Crudo '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','1'"
ElseIf Mid(cboAlmacen, 1, 2) = "21" Then
    STRSQL = "ct_kardex_mensual_textil_tinto_hilo_tenido '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','1'"
End If

Set oRs = CargarRecordSetDesconectado(STRSQL, cCONNECT)
            If oRs.RecordCount = 0 Then
                MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
                Exit Sub
            End If
            
If Mid(cboAlmacen, 1, 2) = "30" Then
    STRSQL = "ct_kardex_mensual_textil_tejeduria_hilo_crudo '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','2'"
ElseIf Mid(cboAlmacen, 1, 2) = "38" Then
    STRSQL = "ct_kardex_mensual_textil_telas_acabadas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','2'"
ElseIf Mid(cboAlmacen, 1, 2) = "25" Or Mid(cboAlmacen, 1, 2) = "28" Then
    STRSQL = "ct_kardex_mensual_textil_telas_acabadas_crudo_pretenido '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','2'"
ElseIf Mid(cboAlmacen, 1, 2) = "50" Then
    STRSQL = "ct_kardex_mensual_textil_telas_crudas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','2'"
ElseIf Mid(cboAlmacen, 1, 2) = "20" Then
    STRSQL = "ct_kardex_mensual_textil_telas_Hilado_Crudo '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','2'"
ElseIf Mid(cboAlmacen, 1, 2) = "21" Then
    STRSQL = "ct_kardex_mensual_textil_tinto_hilo_tenido '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','2'"
End If

Set oRs1 = CargarRecordSetDesconectado(STRSQL, cCONNECT)
            
            Dim oo As Object
            Dim sRutaLogo As String, sTitulo As String
            
            Set oo = CreateObject("excel.application")
            STRSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
            sRutaLogo = DevuelveCampo(STRSQL, cCONNECT)
            If Mid(cboAlmacen, 1, 2) = "30" Then
                oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Hilo_crudo_SUNAT_Familia_resumido_tej.XLTM"
            ElseIf Mid(cboAlmacen, 1, 2) = "38" Then
                oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Telas_Acabadas_SUNAT_Familia_resumido.xltm"
            ElseIf Mid(cboAlmacen, 1, 2) = "25" Or Mid(cboAlmacen, 1, 2) = "28" Then
                 oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Hilo_Crudo_Pretenido_SUNAT_Familia_resumido.XLTM"
            ElseIf Mid(cboAlmacen, 1, 2) = "50" Then
                 oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Tela_Cruda_Hialpesa_SUNAT_Familia_resumido.xltm"
            ElseIf Mid(cboAlmacen, 1, 2) = "20" Then
                 oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Telas_Hilado_Crudo_SUNAT_Familia_resumido.xltm"
            ElseIf Mid(cboAlmacen, 1, 2) = "21" Then
                 oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Hilo_Tenido_SUNAT_Familia_resumido_Tinto.xltm"
            End If
            
            
            oo.Visible = True
            oo.DisplayAlerts = False
                                
            oo.Run "reporte", sRutaLogo, oRs, oRs1, cboAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00")
            Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption

End Sub


Private Sub Reporte_stock_soles()
On Error GoTo ErrorImpresion
Dim oo As Object
    Dim Cadena As String
    Dim oRs As New Recordset
    

    Set oo = CreateObject("excel.application")
    If Tip_Item = "T" And Tip_Presentacion = "C" And Flg_Pre_Tenido = "N" And OptSoles_Stock Then
        Cadena = "costos_tx_almacen_tela_cruda_tejeduria_consolidado_mensual_solo_stocks '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensualMovTelCru_stock_soles.XLT"
    ElseIf Tip_Item = "H" And Tip_Presentacion = "C" And Flg_Pre_Tenido = "S" And OptSoles_Stock Then
        Cadena = "costos_th_almacen_tela_cruda_consolidado_mensual_solo_stocks '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensualMovHILOpRE_stock_soles.XLT"
    ElseIf Tip_Item = "H" And Tip_Presentacion = "T" And Flg_Pre_Tenido = "N" And OptSoles_Stock Then
        Cadena = "costos_th_almacen_hilado_Tenido_consolidado_mensual_solo_stocks '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensualMovHiloTeñido_stock_soles.XLT"
    ElseIf Tip_Item = "T" And Tip_Presentacion = "C" And Flg_Pre_Tenido = "S" And OptSoles_Stock Then
        Cadena = "costos_ti_almacen_tela_cruda_consolidado_mensual_solo_stocks '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensualMovTelasPre_stock_soles.XLT"
    ElseIf Tip_Item = "H" And Tip_Presentacion = "C" And Flg_Pre_Tenido = "N" And OptSoles_Stock Then
        Cadena = "costos_tx_almacen_Hilados_tejeduria_consolidado_mensual_solo_stocks '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensualMovHilosCrudos_stock_soles.XLT"
    ElseIf Tip_Item = "T" And Tip_Presentacion = "T" And OptSoles_Stock Then
        Cadena = "costos_ti_almacen_tela_Tenida_consolidado_mensual_solo_stocks '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensualMovTelaTeñida_stock_soles.XLT"
    Else
        MsgBox "Consolidado no disponible para Almacén selecionado", vbInformation
        Exit Sub
    End If
    
        Set oRs = CargarRecordSetDesconectado(Cadena, cCONNECT)
        
         If oRs.RecordCount = 0 Then
            MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
            Exit Sub
        End If
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", oRs, cboAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00"), cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim Cadena, Cadena1 As String
    If OptKilos Then
        sOpcion = 0
    ElseIf OptSoles Then
        sOpcion = 1
    Else
        sOpcion = 2
    End If

    Set oo = CreateObject("excel.application")
    If Tip_Item = "T" And Tip_Presentacion = "C" And Flg_Pre_Tenido = "N" Then
        Cadena = "costos_tx_almacen_tela_cruda_tejeduria_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        If OptDetallado Then
            Cadena1 = "costos_tx_almacen_tela_cruda_tejeduria_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
            oo.Workbooks.Open vRuta & "\RptConsolidadoMensualMovTelCru.XLT"
        Else
            Cadena1 = "costos_tx_almacen_tela_cruda_tejeduria_consolidado_mensual_resumido '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
            oo.Workbooks.Open vRuta & "\RptConsolidadoMensualMovTelCru_Resumido.XLT"
        End If
        
    ElseIf Tip_Item = "T" And Tip_Presentacion = "C" And Flg_Pre_Tenido = "S" And OptDetallado Then
        Cadena = "costos_ti_almacen_tela_cruda_clientes_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        Cadena1 = "costos_ti_almacen_tela_cruda_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensualMovTelCru.XLT"
    ElseIf Tip_Item = "T" And Tip_Presentacion = "C" And Flg_Pre_Tenido = "S" And optFamilia Then
        Cadena = "costos_ti_almacen_tela_cruda_consolidado_mensual_tintoreria '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion) & ",'S'"
        Cadena1 = "costos_ti_almacen_tela_cruda_consolidado_mensual_tintoreria '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensualMovTelCruFam.XLT"
    ElseIf Tip_Item = "T" And Tip_Presentacion = "T" And OptDetallado Then
        Cadena = "costos_ti_almacen_tela_Tenida_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        Cadena1 = "costos_ti_almacen_tela_Tenida_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensualMovTelTen.XLT"
    ElseIf Tip_Item = "T" And Tip_Presentacion = "T" And optFamilia Then
        Cadena = "costos_ti_almacen_tela_Tenida_consolidado_mensual_resumido '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion) & ",'S'"
        Cadena1 = "costos_ti_almacen_tela_Tenida_consolidado_mensual_resumido '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensualMovTelCruFam.XLT"
    ElseIf Tip_Item = "H" And Tip_Presentacion = "C" And Flg_Pre_Tenido = "S" Then
        Cadena = "exec costos_th_almacen_tela_cruda_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion) & ",'X'"
        Cadena1 = "exec costos_th_almacen_tela_cruda_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptConsolidadoMensualMovHilTen.XLT"
    ElseIf Tip_Item = "H" And Tip_Presentacion = "T" And Flg_Hilados_Propios = "S" And Flg_Almacen_Produccion_Tint_Hilos = "N" Then
        Cadena = "exec costos_th_almacen_hilado_Tenido_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion) & ",'X'"
        Cadena1 = "exec costos_th_almacen_hilado_Tenido_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptConsolidadoMensualMovHilTenido.XLT"
   ElseIf Tip_Item = "H" And OptDetallado Then
        Cadena = "exec costos_tx_almacen_Hilados_tejeduria_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        Cadena1 = "exec costos_tx_almacen_Hilados_tejeduria_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptConsolidadoMensualMovHilCru.XLT"
    Else
        MsgBox "Consolidado no disponible para Almacén selecionado", vbInformation
        Exit Sub
    End If
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Cadena, Cadena1, cboAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00"), cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Sub Reporte_Familia()

On Error GoTo ErrorImpresion
Dim oo As Object
Dim Cadena, Cadena1 As String
    If OptKilos Then
        sOpcion = 0
    ElseIf OptSoles Then
        sOpcion = 1
    Else
        sOpcion = 2
    End If

    Set oo = CreateObject("excel.application")
    If Tip_Item = "T" And Tip_Presentacion = "C" And Flg_Pre_Tenido = "N" Then
        Cadena = "costos_tx_almacen_tela_cruda_tejeduria_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        If OptDetallado Then
            Cadena1 = "costos_tx_almacen_tela_cruda_tejeduria_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
            oo.Workbooks.Open vRuta & "\RptConsolidadoMensualMovTelCru.XLT"
        Else
            Cadena1 = "costos_tx_almacen_tela_cruda_tejeduria_consolidado_mensual_resumido '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
            oo.Workbooks.Open vRuta & "\RptConsolidadoMensualMovTelCru_Resumido.XLT"
        End If
        
    ElseIf Tip_Item = "T" And Tip_Presentacion = "C" And Flg_Pre_Tenido = "S" Then
        Cadena = "costos_ti_almacen_tela_cruda_consolidado_mensual_tintoreria '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion) & ",'S'"
        Cadena1 = "costos_ti_almacen_tela_cruda_consolidado_mensual_tintoreria '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensualMovTelCruFam.XLT"
    ElseIf Tip_Item = "T" And Tip_Presentacion = "T" Then
        Cadena = "costos_ti_almacen_tela_Tenida_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        Cadena1 = "costos_ti_almacen_tela_Tenida_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensualMovTelTen.XLT"
    ElseIf Tip_Item = "H" And Tip_Presentacion = "C" And Flg_Pre_Tenido = "S" Then
        Cadena = "exec costos_th_almacen_tela_cruda_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion) & ",'X'"
        Cadena1 = "exec costos_th_almacen_tela_cruda_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptConsolidadoMensualMovHilTen.XLT"
    ElseIf Tip_Item = "H" And Tip_Presentacion = "T" And Flg_Hilados_Propios = "S" And Flg_Almacen_Produccion_Tint_Hilos = "N" Then
        Cadena = "exec costos_th_almacen_hilado_Tenido_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion) & ",'X'"
        Cadena1 = "exec costos_th_almacen_hilado_Tenido_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptConsolidadoMensualMovHilTenido.XLT"
   ElseIf Tip_Item = "H" Then
        Cadena = "exec costos_tx_almacen_Hilados_tejeduria_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        Cadena1 = "exec costos_tx_almacen_Hilados_tejeduria_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptConsolidadoMensualMovHilCru.XLT"
    Else
        MsgBox "Consolidado no disponible para Almacén selecionado", vbInformation
        Exit Sub
    End If
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Cadena, Cadena1, cboAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00"), cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Private Sub Opt_Resumen_Click()
FraOpcion.Visible = False
Fra_mov.Visible = True
TxtCod_TipMov.SetFocus
End Sub

Private Sub OptDetallado_Click()
FraOpcion.Visible = True
Fra_mov.Visible = False
End Sub

Private Sub Option1_Click()

End Sub

Private Sub optFamilia_Click()
FraOpcion.Visible = True
Fra_mov.Visible = False

End Sub

Private Sub OptResumido_Click()
FraOpcion.Visible = False
Fra_mov.Visible = False
End Sub


Sub Reporte_Resumido()
On Error GoTo ErrorImpresion
Dim oo As Object
    
    Set oo = CreateObject("excel.application")
    STRSQL = "costos_muestra_resumen_por_tipo_de_movimiento_73 '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    oo.Workbooks.Open vRuta & "\RptConsolidadResumen.XLT"
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", cboAlmacen.Text, Year(DTAnoMes) & "/" & Format(Month(DTAnoMes), "00"), STRSQL, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Private Sub TxtCod_TipMov_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BuscaTipoMov(1)
    FunctButt1.SetFocus
End If

End Sub
Public Sub BuscaTipoMov(Opcion As Integer)
Dim rstAux As ADODB.Recordset
On Error GoTo Fin
Dim iCol As Long
    
    STRSQL = "SELECT Cod_TipMov as Codigo, Des_TipMov as Descripcion FROM TX_TiposMov WHERE Cod_TipMov in (select Cod_TipMov from TX_tipmovialm where Cod_Almacen='" & Left(cboAlmacen, 2) & "') AND "
    
    Select Case Opcion
    Case 1: STRSQL = STRSQL & "cod_tipmov like '%" & Trim(TxtCod_TipMov.Text) & "%' order by Des_tipmov"
    Case 2: STRSQL = STRSQL & "des_tipmov like '%" & Trim(TxtDes_TipMov.Text) & "%' order by des_tipmov"
    End Select
    
    With frmBusqGeneral
        Set .oparent = Me
        .sQuery = STRSQL
        .Cargar_Datos
        .Caption = "Seleccionar Tipo Movimiento"
        CODIGO = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Codigo").Width = 700
        .DGridLista.Columns("Descripcion").Width = 5000
        
        If rstAux.RecordCount = 1 Then
            CODIGO = rstAux!CODIGO
            DESCRIPCION = rstAux!DESCRIPCION
        Else
            If rstAux.RecordCount > 1 Then
                .Show vbModal
            End If
        End If
        
        If CODIGO <> "" And rstAux.RecordCount > 0 Then
            TxtCod_TipMov = CODIGO
            TxtDes_TipMov = DESCRIPCION
            
        End If
    End With
    CODIGO = "": DESCRIPCION = ""
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Busca Tipo Movimiento (" & Opcion & ")"
End Sub


Private Sub TxtDes_TipMov_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BuscaTipoMov(2)
End If
End Sub

Sub Reporte_OTRO()
On Error GoTo ErrorImpresion
Dim oo As Object
    
    Set oo = CreateObject("excel.application")
    STRSQL = "costos_muestra_detalle_movimientos_almacen_crudo_tinto '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & TxtCod_TipMov & "'"
    oo.Workbooks.Open vRuta & "\Rpt_Consolidados_Detallado.XLT"
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", cboAlmacen.Text, Year(DTAnoMes) & "/" & Format(Month(DTAnoMes), "00"), STRSQL, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

