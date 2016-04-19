VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmConsolidadosMensualMovConfecciones 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consolidados Mensuales Almacenes Items / Q y C"
   ClientHeight    =   3705
   ClientLeft      =   2370
   ClientTop       =   3660
   ClientWidth     =   7890
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   3705
   ScaleWidth      =   7890
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frOpt 
      Height          =   1725
      Left            =   1920
      TabIndex        =   10
      Top             =   3720
      Visible         =   0   'False
      Width           =   4875
      Begin VB.TextBox TxtCod_FamItem 
         Height          =   300
         Left            =   1560
         MaxLength       =   2
         TabIndex        =   17
         Top             =   1170
         Width           =   375
      End
      Begin VB.TextBox TxtDes_FamItem 
         Height          =   300
         Left            =   1920
         TabIndex        =   16
         Top             =   1170
         Width           =   2535
      End
      Begin VB.OptionButton optDetallado 
         Caption         =   "Detallado"
         Height          =   255
         Left            =   600
         TabIndex        =   12
         Top             =   840
         Width           =   975
      End
      Begin VB.OptionButton opResumido 
         Caption         =   "Resumido"
         Height          =   255
         Left            =   600
         TabIndex        =   11
         Top             =   360
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fam. Item:"
         Height          =   195
         Index           =   1
         Left            =   720
         TabIndex        =   18
         Top             =   1275
         Width           =   735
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
      Height          =   1800
      Left            =   0
      TabIndex        =   6
      Top             =   1200
      Width           =   7815
      Begin VB.OptionButton OptSaldo_Final_Detallado 
         Caption         =   "Saldo Final Detallado"
         Height          =   255
         Left            =   2280
         TabIndex        =   23
         Top             =   1410
         Width           =   1845
      End
      Begin VB.OptionButton OptKardex_Sunat_Resumido 
         Caption         =   "Kardex Sunat Resumido"
         Height          =   255
         Left            =   5640
         TabIndex        =   22
         Top             =   1440
         Width           =   2175
      End
      Begin VB.OptionButton OptKardex_por_Familia 
         Caption         =   "Kardex Sunat por Familia"
         Height          =   255
         Left            =   5640
         TabIndex        =   21
         Top             =   1110
         Width           =   2175
      End
      Begin VB.OptionButton OptKardex_Sunat 
         Caption         =   "Kardex Sunat"
         Height          =   255
         Left            =   4200
         TabIndex        =   20
         Top             =   1110
         Width           =   1335
      End
      Begin VB.OptionButton OptSaldo_Final 
         Caption         =   "Saldo Final Resumido"
         Height          =   255
         Left            =   2280
         TabIndex        =   19
         Top             =   1080
         Width           =   1935
      End
      Begin VB.Frame fraDetFam 
         Height          =   765
         Left            =   2520
         TabIndex        =   13
         Top             =   165
         Width           =   3225
         Begin VB.OptionButton optFam 
            Caption         =   "Resumen Por Familia"
            Height          =   255
            Left            =   795
            TabIndex        =   15
            Top             =   435
            Width           =   1890
         End
         Begin VB.OptionButton optDet 
            Caption         =   "Detallado"
            Height          =   255
            Left            =   795
            TabIndex        =   14
            Top             =   120
            Value           =   -1  'True
            Width           =   1455
         End
      End
      Begin VB.OptionButton OptDolares 
         Caption         =   "Dolares"
         Height          =   255
         Left            =   1140
         TabIndex        =   9
         Top             =   1410
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.OptionButton OptSoles 
         Caption         =   "Soles"
         Height          =   255
         Left            =   1500
         TabIndex        =   8
         Top             =   1110
         Width           =   735
      End
      Begin VB.OptionButton OptKilos 
         Caption         =   "Kilos/Unidades"
         Height          =   255
         Left            =   30
         TabIndex        =   7
         Top             =   1095
         Value           =   -1  'True
         Width           =   1395
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2640
      TabIndex        =   5
      Top             =   3120
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmConsolidadosMensualMovConfecciones2.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7815
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   2520
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   4095
      End
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   2520
         TabIndex        =   3
         Top             =   720
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   19070979
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   1320
         TabIndex        =   4
         Top             =   840
         Width           =   750
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         Height          =   195
         Index           =   2
         Left            =   1320
         TabIndex        =   2
         Top             =   315
         Width           =   660
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   2040
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmConsolidadosMensualMovConfecciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Public CODIGO As String
Public DESCRIPCION As String

Dim Tip_Item, Tip_Presentacion, Flg_Pre_Tenido As String
Dim sOpcion As Integer

Private Sub cboAlmacen_Click()
Tip_Item = DevuelveCampo("select tip_item from LG_ALMACEN where cod_almacen ='" & Mid(cboAlmacen.Text, 1, 2) & "'", cCONNECT)
Tip_Presentacion = DevuelveCampo("select Tip_Presentacion from LG_ALMACEN where cod_almacen ='" & Mid(cboAlmacen.Text, 1, 2) & "'", cCONNECT)
End Sub

Private Sub Form_Load()
DTAnoMes.Value = Date
FillAlmacen
End Sub

Private Sub FillAlmacen()
Dim rstAux As ADODB.Recordset
    
    strSQL = "COSTOS_MUESTRA_LG_ALMACENES '" & vusu & "'"
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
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
    If OptSaldo_Final Then
        Reporte_Saldo_Final
    ElseIf OptSaldo_Final_Detallado Then
        Reporte_Saldo_Final_DETALLADO
    ElseIf OptKardex_Sunat Then
        Reporte_Kardex_Sunat
    ElseIf OptKardex_por_Familia Then
        Reporte_Kardex_Sunat_Familia
    ElseIf OptKardex_Sunat_Resumido Then
        Reporte_Kardex_Sunat_Resumido
    Else
        If Tip_Item = "I" And Not frOpt.Visible Then
          frOpt.Visible = True
        Else
          Call Reporte
        End If
    End If
  
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub Reporte_Kardex_Sunat_Resumido()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim oRs1 As New Recordset
    Dim strSQL As String
    Dim strSQL1 As String
    Dim NOM_PLANTILLA As String
        
    '''''**************************************************************************
    '''''ALMACEN  06
    If Tip_Item = "T" And Tip_Presentacion = "C" Then
        strSQL = "ct_kardex_mensual_telas_crudas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','s','N','S','1'"
        strSQL1 = "ct_kardex_mensual_telas_crudas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','s','N','S','2'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_Tela_Cruda_SUNAT_Familia_resumido.XLTM"
    ''''ALMACEN  07
    ElseIf Tip_Item = "T" And Tip_Presentacion = "T" Then
        strSQL = "ct_kardex_mensual_telas_acabadas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','s','N','S','1'"
        strSQL1 = "ct_kardex_mensual_telas_acabadas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','s','N','S','2'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_Tela_Acabada_SUNAT_Familia_resumido.XLTM"
    ''''ALMACEN  01 , 50,51,60,17
    ElseIf Tip_Item = "I" Then
        strSQL = "ct_kardex_mensual_items_avios '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','1'"
        strSQL1 = "ct_kardex_mensual_items_avios '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','2'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_Avios_SUNAT_Familia_resumido.XLTM"
    ''''ALAMCEN  04
    ElseIf Tip_Item = "H" And Tip_Presentacion = "C" Then
        strSQL = "ct_kardex_mensual_hilos_crudos '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','s','N','S','1'"
        strSQL1 = "ct_kardex_mensual_hilos_crudos '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','s','N','S','2'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_hILO_CRUDO_SUNAT_Familia_resumido_INKA.XLTM"
    ''''ALMACEN   05
    ElseIf Tip_Item = "H" And Tip_Presentacion = "T" Then
        'NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_saldo_final_05.XLT"
        strSQL = "ct_kardex_mensual_hilos_tenidos '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','s','N','S','1'"
        strSQL1 = "ct_kardex_mensual_hilos_tenidos '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','s','N','S','2'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_hILO_CRUDO_SUNAT_Familia_resumido_INKA.XLTM"
    Else
        MsgBox "Consolidado no disponible para Almacén selecionado", vbInformation
        Exit Sub
    End If
    '''*******************************''''**********


            Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
            If oRs.RecordCount = 0 Then
                MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
                Exit Sub
            End If
            
            

            Set oRs1 = CargarRecordSetDesconectado(strSQL1, cCONNECT)
            
            Dim oo As Object
            Dim sRutaLogo As String, sTitulo As String
            
            Set oo = CreateObject("excel.application")
            strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
            sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
            oo.Workbooks.Open vRuta & "" & NOM_PLANTILLA & ""
            oo.Visible = True
            oo.displayalerts = False
                                
            oo.Run "reporte", sRutaLogo, oRs, oRs1, cboAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00")
            Set oo = Nothing
    Exit Sub
                        
SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



Private Sub Reporte_Kardex_Sunat_Familia()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    Dim NOM_PLANTILLA As String
    
      
    '''''**************************************************************************
    '''''ALMACEN  06
''''''''''''''    If Tip_Item = "T" And Tip_Presentacion = "C" Then
''''''''''''''        strSQL = "exec ct_kardex_mensual_telas_crudas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','S','N'"
''''''''''''''        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_SUNAT_06.XLT"
    ''''ALMACEN  07
''''''''''''''''    ElseIf Tip_Item = "T" And Tip_Presentacion = "T" Then
''''''''''''''''        strSQL = "exec ct_kardex_mensual_telas_acabadas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','S','N'"
''''''''''''''''        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_SUNAT_07.XLT"
    If Tip_Item = "I" Then
        strSQL = "ct_kardex_mensual_items_avios_familia '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','S','N'"
        ''''''NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_SUNAT_Familia.XLT"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_SUNAT_Familia.XLTM"
        
          
    ''''ALAMCEN  04
''''''''''''''''    ElseIf Tip_Item = "H" And Tip_Presentacion = "C" Then
''''''''''''''''        strSQL = "ct_kardex_mensual_hilos_crudos '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','S','N'"
''''''''''''''''        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_SUNAT_04.XLT"
    ''''ALMACEN   05
''''''''''''''''    ElseIf Tip_Item = "H" And Tip_Presentacion = "T" Then
        'NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_saldo_final_05.XLT"
    Else
        MsgBox "Consolidado no disponible para Almacén selecionado", vbInformation
        Exit Sub
    End If
    '''*******************************''''**********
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
            oo.Workbooks.Open vRuta & "" & NOM_PLANTILLA & ""
            oo.Visible = True
            oo.displayalerts = False
            
            oo.Run "reporte", sRutaLogo, oRs, cboAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00")
            
            
            Set oo = Nothing
    
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub




Private Sub Reporte_Kardex_Sunat()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    Dim NOM_PLANTILLA As String
    
      
    '''''**************************************************************************
    '''''ALMACEN  06
    If Tip_Item = "T" And Tip_Presentacion = "C" Then
        strSQL = "exec ct_kardex_mensual_telas_crudas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','S','N'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_SUNAT_06.XLT"
    ''''ALMACEN  07
    ElseIf Tip_Item = "T" And Tip_Presentacion = "T" Then
        strSQL = "exec ct_kardex_mensual_telas_acabadas '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','S','N'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_SUNAT_07.XLT"
        '''''''NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_Tela_Acabada_SUNAT_Familia_Detallado.xltm"
    ElseIf Tip_Item = "I" Then
        strSQL = "ct_kardex_mensual_items_avios '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','S','N'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_SUNAT.XLTM"
        
          
    ''''ALAMCEN  04
    ElseIf Tip_Item = "H" And Tip_Presentacion = "C" Then
        strSQL = "ct_kardex_mensual_hilos_crudos '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','S','N'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_SUNAT_04.XLT"
    ''''ALMACEN   05
    ElseIf Tip_Item = "H" And Tip_Presentacion = "T" Then
        strSQL = "ct_kardex_mensual_hilos_tenidos '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','S','N'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_SUNAT_05.XLT"
    Else
        MsgBox "Consolidado no disponible para Almacén selecionado", vbInformation
        Exit Sub
    End If
    '''*******************************''''**********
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
            oo.Workbooks.Open vRuta & "" & NOM_PLANTILLA & ""
            oo.Visible = True
            oo.displayalerts = False
            
            oo.Run "reporte", sRutaLogo, oRs, cboAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00")
            
            
            Set oo = Nothing
    
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub Reporte_Saldo_Final()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    Dim NOM_PLANTILLA As String
    
    
    '''''**************************************************************************
    '''''ALMACEN  06
    If Tip_Item = "T" And Tip_Presentacion = "C" Then
        strSQL = "exec costos_lg_almacen_tela_cruda_consolidado_mensual_solo_stocks '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_saldo_final_06.XLT"
    ''''ALMACEN  07
    ElseIf Tip_Item = "T" And Tip_Presentacion = "T" Then
        strSQL = "exec costos_lg_almacen_tela_acabada_consolidado_mensual_SOLO_STOCKS '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_saldo_final_07.XLT"
    ElseIf Tip_Item = "I" Then
        strSQL = "costos_lg_almacen_items_consolidado_mensual_familias_solo_stocks '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_saldo_final.XLT"
    ''''ALAMCEN  04
    ElseIf Tip_Item = "H" And Tip_Presentacion = "C" Then
        strSQL = "costos_lg_almacen_hilo_crudo_consolidado_mensual_solo_stocks '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_saldo_final_04.XLT"
    ''''ALMACEN   05
    ElseIf Tip_Item = "H" And Tip_Presentacion = "T" Then
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_saldo_final_05.XLT"
    Else
        MsgBox "Consolidado no disponible para Almacén selecionado", vbInformation
        Exit Sub
    End If
    '''*******************************''''***********
    
    
    
'''''''''''    If Tip_Item = "I" And Tip_Presentacion = "T" Then
'''''''''''            strSQL = "costos_lg_almacen_items_consolidado_mensual_familias_solo_stocks '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
'''''''''''    End If
    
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
            oo.Workbooks.Open vRuta & "" & NOM_PLANTILLA & ""
            oo.Visible = True
            oo.displayalerts = False
            
            oo.Run "reporte", oRs, cboAlmacen.Text, Year(DTAnoMes), Month(DTAnoMes), "Saldo Final"
            
            Set oo = Nothing
    
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvOpcion As String
Dim Cadena, Cadena1 As String
    If OptKilos Then
        sOpcion = 0
        lvOpcion = " EN KILOS"
        If Tip_Item = "I" Then lvOpcion = " EN UNIDADES"
    ElseIf OptSoles Then
        sOpcion = 1
        lvOpcion = " EN SOLES"
    Else
        sOpcion = 2
        lvOpcion = " EN DOLARES"
    End If
    
    Set oo = CreateObject("excel.application")
    
    If Tip_Item = "T" And Tip_Presentacion = "C" Then
        Cadena = "costos_lg_almacen_tela_cruda_confecciones_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        Cadena1 = "costos_lg_almacen_tela_cruda_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptConsolidadoMensualAlmConf.XLT"
    ElseIf Tip_Item = "T" And Tip_Presentacion = "T" Then
        If optDet.Value Then
            Cadena = "costos_lg_almacen_tela_acabada_confecciones_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
            Cadena1 = "costos_lg_almacen_tela_acabada_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
            oo.Workbooks.Open vRuta & "\RptConsolidadoMensualAlmConfCruda.XLT"
        Else
            Cadena = "costos_lg_almacen_tela_acabada_confecciones_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
            Cadena1 = "costos_lg_almacen_tela_acabada_consolidado_mensual_Resumen '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
            oo.Workbooks.Open vRuta & "\RptConsolidadoMensualAlmConfCruda_Resumen.XLT"
        End If
    ElseIf Tip_Item = "I" Then
        If Not optDetallado.Value Then
            Cadena = "costos_lg_almacen_items_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
            Cadena1 = "costos_lg_almacen_items_consolidado_mensual_familias '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion) & ",'" & IIf(opResumido, "N", "S") & "'"
            oo.Workbooks.Open vRuta & "\RptConsolidadoMensualItems.XLT"
            lvOpcion = lvOpcion & IIf(opResumido, " RESUMIDO", " DETALLADO")
        Else
            Cadena = "costos_lg_almacen_items_consolidado_mensual_Tipos_Mov_Items '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & TxtCod_FamItem.Text & "'"
            Cadena1 = "costos_lg_almacen_items_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion) & ",'" & IIf(opResumido, "N", "S") & "','" & TxtCod_FamItem.Text & "'"
            oo.Workbooks.Open vRuta & "\RptConsolidadoMensualItemsdet.XLT"
            lvOpcion = lvOpcion & IIf(opResumido, " RESUMIDO", " DETALLADO")
            
        End If
        'costos_lg_almacen_items_consolidado_mensual_familias '01','2007','04','0','n'
        'oo.Workbooks.Open vRuta & "\RptConsolidadoMensualItems.XLT"
        'lvOpcion = lvOpcion & IIf(opResumido, " RESUMIDO", " DETALLADO")
    ElseIf Tip_Item = "H" And Tip_Presentacion = "C" Then
        Cadena = "EXEC costos_lg_almacen_hilo_crudo_confecciones_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        Cadena1 = "EXEC costos_lg_almacen_hilo_crudo_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptConsolidadoMensualAlmHiloCrudo.XLT"
        lvOpcion = lvOpcion & IIf(opResumido, " RESUMIDO", " DETALLADO")
    ElseIf Tip_Item = "H" And Tip_Presentacion = "T" Then
        Cadena = "EXEC costos_lg_almacen_hilo_tenido_confecciones_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        Cadena1 = "EXEC costos_lg_almacen_hilo_tenido_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptConsolidadoMensualAlmHiloTenido.XLT"
        lvOpcion = lvOpcion & IIf(opResumido, " RESUMIDO", " DETALLADO")
    Else
        MsgBox "Consolidado no disponible para Almacén selecionado", vbInformation
        Exit Sub
    End If
    
    oo.Visible = True
    oo.displayalerts = False
    
    If Tip_Item = "I" Then
      oo.Run "reporte", Cadena, Cadena1, cboAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00"), cCONNECT, lvOpcion, opResumido
    Else
      oo.Run "reporte", Cadena, Cadena1, cboAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00"), cCONNECT, lvOpcion
    End If
    
    Set oo = Nothing
    'Unload Me
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Private Sub Option1_Click()

End Sub

Private Sub OptSaldo_Final_Click()

End Sub

Private Sub OptSaldo_Final_Detallado_Click()

End Sub

Private Sub TxtCod_FamItem_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BuscaFamilia("1")
End If
End Sub

Private Sub TxtDes_FamItem_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BuscaFamilia("2")
End If
End Sub

Private Sub BuscaFamilia(Opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset
    
    strSQL = "sm_muestra_lg_famite '" & Opcion & "','" & Trim(TxtCod_FamItem) & "','" & Trim(TxtDes_FamItem) & "'"

    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        .DGridLista.Columns("Codigo").Width = 1000
        .DGridLista.Columns("Descripcion").Width = 3000
        
        CODIGO = ".."
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
                
        If CODIGO <> "" And rstAux.RecordCount > 0 Then
            TxtCod_FamItem = Trim(rstAux!CODIGO)
            TxtDes_FamItem = Trim(rstAux!DESCRIPCION)
            FunctButt1.SetFocus
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    
Exit Sub
Resume
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda "
End Sub


'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
Private Sub Reporte_Saldo_Final_DETALLADO()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    Dim NOM_PLANTILLA As String
    
    
    '''''**************************************************************************
''    ''''ALMACEN  06
''    If Tip_Item = "T" And Tip_Presentacion = "C" Then
''        strSQL = "exec costos_lg_almacen_tela_cruda_consolidado_mensual_solo_stocks '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
''        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_saldo_final_06.XLT"
''    '''ALMACEN  07
''    ElseIf Tip_Item = "T" And Tip_Presentacion = "T" Then
''        strSQL = "exec costos_lg_almacen_tela_acabada_consolidado_mensual_SOLO_STOCKS '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
''        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_saldo_final_07.XLT"
''    ElseIf Tip_Item = "I" Then
''        strSQL = "costos_lg_almacen_items_consolidado_mensual_familias_solo_stocks '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
''        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_saldo_final.XLT"
''    '''ALAMCEN  04
''    ElseIf Tip_Item = "H" And Tip_Presentacion = "C" Then
''        strSQL = "costos_lg_almacen_hilo_crudo_consolidado_mensual_solo_stocks '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
''        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_saldo_final_04.XLT"
''    '''ALMACEN   05
''    ElseIf Tip_Item = "H" And Tip_Presentacion = "T" Then
''        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_saldo_final_05.XLT"
''    Else
''        MsgBox "Consolidado no disponible para Almacén selecionado", vbInformation
''        Exit Sub
''    End If
        
        
   If Tip_Item = "I" Then
        strSQL = "EXEC costos_lg_almacen_items_consolidado_mensual_familias_solo_stocks_DETALLADO '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        NOM_PLANTILLA = "\RptTI_ConsolidadoMensual_ItemQyC_saldo_final_DETALLADO.XLT"
   Else
        MsgBox "Consolidado no disponible para Almacén selecionado", vbInformation
        Exit Sub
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
            oo.Workbooks.Open vRuta & "" & NOM_PLANTILLA & ""
            oo.Visible = True
            oo.displayalerts = False
            
            oo.Run "reporte", oRs, cboAlmacen.Text, Year(DTAnoMes), Month(DTAnoMes), "Saldo Final"
            
            Set oo = Nothing
    
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''


