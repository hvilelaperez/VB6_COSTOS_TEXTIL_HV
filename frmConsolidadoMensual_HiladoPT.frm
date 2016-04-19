VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmConsolidadoMensual_HiladoPT 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consolidado Mensual Hilados APT"
   ClientHeight    =   1620
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10575
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1620
   ScaleWidth      =   10575
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   1215
      Left            =   2400
      TabIndex        =   11
      Top             =   240
      Visible         =   0   'False
      Width           =   5535
      Begin VB.TextBox TxtCod_Motivo 
         Height          =   315
         Left            =   1200
         TabIndex        =   13
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox TxtDes_Motivo 
         Height          =   315
         Left            =   1800
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   240
         Width           =   3495
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   420
         Left            =   1440
         TabIndex        =   15
         Top             =   720
         Width           =   2220
         _ExtentX        =   3916
         _ExtentY        =   741
         Custom          =   $"frmConsolidadoMensual_HiladoPT.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1080
         ControlHeigth   =   400
         ControlSeparator=   10
      End
      Begin VB.Label Label6 
         Caption         =   "Proceso Hilado :"
         Height          =   375
         Left            =   120
         TabIndex        =   14
         Top             =   240
         Width           =   1095
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   420
      Left            =   6000
      TabIndex        =   10
      Top             =   840
      Width           =   4395
      _ExtentX        =   7752
      _ExtentY        =   741
      Custom          =   $"frmConsolidadoMensual_HiladoPT.frx":0090
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1080
      ControlHeigth   =   400
      ControlSeparator=   10
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   885
      Left            =   0
      TabIndex        =   2
      Top             =   720
      Width           =   10515
      Begin VB.OptionButton optOPCION 
         Caption         =   "Kardex Sunat Resumido"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   6
         Left            =   2220
         TabIndex        =   18
         Top             =   600
         Width           =   2655
      End
      Begin VB.OptionButton optOPCION 
         Caption         =   "Kardex Sunat"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   5
         Left            =   120
         TabIndex        =   17
         Top             =   600
         Width           =   1695
      End
      Begin VB.OptionButton optOPCION 
         Caption         =   "Saldo Final"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   4
         Left            =   4440
         TabIndex        =   16
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton optOPCION 
         Caption         =   "Kilos"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   270
         Value           =   -1  'True
         Width           =   795
      End
      Begin VB.OptionButton optOPCION 
         Caption         =   "Bolsas"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   1
         Left            =   1080
         TabIndex        =   5
         Top             =   270
         Width           =   1005
      End
      Begin VB.OptionButton optOPCION 
         Caption         =   "Dolares"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   2
         Left            =   2220
         TabIndex        =   4
         Top             =   240
         Width           =   1065
      End
      Begin VB.OptionButton optOPCION 
         Caption         =   "Soles"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   3
         Left            =   3480
         TabIndex        =   3
         Top             =   270
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   765
      Left            =   30
      TabIndex        =   7
      Top             =   -60
      Width           =   10485
      Begin MSDataListLib.DataCombo dcAlmacen 
         Height          =   315
         Left            =   900
         TabIndex        =   0
         Top             =   270
         Width           =   3945
         _ExtentX        =   6959
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         Text            =   ""
      End
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   5820
         TabIndex        =   1
         Top             =   270
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   60293123
         CurrentDate     =   37987
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   150
         TabIndex        =   9
         Top             =   315
         Width           =   720
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   5040
         TabIndex        =   8
         Top             =   330
         Width           =   735
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   30
      Top             =   1320
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmConsolidadoMensual_HiladoPT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public CODIGO As String, DESCRIPCION As String, TipoAdd As String
Private strSQL As String
Private iOpcion As Integer

Private Sub Form_Load()
    Call CargaAlmacen
    DTAnoMes.Value = Date
    iOpcion = 0
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(ActionName)
        Case "IMPRIMIR": Call Imprimir_PRODUCCION
        Case "SALIR": Frame3.Visible = False
    End Select
End Sub

Private Sub optOPCION_Click(Index As Integer)
    If optOPCION(Index).Value = True Then iOpcion = Index
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(ActionName)
        Case "IMPRIMIR":
            If optOPCION(4) Then
                Reporte_Saldo_Final
            ElseIf optOPCION(5) Then
                Reporte_Sunat_detallado
            ElseIf optOPCION(6) Then
                Reporte_Sunat_resumido
            Else
                Call IMPRIMIR
            End If
        Case "COMPRAS": Call Imprimir_COMPRAS
        Case "PRODUCCION"
                Frame3.Visible = True
                TxtCod_Motivo.Text = ""
                TxtDes_Motivo.Text = ""
                TxtCod_Motivo.SetFocus
        Case "SALIR": Unload Me
    End Select
End Sub


Private Sub Reporte_Sunat_detallado()
  On Error GoTo SALTO_ERROR
Dim strSQL As String
Dim oRs As ADODB.Recordset

strSQL = "ct_kardex_mensual_textil_hilo_crudo '" & dcAlmacen.BoundText & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','N'"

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
            oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Hilo_Crudo_SUNAT_Familia_detallado.XLTM"
            oo.Visible = True
            oo.displayalerts = False
            
            oo.Run "reporte", sRutaLogo, oRs, dcAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00")
            
            
            Set oo = Nothing
    
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption

End Sub

Private Sub Reporte_Sunat_resumido()
  On Error GoTo SALTO_ERROR
Dim strSQL As String
Dim oRs As ADODB.Recordset
Dim oRs1 As ADODB.Recordset

strSQL = "ct_kardex_mensual_textil_hilo_crudo '" & dcAlmacen.BoundText & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','1'"

Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
            If oRs.RecordCount = 0 Then
                MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
                Exit Sub
            End If
            
            
strSQL = "ct_kardex_mensual_textil_hilo_crudo '" & dcAlmacen.BoundText & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','2'"
Set oRs1 = CargarRecordSetDesconectado(strSQL, cCONNECT)
            
            Dim oo As Object
            Dim sRutaLogo As String, sTitulo As String
            
            Set oo = CreateObject("excel.application")
            strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
            sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
            oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Hilo_crudo_SUNAT_Familia_resumido.XLTM"
            oo.Visible = True
            oo.displayalerts = False
                                
            oo.Run "reporte", sRutaLogo, oRs, oRs1, dcAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00")
            Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption

End Sub



Private Sub Reporte_Saldo_Final()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    Dim sMes As String
    
     sMes = Right("000" & CStr(Month(DTAnoMes.Value)), 2)
    
    strSQL = "costos_Hi_almacen_Hilados_consolidado_mensual_solo_stocks '" & dcAlmacen.BoundText & "','" & CStr(Year(DTAnoMes.Value)) & "', '" & sMes & "'"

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
    oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_HiladoAPT_saldo_final.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    
    oo.Run "reporte", oRs, dcAlmacen.Text, Year(DTAnoMes), Month(DTAnoMes), cCONNECT, "Saldo Final"
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub CargaAlmacen()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    
    strSQL = "SELECT COD_ALMACEN, NOM_ALMACEN FROM HI_ALMACEN WHERE TIP_ITEM = 'H'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    With dcAlmacen
        Set .RowSource = oRs
        .BoundColumn = "COD_ALMACEN"
        .ListField = "NOM_ALMACEN"
    End With
    Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cargar Almacenes"
End Sub


Private Sub Imprimir_COMPRAS()
    On Error GoTo SALTO_ERROR
    Dim sMes As String * 2
    Dim sFILE_XLS As String, sOpcion As String, scampo As String
    
    sMes = Right("000" & CStr(Month(DTAnoMes.Value)), 2)
    strSQL = Empty
    
    strSQL = "EXEC costos_Hi_almacen_Hilados_consolidado_mensual '" & dcAlmacen.BoundText & "', '" & CStr(Year(DTAnoMes.Value)) & "', '" & sMes & "', '" & CStr(iOpcion + 1) & "', 'S','N', '" & Trim(TxtCod_Motivo.Text) & "'"
 
    sFILE_XLS = vRuta & "\rptConsolidadoMensualHiladolAPT.XLT"
    Select Case iOpcion + 1
        Case 1: sOpcion = "KILOS"
        Case 2: sOpcion = "BOLSAS"
        Case 3: sOpcion = "DOLARES"
        Case 4: sOpcion = "SOLES"
    End Select
    
    scampo = "DETALLE DE COMPRAS"
    
    Dim oRs As New Recordset
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If

    Dim oRsTITULOS As New Recordset
    Dim oo As Object
    Dim sRutaLogo As String, sAlmacen As String, speriodo As String
    
    strSQL = "EXEC COSTOS_HI_ALMACEN_HILADOS_MENSUAL_TIPOS_MOV '" & dcAlmacen.BoundText & "', '" & CStr(Year(DTAnoMes.Value)) & "', '" & sMes & "'"
    Set oRsTITULOS = CargarRecordSetDesconectado(strSQL, cCONNECT)
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    sAlmacen = UCase(dcAlmacen.Text) & " ( " & dcAlmacen.BoundText & " )"
    speriodo = Format(DTAnoMes.Value, "MMMM YYYY")
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open sFILE_XLS
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRsTITULOS, oRs, sAlmacen, speriodo, sOpcion, scampo
    Set oo = Nothing
    
    
    Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub Imprimir_PRODUCCION()
    On Error GoTo SALTO_ERROR
    Dim sMes As String * 2
    Dim sFILE_XLS As String, sOpcion As String, scampo As String
    
    sMes = Right("000" & CStr(Month(DTAnoMes.Value)), 2)
    strSQL = Empty
    
    strSQL = "EXEC costos_Hi_almacen_Hilados_consolidado_mensual '" & dcAlmacen.BoundText & "', '" & CStr(Year(DTAnoMes.Value)) & "', '" & sMes & "', '" & CStr(iOpcion + 1) & "', 'N','S', '" & Trim(TxtCod_Motivo.Text) & "'"
 
    sFILE_XLS = vRuta & "\rptConsolidadoMensualHiladolAPT.XLT"
    Select Case iOpcion + 1
        Case 1: sOpcion = "KILOS"
        Case 2: sOpcion = "BOLSAS"
        Case 3: sOpcion = "DOLARES"
        Case 4: sOpcion = "SOLES"
    End Select
    
    scampo = "DETALLE DE PRODUCCION .- PROCESO DE HILADO: " & Trim(TxtCod_Motivo.Text) & "-" & Trim(TxtDes_Motivo.Text)
    
    Dim oRs As New Recordset
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If

    Dim oRsTITULOS As New Recordset
    Dim oo As Object
    Dim sRutaLogo As String, sAlmacen As String, speriodo As String
    
    strSQL = "EXEC COSTOS_HI_ALMACEN_HILADOS_MENSUAL_TIPOS_MOV '" & dcAlmacen.BoundText & "', '" & CStr(Year(DTAnoMes.Value)) & "', '" & sMes & "'"
    Set oRsTITULOS = CargarRecordSetDesconectado(strSQL, cCONNECT)
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    sAlmacen = UCase(dcAlmacen.Text) & " ( " & dcAlmacen.BoundText & " )"
    speriodo = Format(DTAnoMes.Value, "MMMM YYYY")
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open sFILE_XLS
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRsTITULOS, oRs, sAlmacen, speriodo, sOpcion, scampo
    Set oo = Nothing
    
    
    Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub IMPRIMIR()
    On Error GoTo SALTO_ERROR
    Dim sMes As String * 2
    Dim sFILE_XLS As String, sOpcion As String, scampo As String
    
    sMes = Right("000" & CStr(Month(DTAnoMes.Value)), 2)
    strSQL = Empty
    
    'strSQL = "EXEC costos_Hi_almacen_Hilados_consolidado_mensual '" & dcAlmacen.BoundText & "', '" & CStr(Year(DTAnoMes.Value)) & "', '" & sMes & "', '" & CStr(iOPCION + 1) & "'"
    
    strSQL = "EXEC costos_Hi_almacen_Hilados_consolidado_mensual '" & dcAlmacen.BoundText & "', '" & CStr(Year(DTAnoMes.Value)) & "', '" & sMes & "', '" & CStr(iOpcion + 1) & "', 'N','N', '" & Trim(TxtCod_Motivo.Text) & "'"
    sFILE_XLS = vRuta & "\rptConsolidadoMensualHiladolAPT.XLT"
    Select Case iOpcion + 1
        Case 1: sOpcion = "KILOS"
        Case 2: sOpcion = "BOLSAS"
        Case 3: sOpcion = "DOLARES"
        Case 4: sOpcion = "SOLES"
    End Select
    
    scampo = ""
    
    Dim oRs As New Recordset
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If

    Dim oRsTITULOS As New Recordset
    Dim oo As Object
    Dim sRutaLogo As String, sAlmacen As String, speriodo As String
    
    strSQL = "EXEC COSTOS_HI_ALMACEN_HILADOS_MENSUAL_TIPOS_MOV '" & dcAlmacen.BoundText & "', '" & CStr(Year(DTAnoMes.Value)) & "', '" & sMes & "'"
    Set oRsTITULOS = CargarRecordSetDesconectado(strSQL, cCONNECT)
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    sAlmacen = UCase(dcAlmacen.Text) & " ( " & dcAlmacen.BoundText & " )"
    speriodo = Format(DTAnoMes.Value, "MMMM YYYY")
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open sFILE_XLS
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRsTITULOS, oRs, sAlmacen, speriodo, sOpcion, scampo
    Set oo = Nothing
    
    
    Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub TxtCod_Motivo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCAMOTTRA(1)
    
End If
End Sub

Private Sub BUSCAMOTTRA(Opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset
    strSQL = "SELECT Cod_Proceso_Hilado as Codigo, Descripcion  FROM hi_proceso_hilado WHERE "
    
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Proceso_Hilado like '%" & Trim(TxtCod_Motivo) & "%'"
    Case 2: strSQL = strSQL & "Descripcion like '%" & Trim(Me.TxtDes_Motivo) & "%'"
    End Select
    
    With frmBusqGeneral
        Set .oparent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        .DGridLista.Columns("Codigo").Width = 1000
        .DGridLista.Columns("Descripcion").Width = 5000
        
        CODIGO = ".."
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount = 1 Then
            CODIGO = rstAux!CODIGO
            DESCRIPCION = rstAux!DESCRIPCION
        ElseIf rstAux.RecordCount > 1 Then
            .Show vbModal
        End If
        
        If CODIGO <> "" Then
            TxtCod_Motivo = Trim(rstAux!CODIGO)
            TxtDes_Motivo = Trim(rstAux!DESCRIPCION)
        End If
        FunctButt1.SetFocus
    End With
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
    "Búsqueda de Proceso Hilado"
End Sub


