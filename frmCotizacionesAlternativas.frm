VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmCotizacionesAlternativas 
   Caption         =   "Cotizaciones Alternativas"
   ClientHeight    =   4095
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10335
   LinkTopic       =   "Form1"
   ScaleHeight     =   4095
   ScaleWidth      =   10335
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraRealCotizado 
      Caption         =   "Opciones de Impresión"
      Height          =   2010
      Left            =   3180
      TabIndex        =   8
      Top             =   1125
      Visible         =   0   'False
      Width           =   3975
      Begin VB.CheckBox chk1 
         Caption         =   "Sólo NP de la Versión Elegida."
         Height          =   255
         Left            =   700
         TabIndex        =   12
         Top             =   960
         Width           =   2775
      End
      Begin VB.OptionButton optAgrupadoTotal 
         Caption         =   "Agrupa Estilo Costo Total "
         Height          =   315
         Left            =   690
         TabIndex        =   10
         Top             =   330
         Value           =   -1  'True
         Width           =   3075
      End
      Begin VB.OptionButton optUnitario 
         Caption         =   "Costo Unitario por Prenda"
         Height          =   300
         Left            =   690
         TabIndex        =   9
         Top             =   675
         Visible         =   0   'False
         Width           =   2550
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   735
         TabIndex        =   11
         Top             =   1365
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmCotizacionesAlternativas.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.TextBox txtCod_Version 
      Height          =   285
      Left            =   5505
      TabIndex        =   7
      Top             =   165
      Width           =   705
   End
   Begin VB.TextBox txtCod_EstPro 
      Height          =   285
      Left            =   3390
      TabIndex        =   5
      Top             =   195
      Width           =   705
   End
   Begin VB.TextBox txtNum_Solicitud_cons 
      Height          =   285
      Left            =   1320
      TabIndex        =   3
      Top             =   195
      Width           =   705
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2475
      Left            =   60
      TabIndex        =   0
      Top             =   705
      Width           =   10050
      _ExtentX        =   17727
      _ExtentY        =   4366
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmCotizacionesAlternativas.frx":0090
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmCotizacionesAlternativas.frx":03E2
      Column(2)       =   "frmCotizacionesAlternativas.frx":04AA
      Column(3)       =   "frmCotizacionesAlternativas.frx":054E
      Column(4)       =   "frmCotizacionesAlternativas.frx":05F2
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmCotizacionesAlternativas.frx":06CE
      FormatStyle(2)  =   "frmCotizacionesAlternativas.frx":0806
      FormatStyle(3)  =   "frmCotizacionesAlternativas.frx":08B6
      FormatStyle(4)  =   "frmCotizacionesAlternativas.frx":096A
      FormatStyle(5)  =   "frmCotizacionesAlternativas.frx":0A42
      FormatStyle(6)  =   "frmCotizacionesAlternativas.frx":0AFA
      FormatStyle(7)  =   "frmCotizacionesAlternativas.frx":0BDA
      FormatStyle(8)  =   "frmCotizacionesAlternativas.frx":1092
      ImageCount      =   1
      ImagePicture(1) =   "frmCotizacionesAlternativas.frx":14DE
      PrinterProperties=   "frmCotizacionesAlternativas.frx":1830
   End
   Begin FunctionsButtons.FunctButt acbOkCancel 
      Height          =   480
      Left            =   2520
      TabIndex        =   1
      Top             =   3480
      Width           =   5370
      _ExtentX        =   9472
      _ExtentY        =   847
      Custom          =   $"frmCotizacionesAlternativas.frx":1A08
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   450
      ControlSeparator=   80
   End
   Begin VB.Label Label3 
      Caption         =   "Versión  Seleccionada"
      Height          =   390
      Left            =   4305
      TabIndex        =   6
      Top             =   105
      Width           =   1155
   End
   Begin VB.Label Label2 
      Caption         =   "Estilo Propio Seleccionado"
      Height          =   390
      Left            =   2190
      TabIndex        =   4
      Top             =   135
      Width           =   1155
   End
   Begin VB.Label Label1 
      Caption         =   "Cotización Seleccionada"
      Height          =   405
      Left            =   120
      TabIndex        =   2
      Top             =   135
      Width           =   1155
   End
End
Attribute VB_Name = "frmCotizacionesAlternativas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_Cliente As String
Public sCod_EstCli As String
Public vNum_cotizacion As Long
Public vCod_Estpro_Cotizacion As String
Public vCod_Version_Cotizacion As String
Public sCod_TemCli As String
Public bOk As Boolean
Public oParent As Object

Private Sub acbOkCancel_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            bOk = True
            If GridEX1.RowCount > 0 Then
                vNum_cotizacion = GridEX1.Value(GridEX1.Columns("Num_Solicitud_Costeo_Asignada").Index)
                vCod_Estpro_Cotizacion = GridEX1.Value(GridEX1.Columns("Cod_EstPro_Asignada").Index)
                vCod_Version_Cotizacion = GridEX1.Value(GridEX1.Columns("Cod_Version_Asignada").Index)
                GrabarDatos
            Else
                vNum_cotizacion = 0
                vCod_Estpro_Cotizacion = ""
                vCod_Version_Cotizacion = ""
                
                ReporteComparativoCostos
                Unload Me
            End If
            
            Unload Me
        Case "VERCUADRO"
            Reporte
        Case "REALVSCOTIZADO"
            Me.fraRealCotizado.Visible = True
        
        Case "TRAZABILIDAD"
            Call IMPRIMIR_TRAZABILIDAD
            
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Reporte()
'On Error GoTo hand
'Dim oo As Object
'Dim Ruta As String
'Dim RutaLogo As String
'Dim Usu As String
'Dim strSQL As String
'Dim rs As ADODB.Recordset
'
'Dim vNumCotizacion As Long
'Dim scod_fabrica  As String
'Dim scod_ordpro As String
'
'    vNumCotizacion = GridEX1.Value(GridEX1.Columns("Num_Solicitud_Costeo_Asignada").Index)
'    scod_fabrica = GridEX1.Value(GridEX1.Columns("COD_FABRICA").Index)
'    scod_ordpro = GridEX1.Value(GridEX1.Columns("COD_ORDPRO").Index)
'
'    strSQL = "SELECT Ruta_Logo FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA = '" & vemp & "'"
'    RutaLogo = DevuelveCampo(strSQL, cCONNECT)
'
'
'  '  Set rs = GetDataSet(cCONNECT, "Exec SM_GENERA_MATRIZ_COTIZACION " & vNumCotizacion & ",'" & scod_fabrica & "','" & scod_ordpro & "'")
'    Set rs = GetDataSet(cCONNECT, "Exec SM_GENERA_MATRIZ_COTIZACION_NUEVA " & vNumCotizacion & ",'" & scod_fabrica & "','" & scod_ordpro & "'")
'
'    Ruta = App.Path & "\cotizacion.xlt"
'    Set oo = CreateObject("excel.application")
'    oo.Workbooks.Open Ruta
'    oo.Visible = True
'    oo.DisplayAlerts = False
'
'    oo.Run "reporte", rs, RutaLogo, vNumCotizacion, cCONNECT
'    Set oo = Nothing
'Exit Sub
'hand:
'    ErrorHandler err, "GeneraReportes"
'    Set oo = Nothing

On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim rutaLogo As String
Dim Usu As String
Dim strSQL As String
Dim Rs As ADODB.Recordset

Dim vNumCotizacion As Long
Dim SCod_Fabrica  As String
Dim sCod_OrdPro As String
    
    strSQL = "SELECT Ruta_Logo FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA = '" & vemp & "'"
    rutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    Ruta = vRuta & "\Rpt_Cotizacion.xlt"
    'Ruta = "c:\archivos de programa\gestion de pedidos\cotizacion.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.displayalerts = False
    
    vNumCotizacion = GridEX1.Value(GridEX1.Columns("Num_Solicitud_Costeo_Asignada").Index)
    SCod_Fabrica = GridEX1.Value(GridEX1.Columns("COD_FABRICA").Index)
    sCod_OrdPro = GridEX1.Value(GridEX1.Columns("COD_ORDPRO").Index)
    Set Rs = GetDataSet(cCONNECT, "Exec SM_GENERA_MATRIZ_COTIZACION_NUEVA " & vNumCotizacion & ",'" & SCod_Fabrica & "','" & sCod_OrdPro & "'")
    
    oo.Run "reporte", Rs, rutaLogo, vNumCotizacion, cCONNECT, _
                      vemp, vusu, vper, App.Path, "", cCONNECT, cSEGURIDAD, CInt(GetSetting("Visuales", "Settings", "Language", "1"))
    Set oo = Nothing
    
Exit Sub
hand:
    ErrorHandler err, "GeneraReportes"
    Set oo = Nothing
End Sub

    


Public Function Buscar() As Boolean
On Error GoTo errores
Dim sSQL As String
Dim vBookmark As Variant

sSQL = "SM_MUESTRA_COTIZACIONES_SIMILARES_X_CLIETEMP '$' ,'$' ,'$'"
sSQL = VBsprintf(sSQL, sCod_Cliente, sCod_TemCli, sCod_EstCli)

vBookmark = GridEX1.Row
GridEX1.ClearFields

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.Row = vBookmark

If GridEX1.RowCount > 0 Then
    If GridEX1.Value(GridEX1.Columns("Num_Solicitud_Cons_Print").Index) <> 0 Then
        GridEX1.Find (GridEX1.Columns("LLAVE").Index), jgexEqual, GridEX1.Value(GridEX1.Columns("Num_Solicitud_Cons_Print").Index) & GridEX1.Value(GridEX1.Columns("COD_ESTPRO_ASIGNADA").Index) & GridEX1.Value(GridEX1.Columns("COD_VERSION_PRINT").Index)
        txtNum_Solicitud_cons = GridEX1.Value(GridEX1.Columns("Num_Solicitud_Cons_Print").Index)
        txtCod_EstPro = GridEX1.Value(GridEX1.Columns("COD_ESTPRO_ASIGNADA").Index)
        txtCod_Version = GridEX1.Value(GridEX1.Columns("COD_VERSION_PRINT").Index)
    End If
End If


GridEX1.Columns("Cod_Fabrica").Visible = False
GridEX1.Columns("COD_ORDPRO").Width = 1200
GridEX1.Columns("Num_Solicitud_Costeo_Asignada").Width = 1200
GridEX1.Columns("cod_Estpro").Width = 1200
GridEX1.Columns("Cod_EstPro_Asignada").Width = 1200
GridEX1.Columns("Cod_Version_Asignada").Width = 1200
GridEX1.Columns("FEC_ULT_COSTEO").Width = 1200
GridEX1.Columns("COD_PURORD").Width = 1200
GridEX1.Columns("COD_LOTPURORD").Width = 1200
       
GridEX1.Columns("COD_ORDPRO").Caption = "N/P"
GridEX1.Columns("Num_Solicitud_Costeo_Asignada").Caption = "Nro Cotiz."
GridEX1.Columns("cod_Estpro").Caption = "E/P"
GridEX1.Columns("Cod_EstPro_Asignada").Caption = "E/P Asign"
GridEX1.Columns("Cod_Version_Asignada").Caption = "Version Asign"
GridEX1.Columns("FEC_ULT_COSTEO").Caption = "F/Ult.Costeo"
GridEX1.Columns("COD_PURORD").Caption = "P.O."
GridEX1.Columns("COD_LOTPURORD").Caption = "Lote P.O."
GridEX1.Columns("LLAVE").Visible = False
       
GridEX1.Columns("Num_Solicitud_Cons_Print").Width = 1200
GridEX1.Columns("Cod_Version_Print").Width = 1200
       

GridEX1.ContinuousScroll = True

GridEX1.FrozenColumns = 2
Exit Function

errores:
    errores err.Number
End Function


Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Caption & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
End Sub


Private Sub GrabarDatos()
On Error GoTo errx
Dim sSQL As String

sSQL = "TG_UP_ESTCLIEST_PRINT_COSTOSXESTILO '$','$','$','$',$,'$'"
sSQL = VBsprintf(sSQL, sCod_Cliente, sCod_TemCli, sCod_EstCli, GridEX1.Value(GridEX1.Columns("COD_ESTPRO").Index), GridEX1.Value(GridEX1.Columns("Num_Solicitud_Costeo_Asignada").Index), GridEX1.Value(GridEX1.Columns("COD_VERSION_ASIGNADA").Index))
ExecuteCommandSQL cCONNECT, sSQL

ReporteComparativoCostos
Unload Me

Exit Sub

errx:
    errores err.Number
End Sub

Public Sub ReporteComparativoCostos()
On Error GoTo ErrorImpresion
Dim oo As Object, sPrCp As String
Dim varNumCotizacion As Integer
Dim sCod_Estpro As String
Dim sCod_Version As String
    
    varNumCotizacion = GridEX1.Value(GridEX1.Columns("Num_Solicitud_Costeo_Asignada").Index)
    sCod_Estpro = GridEX1.Value(GridEX1.Columns("Cod_EstPro_Asignada").Index)
    sCod_Version = GridEX1.Value(GridEX1.Columns("Cod_Version_Asignada").Index)
    
       
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\CotizadoReal.xlt"
    oo.Visible = True
    oo.displayalerts = False
    oo.Run "Reporte", varNumCotizacion, "", "", sCod_EstCli, "S", "N", "R", cCONNECT, sCod_Cliente, sCod_TemCli, sCod_Estpro, sCod_Version
    
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
ErrorImpresion:
    Screen.MousePointer = 0
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub



Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
                ImprimirRealvsCotizado
        Case "SALIR"
            fraRealCotizado.Visible = False
    End Select
End Sub


Private Sub ImprimirRealvsCotizado()
On Error GoTo errx
Dim oo As Object, sPrCp As String
Dim varNumCotizacion As Integer
Dim sCod_Estpro As String
Dim sCod_Version As String
Dim sCod_Version1 As String
Dim sDes_Version1 As String

    varNumCotizacion = GridEX1.Value(GridEX1.Columns("Num_Solicitud_Costeo_Asignada").Index)
    sCod_Estpro = GridEX1.Value(GridEX1.Columns("Cod_EstPro_Asignada").Index)
    sCod_Version = GridEX1.Value(GridEX1.Columns("Cod_Version_Asignada").Index)

        
        
    'ExecuteCommandSQL cCONNECT, "UP_VALIDA_IMPRESION_COMPARATIVO_COSTOS '" & txtCod_Fabrica.Text & "','" & txtCod_OrdPro.Text & "'"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\rptCostoRealvsCotizado.xlt"
    oo.Visible = True
    oo.displayalerts = False
    
    If optAgrupadoTotal.Value = "1" Then
        If chk1.Value = 1 Then
                sCod_Version1 = sCod_Version
                sDes_Version1 = "  VERSION :" & sCod_Version1
        Else
                sCod_Version1 = ""
                sDes_Version1 = ""
        End If
        oo.Run "Reporte", varNumCotizacion, "", "", sCod_EstCli, "S", "N", "R", cCONNECT, sCod_Cliente, sCod_TemCli, sCod_Estpro, sCod_Version, "N", sCod_Version1, sDes_Version1
    End If
    
    If optUnitario.Value = "1" Then
        oo.Run "Reporte", varNumCotizacion, "", "", sCod_EstCli, "S", "N", "R", cCONNECT, sCod_Cliente, sCod_TemCli, sCod_Estpro, sCod_Version, "S"
    End If
    
    Set oo = Nothing
    Screen.MousePointer = 0

Exit Sub
errx:
    MsgBox "Hubo error en la impresion del Reporte Composicion Tela x NP " & err.Description, vbCritical, "Impresion"
End Sub

Sub IMPRIMIR_TRAZABILIDAD()
On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim strSQL As String
    
    Dim Adors1 As New ADODB.Recordset
    Dim rutaLogo As String
    rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
    
    strSQL = "EXEC costos_muestra_detalle_costos_por_telas '1','" & sCod_Cliente & "','" & sCod_TemCli & "','" & sCod_EstCli & "','','','','','','S'"
    
    Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    If Adors1.RecordCount > 0 Then
        Set oo = CreateObject("Excel.Application")
            oo.Workbooks.Open vRuta & "\RptTrazabilidad_Partidas.XLT"
            oo.Visible = True
            oo.displayalerts = False
            oo.Run "Reporte", Adors1, rutaLogo, sCod_Cliente, UCase(sCod_TemCli), sCod_EstCli
        Set oo = Nothing
    Else
        MsgBox "No hay datos para mostrar"
    End If
Exit Sub
ErrorImpresion:
       Screen.MousePointer = vbNormal
        Set oo = Nothing
        MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub
