VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmHiladosProducidosVSmateriaprima 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Hilado Producido Vs. Materia Prima"
   ClientHeight    =   915
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10275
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
   ScaleHeight     =   915
   ScaleWidth      =   10275
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1005
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   10275
      Begin MSComCtl2.DTPicker dtpFecha 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "MM/YYYY"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   10250
            SubFormatType   =   0
         EndProperty
         Height          =   315
         Left            =   60
         TabIndex        =   1
         Top             =   420
         Width           =   2325
         _ExtentX        =   4101
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MMMM, yyyy"
         Format          =   58392579
         CurrentDate     =   39847
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   675
         Left            =   2400
         TabIndex        =   3
         Top             =   180
         Width           =   7590
         _ExtentX        =   13388
         _ExtentY        =   1191
         Custom          =   $"frmHiladosProducidosVSmateriaprima.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1500
         ControlHeigth   =   650
         ControlSeparator=   10
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "AÑO/MES"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   90
         TabIndex        =   2
         Top             =   240
         Width           =   735
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   210
      Top             =   930
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmHiladosProducidosVSmateriaprima"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSQL As String



Private Sub Form_Load()
    dtpFecha.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(Trim(ActionName))
        Case "IMPRIMIR": Call IMPRIMIR
        Case "ADDMPXCH":
            frmManMPporCodHilado.SAno = Year(dtpFecha.Value)
            frmManMPporCodHilado.SMes = Month(dtpFecha.Value)
            frmManMPporCodHilado.Show 1
        Case "PRODSINMP": Call IMPRIMIR_PRODUCCION_SIN_MP
        Case "VALMP": Call VALORIZACION_MP
        Case "APDTOSP": Call APLICACIONDSCTOSUBPRODUCTO
    End Select
End Sub

Private Sub IMPRIMIR()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim SMes As String
    
    SMes = Right("00" & CStr(Month(dtpFecha)), 2)
    strSQL = "EXEC HI_MUESTRA_PRODUCCION_CONTRA_FIBRA_ANO_MES '" & CStr(Year(dtpFecha)) & "', '" & SMes & "'"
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
    oo.Workbooks.Open vRuta & "\rptHiladoProducidoVSmateriaprima.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    sTitulo = "[ Periodo : " & Format(dtpFecha.Value, "MMMM, yyyy") & " ]"
    oo.Run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub IMPRIMIR_PRODUCCION_SIN_MP()
On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim SMes As String
    
    SMes = Right("00" & CStr(Month(dtpFecha)), 2)
    
    strSQL = "EXEC COSTOS_HILANDERIA_PRODUCCION_MENSUAL_SIN_VALOR_MATERIA_PRIMA '" & CStr(Year(dtpFecha)) & "', '" & SMes & "'"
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
    oo.Workbooks.Open vRuta & "\rptHiladoProducidoSinMP.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, CStr(Year(dtpFecha)), SMes
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub APLICACIONDSCTOSUBPRODUCTO()
On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim SMes As String
    
    SMes = Right("00" & CStr(Month(dtpFecha)), 2)
    
    strSQL = "EXEC costos_muestra_importe_descontar_mp_por_subproductos_ano_mes '" & CStr(Year(dtpFecha)) & "', '" & SMes & "'"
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
    oo.Workbooks.Open vRuta & "\rptAPLICACIONDSCTOSUBPRODUCTO.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, CStr(Year(dtpFecha)), SMes
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub VALORIZACION_MP()
On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim SMes As String
    
    SMes = Right("00" & CStr(Month(dtpFecha)), 2)
    
    strSQL = "EXEC COSTOS_MUESTRA_MATERIA_PRIMA_DESPACHADA_HILANDERIA '" & CStr(Year(dtpFecha)) & "', '" & SMes & "'"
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
    oo.Workbooks.Open vRuta & "\rptValorizacionMP.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, CStr(Year(dtpFecha)), SMes
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub
