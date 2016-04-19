VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_CostoHilado 
   Caption         =   "Costos  Hilados en Servicio de Tejeduria"
   ClientHeight    =   4965
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9795
   LinkTopic       =   "Form2"
   ScaleHeight     =   4965
   ScaleWidth      =   9795
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1455
      Left            =   2250
      TabIndex        =   7
      Top             =   1680
      Visible         =   0   'False
      Width           =   5295
      Begin VB.TextBox Txtcod_Ordcomp 
         Height          =   330
         Left            =   3225
         TabIndex        =   9
         Top             =   240
         Width           =   1335
      End
      Begin VB.TextBox TxtSerOrdComp 
         Height          =   330
         Left            =   2265
         TabIndex        =   8
         Top             =   240
         Width           =   855
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   1320
         TabIndex        =   10
         Top             =   720
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"Frm_CostoHilado.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Orden Compra"
         Height          =   195
         Left            =   480
         TabIndex        =   11
         Top             =   315
         Width           =   1020
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3255
      Left            =   120
      TabIndex        =   5
      Top             =   960
      Width           =   9615
      _ExtentX        =   16960
      _ExtentY        =   5741
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_CostoHilado.frx":0096
      Column(2)       =   "Frm_CostoHilado.frx":015E
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_CostoHilado.frx":0202
      FormatStyle(2)  =   "Frm_CostoHilado.frx":033A
      FormatStyle(3)  =   "Frm_CostoHilado.frx":03EA
      FormatStyle(4)  =   "Frm_CostoHilado.frx":049E
      FormatStyle(5)  =   "Frm_CostoHilado.frx":0576
      FormatStyle(6)  =   "Frm_CostoHilado.frx":062E
      ImageCount      =   0
      PrinterProperties=   "Frm_CostoHilado.frx":070E
   End
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   2250
      TabIndex        =   3
      Top             =   0
      Width           =   5295
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   3960
         TabIndex        =   2
         Top             =   240
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.TextBox txt_mes 
         Height          =   285
         Left            =   2625
         MaxLength       =   2
         TabIndex        =   1
         Top             =   360
         Width           =   495
      End
      Begin VB.TextBox txt_ano 
         Height          =   285
         Left            =   1905
         MaxLength       =   4
         TabIndex        =   0
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Año / Mes:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   465
         TabIndex        =   4
         Top             =   360
         Width           =   1215
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   570
      Left            =   -8
      TabIndex        =   6
      Top             =   4320
      Width           =   9810
      _ExtentX        =   17304
      _ExtentY        =   1005
      Custom          =   $"Frm_CostoHilado.frx":08E6
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   550
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   7080
      Top             =   4560
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_CostoHilado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Public Accion As String
Public CODIGO, DESCRIPCION  As String
Dim svalor As String, strSQL As String, SID As String

Private Sub Form_Load()
Dim sSeguridad As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    FunctButt2.FunctionsUser = sSeguridad
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim strSQL As String
Select Case ActionName
    Case "BUSCAR"
        If Me.txt_ano.Text = "" Then
            MsgBox "Debe Ingresar el Año", vbInformation, "Mensaje del Sistema"
            Exit Sub
        End If
        If Me.txt_mes.Text = "" Then
            MsgBox "Debe Ingresar el Mes", vbInformation, "Mensaje del Sistema"
            Exit Sub
        End If
        Cargar
    End Select
End Sub
Sub Cargar()
On Error GoTo Fall
    strSQL = "lg_muestra_resumen_ordenes_tejeduria_pendientes_costos '" & Trim(Me.txt_ano.Text) & "','" & Trim(Me.txt_mes.Text) & "'"
    Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
Exit Sub
Fall:
        ErrorHandler err, "CARGA_GRID"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "DETALLE"
            
            Frm_costoHilado_Det.ano = Me.txt_ano.Text
            Frm_costoHilado_Det.mes = Me.txt_mes.Text
            Frm_costoHilado_Det.vSer_Ordcomp = Mid(Me.GridEX1.Value(Me.GridEX1.Columns("Orden_Compra").Index), 1, 3)
            Frm_costoHilado_Det.vCod_Ordcomp = Mid(Me.GridEX1.Value(Me.GridEX1.Columns("Orden_Compra").Index), 5, 10)
            Frm_costoHilado_Det.Cargar_Grid
            Frm_costoHilado_Det.Show vbModal
            
        Case "CERRAR"
            
            SID = (Me.GridEX1.Value(Me.GridEX1.Columns("Orden_Compra").Index))
            svalor = "C"
            TxtSerOrdComp.Text = ""
            Txtcod_Ordcomp.Text = ""
            TxtSerOrdComp.Text = Mid(Me.GridEX1.Value(Me.GridEX1.Columns("Orden_Compra").Index), 1, 3)
            Txtcod_Ordcomp.Text = Mid(Me.GridEX1.Value(Me.GridEX1.Columns("Orden_Compra").Index), 5, 10)
            TxtSerOrdComp.Enabled = False
            Txtcod_Ordcomp.Enabled = False
            Frame2.Visible = True
            FunctButt3.SetFocus
            
        Case "ABRIR"
            SID = (Me.GridEX1.Value(Me.GridEX1.Columns("Orden_Compra").Index))
            svalor = "A"
            TxtSerOrdComp.Text = ""
            Txtcod_Ordcomp.Text = ""
            Frame2.Visible = True
            TxtSerOrdComp.Enabled = True
            Txtcod_Ordcomp.Enabled = True
            TxtSerOrdComp.SetFocus
        Case "IMPRIMIR"
            Call Reporte
        Case "LIQUIDACION"
            Call Reporte_Liquidacion
        Case "TRAZABILIDAD"
            Frm_CostoTelas_Det1.sModelo = "H"
            Frm_CostoTelas_Det1.Show 1
         Case "SALIR"
            Unload Me
            
    End Select
End Sub

Sub Reporte_Liquidacion()
    Dim oRs As New Recordset
    Dim sPeriodo As String
    Dim sTitulo As String, sTitulo2 As String
    
    On Error GoTo SALTO_ERROR
    

    sTitulo = "OC : " & Mid(Me.GridEX1.Value(Me.GridEX1.Columns("Orden_Compra").Index), 1, 3) & " - " & Mid(Me.GridEX1.Value(Me.GridEX1.Columns("Orden_Compra").Index), 5, 10)
    sTitulo2 = "Proveedor: " & Trim(Me.GridEX1.Value(Me.GridEX1.Columns("Proveedor").Index))

    strSQL = "EXEC LG_MUESTRA_RESUMEN_LIQUIDACION_OC_TEJEDURIA '','" & Mid(Me.GridEX1.Value(Me.GridEX1.Columns("Orden_Compra").Index), 1, 3) & "','" & Mid(Me.GridEX1.Value(Me.GridEX1.Columns("Orden_Compra").Index), 5, 10) & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos bajo los" & vbNewLine & "criterios indicados......", vbExclamation
        Exit Sub
    End If
    Dim oo As Object
    Dim sRutaLogo As String

    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.workbooks.Open vRuta & "\RptLiquidacionOC.XLT"
    oo.Visible = True
    oo.displayalerts = False
    oo.run "reporte", sRutaLogo, oRs, sTitulo, sTitulo2
    Set oo = Nothing
    
    Exit Sub
SALTO_ERROR:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
    

End Sub

Sub Reporte()
    Dim oRs As New Recordset
    Dim sPeriodo As String
    Dim sTitulo As String
    
    On Error GoTo SALTO_ERROR
    

    sTitulo = "AÑO : " & txt_ano.Text & " MES: " & txt_mes.Text
 

    strSQL = "EXEC lg_muestra_resumen_ordenes_tejeduria_pendientes_costos '" & txt_ano.Text & "','" & txt_mes.Text & "','S'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos bajo los" & vbNewLine & "criterios indicados......", vbExclamation
        Exit Sub
    End If
    Dim oo As Object
    Dim sRutaLogo As String

    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.workbooks.Open vRuta & "\RptSaldosOC_Cerradas.XLT"
    oo.Visible = True
    oo.displayalerts = False
    oo.run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    
    Exit Sub
SALTO_ERROR:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
    

End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    If SALVAR_DATOS = True Then
    Frame2.Visible = False
    Cargar
    Call GridEX1.Find(2, jgexEqual, SID)
    End If
Case "CANCELAR"
    Frame2.Visible = False
End Select
End Sub

Function SALVAR_DATOS() As Boolean
Dim Pregunta As Variant
Dim mRs As ADODB.Recordset

On Error GoTo errSalvarDatos

SALVAR_DATOS = True

If svalor = "C" Then
    Pregunta = MsgBox("¿Está seguro de cerrar esta OC?", vbYesNo)
Else
    Pregunta = MsgBox("¿Está seguro de abrir esta OC?", vbYesNo)
End If
    If Pregunta = vbNo Then Exit Function


strSQL = "LG_ACTUALIZA_ANO_MES_CIERRE_COSTOS_OC '" & Trim(TxtSerOrdComp.Text) & "','" & Trim(Me.Txtcod_Ordcomp.Text) & "','" & txt_ano.Text & "','" & txt_mes.Text & "','" & svalor & "'"
        
Set mRs = GetRecordset(cCONNECT, strSQL)
If Not mRs Is Nothing Then
If svalor = "C" Then
    Aviso "Se cerró la OC: " & Trim(TxtSerOrdComp.Text) & "-" & Trim(Me.Txtcod_Ordcomp.Text), 2
Else
    Aviso "Se abrio la OC: " & Trim(TxtSerOrdComp.Text) & "-" & Trim(Me.Txtcod_Ordcomp.Text), 2
End If
    
'    mRs.Close
    Set mRs = Nothing
End If

'Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

Exit Function
errSalvarDatos:
    SALVAR_DATOS = False
    ErrorHandler err, "SALVAR_DATOS"
End Function

Private Sub txt_ano_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(Me.txt_ano, KeyAscii, False, 0, 4)
End Sub

Private Sub txt_mes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(Me.txt_mes, KeyAscii, False, 0, 2)
End Sub


Private Sub Txtcod_Ordcomp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Txtcod_Ordcomp.Text = Right("000000" & Trim(Txtcod_Ordcomp.Text), 6)
        FunctButt3.SetFocus
    End If

End Sub

Private Sub Txtcod_Ordcomp_LostFocus()
    Txtcod_Ordcomp.Text = Right("000000" & Trim(Txtcod_Ordcomp.Text), 6)
    FunctButt3.SetFocus
End Sub

Private Sub TxtSerOrdComp_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(TxtSerOrdComp.Text) = "" Then
        TxtSerOrdComp.SetFocus
    Else
        TxtSerOrdComp.Text = Right("000" & Trim(TxtSerOrdComp.Text), 3)
        Txtcod_Ordcomp.SetFocus
    End If
    
End If

End Sub

Private Sub TxtSerOrdComp_LostFocus()
    TxtSerOrdComp.Text = Right("000" & Trim(TxtSerOrdComp.Text), 3)

End Sub
