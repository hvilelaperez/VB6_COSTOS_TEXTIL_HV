VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmTranfAsientosCostos 
   Caption         =   "Transferencia de Asientos de Costos"
   ClientHeight    =   2130
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6255
   LinkTopic       =   "Form1"
   ScaleHeight     =   2130
   ScaleWidth      =   6255
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt fbnOperacion 
      Height          =   510
      Left            =   1320
      TabIndex        =   5
      Top             =   1530
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmTranfAsientosCostos.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MSComCtl2.DTPicker dtpAnoMes 
      Height          =   300
      Left            =   1110
      TabIndex        =   2
      Top             =   420
      Width           =   1845
      _ExtentX        =   3254
      _ExtentY        =   529
      _Version        =   393216
      CustomFormat    =   "MMMM yyyy"
      Format          =   63635459
      CurrentDate     =   40032
   End
   Begin VB.TextBox txtDescripcionCostos 
      Height          =   285
      Left            =   2190
      TabIndex        =   1
      Top             =   90
      Width           =   3135
   End
   Begin VB.TextBox txtCodAreaCostos 
      Height          =   285
      Left            =   1110
      TabIndex        =   0
      Top             =   90
      Width           =   1065
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipo de Cierre"
      Height          =   585
      Left            =   150
      TabIndex        =   8
      Top             =   750
      Width           =   3435
      Begin VB.OptionButton optDefinitivo 
         Caption         =   "Definitivo"
         Height          =   195
         Left            =   1380
         TabIndex        =   4
         Top             =   270
         Width           =   975
      End
      Begin VB.OptionButton optTemporal 
         Caption         =   "Temporal"
         Height          =   195
         Left            =   150
         TabIndex        =   3
         Top             =   270
         Width           =   975
      End
   End
   Begin VB.Label Label3 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label3"
      Height          =   45
      Left            =   -30
      TabIndex        =   9
      Top             =   1440
      Width           =   6315
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   30
      Top             =   2700
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Año - Mes :"
      Height          =   195
      Left            =   150
      TabIndex        =   7
      Top             =   480
      Width           =   810
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Area :"
      Height          =   195
      Left            =   150
      TabIndex        =   6
      Top             =   150
      Width           =   420
   End
End
Attribute VB_Name = "frmTranfAsientosCostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public TipoAdd As String, tipoAdd2 As String
Public CODIGO As String, DESCRIPCION As String
Attribute DESCRIPCION.VB_VarUserMemId = 1073938432


Private Sub fbnOperacion_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Call Cierre
        Case "CANCELAR"
            Unload Me
        Case "PRELIMINAR"
            Reporte
    End Select
End Sub


Private Sub Reporte()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    
    
    strSQL = "EXEC COSTOS_TRANSFIERE_ASIENTOS_CONTABILIDAD '" & txtCodAreaCostos.Text & "','" & dtpAnoMes.Year & "', '" & Format(dtpAnoMes.Month, "00") & "', '" & IIf(optDefinitivo.Value, "D", "T") & "', '" & vusu & "','" & ComputerName & "','S'"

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
    oo.Workbooks.Open vRuta & "\rptAsientos_A_Transferir.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, "AREA : " & txtCodAreaCostos & " - " & txtDescripcionCostos & "     FECHA : " & dtpAnoMes.Value
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub Form_Load()
dtpAnoMes.Value = Date
End Sub

Private Sub txtCodAreaCostos_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Call AreaCostos("1")
    End If
End Sub

Private Sub txtDescripcionCostos_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Call AreaCostos("2")
    End If
End Sub

Private Sub AreaCostos(sOpcion As String)
    Dim strSQL As String, sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    strSQL = "EXEC CO_Muestra_Costos_Areas '" & sOpcion & "','" & txtCodAreaCostos.Text & "','" & txtDescripcionCostos.Text & "'"

    txtCodAreaCostos.Text = "": txtDescripcionCostos.Text = ""
    With frmBusqGeneral3
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar Area de Costos"
        .Cargar_Datos
        CODIGO = "": DESCRIPCION = ""

        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            CODIGO = .DGridLista.Value(.DGridLista.Columns("Codigo").Index)
            DESCRIPCION = .DGridLista.Value(.DGridLista.Columns("Descripcion").Index)
            'dtpAnoMes.Value = "01/" & .DGridLista.Value(.DGridLista.Columns("Periodo").Index)
            
        End If

        If CODIGO <> "" Then
            txtCodAreaCostos.Text = RTrim(CODIGO)
            txtDescripcionCostos.Text = .DGridLista.Value(.DGridLista.Columns("Descripcion").Index)
            'dtpAnoMes.Value = "01/" & .DGridLista.Value(.DGridLista.Columns("Periodo").Index)


            dtpAnoMes.SetFocus
        End If
    End With
    dtpAnoMes.SetFocus
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub Cierre()
On Error GoTo lblError
Dim strSQL As String
If MsgBox("¿Esta seguro de esta accion?", vbQuestion + vbYesNo, "Mensaje del Sistema") Then
    strSQL = "EXEC COSTOS_TRANSFIERE_ASIENTOS_CONTABILIDAD '" & txtCodAreaCostos.Text & "','" & dtpAnoMes.Year & "', '" & Format(dtpAnoMes.Month, "00") & "', '" & IIf(optDefinitivo.Value, "D", "T") & "', '" & vusu & "','" & ComputerName & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    MsgBox "Proceso culminado satisfactoriamente", vbInformation, "Mensaje del Sistema"
End If
Exit Sub
lblError:
    MsgBox err.Description, vbCritical, "Mensaje del Sistema"
    Exit Sub
End Sub
