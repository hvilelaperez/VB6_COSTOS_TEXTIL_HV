VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmResumenPlaContab 
   Caption         =   "Sufijo Contable"
   ClientHeight    =   4170
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7515
   LinkTopic       =   "Form1"
   ScaleHeight     =   4170
   ScaleWidth      =   7515
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtSufijo 
      Height          =   285
      Left            =   2640
      MaxLength       =   2
      TabIndex        =   12
      Top             =   2880
      Width           =   735
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   240
      TabIndex        =   10
      Top             =   3360
      Width           =   6990
      _ExtentX        =   12330
      _ExtentY        =   1191
      Custom          =   $"FrmResumenPlaContab.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   650
      ControlSeparator=   110
   End
   Begin VB.TextBox Txt_Planilla 
      Height          =   285
      Left            =   3360
      TabIndex        =   7
      Top             =   2400
      Width           =   2775
   End
   Begin VB.TextBox Txt_Tipo 
      Height          =   285
      Left            =   2640
      TabIndex        =   6
      Top             =   2400
      Width           =   735
   End
   Begin VB.TextBox TxtNom_Fabrica 
      Height          =   285
      Left            =   3315
      TabIndex        =   5
      Top             =   1920
      Width           =   2865
   End
   Begin VB.TextBox Txtcod_Fabrica 
      Height          =   285
      Left            =   2640
      MaxLength       =   3
      TabIndex        =   4
      Top             =   1920
      Width           =   705
   End
   Begin VB.TextBox TxtMes 
      Height          =   285
      Left            =   2640
      MaxLength       =   2
      TabIndex        =   3
      Top             =   1440
      Width           =   735
   End
   Begin VB.TextBox TxtAno 
      Height          =   285
      Left            =   2640
      MaxLength       =   4
      TabIndex        =   1
      Top             =   960
      Width           =   735
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   5880
      Top             =   120
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      Caption         =   "Resumen Mensual Planilla - Contabilidad - Costos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   360
      TabIndex        =   13
      Top             =   240
      Width           =   6495
   End
   Begin VB.Label Label4 
      Caption         =   "Sufijo"
      Height          =   255
      Left            =   1680
      TabIndex        =   11
      Top             =   2880
      Width           =   735
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Tipo Planilla"
      Height          =   195
      Left            =   1680
      TabIndex        =   9
      Top             =   2400
      Width           =   855
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      Caption         =   "Fabrica:"
      Height          =   195
      Left            =   1680
      TabIndex        =   8
      Top             =   1920
      Width           =   570
   End
   Begin VB.Label Label2 
      Caption         =   "Mes :"
      Height          =   255
      Left            =   1680
      TabIndex        =   2
      Top             =   1440
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "Año :"
      Height          =   255
      Left            =   1680
      TabIndex        =   0
      Top             =   960
      Width           =   495
   End
End
Attribute VB_Name = "FrmResumenPlaContab"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public CODIGO As String
Public DESCRIPCION As String
Dim StrSQL As String
Public scod_claseplanilla As String




Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "SALIR"
            Unload Me
        Case "IMPRIMIRDETALLE"
            Call Reporte_Detalle_Conceptos
        Case "RESUMEN"
             Reporte_Resumen
        Case "CENTROCOSTO"
            Reporte_Resumen_Centro_Costo
    End Select
End Sub


Private Sub Reporte_Resumen_Centro_Costo()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim SQL As String
        
    StrSQL = "costos_rrhh_resumen_mensual_Planilla_Textil_por_establecimiento_centro_costo '" & TxtAno.Text & "','" & TxtMes.Text & "','" & Txtcod_Fabrica.Text & "','" & Txt_Tipo.Text & "','" & TxtSufijo.Text & "'"

    Set oRs = CargarRecordSetDesconectado(StrSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    StrSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(StrSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptResumenMensualPlaContab_Establ_Centro.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, TxtAno.Text, UCase(Fecha(TxtMes.Text)), TxtNom_Fabrica.Text, Txt_Planilla.Text, TxtSufijo.Text
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub Reporte_Resumen()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim SQL As String
    
    '''StrSQL = "costos_rrhh_resumen_mensual_Planilla_Textil '" & TxtAno.Text & "','" & TxtMes.Text & "','" & Txtcod_Fabrica.Text & "','" & Txt_Tipo.Text & "','" & TxtSufijo.Text & "'"
    StrSQL = "costos_rrhh_resumen_mensual_Planilla_Textil_por_establecimiento '" & TxtAno.Text & "','" & TxtMes.Text & "','" & Txtcod_Fabrica.Text & "','" & Txt_Tipo.Text & "','" & TxtSufijo.Text & "'"
    ''StrSQL = "costos_rrhh_resumen_mensual_Planilla_Textil '" & TxtAno.Text & "','" & TxtMes.Text & "','" & Txtcod_Fabrica.Text & "','" & Txt_Tipo.Text & "','" & TxtSufijo.Text & "','N'"

    Set oRs = CargarRecordSetDesconectado(StrSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    StrSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(StrSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptResumenMensualPlaContab_Establ.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, TxtAno.Text, UCase(Fecha(TxtMes.Text)), TxtNom_Fabrica.Text, Txt_Planilla.Text, TxtSufijo.Text
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub Reporte_Detalle_Conceptos()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim SQL As String
    
    StrSQL = "costos_rrhh_resumen_mensual_Planilla_Textil '" & TxtAno.Text & "','" & TxtMes.Text & "','" & Txtcod_Fabrica.Text & "','" & Txt_Tipo.Text & "','" & TxtSufijo.Text & "','S'"

    Set oRs = CargarRecordSetDesconectado(StrSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    StrSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(StrSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptResumenMensualPlaContabCostos_Detalle.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, TxtAno.Text, UCase(Fecha(TxtMes.Text)), TxtNom_Fabrica.Text, Txt_Planilla.Text, TxtSufijo.Text
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub Reporte()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim SQL As String
    
    StrSQL = "costos_rrhh_resumen_mensual_Planilla_Textil '" & TxtAno.Text & "','" & TxtMes.Text & "','" & Txtcod_Fabrica.Text & "','" & Txt_Tipo.Text & "','" & TxtSufijo.Text & "'"
    ''StrSQL = "costos_rrhh_resumen_mensual_Planilla_Textil '" & TxtAno.Text & "','" & TxtMes.Text & "','" & Txtcod_Fabrica.Text & "','" & Txt_Tipo.Text & "','" & TxtSufijo.Text & "','N'"

    Set oRs = CargarRecordSetDesconectado(StrSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    StrSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(StrSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptResumenMensualPlaContabCostos.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, TxtAno.Text, UCase(Fecha(TxtMes.Text)), TxtNom_Fabrica.Text, Txt_Planilla.Text, TxtSufijo.Text
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.Txt_Planilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
    End If
End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        If Txt_Tipo <> "" Then TxtSufijo.SetFocus
    End If
End Sub



Private Sub TxtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtMes.SetFocus
    End If
     Call SoloNumeros(TxtAno, KeyAscii, False, 0, 4)
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        BuscaFabrica 1
        If Txtcod_Fabrica <> "" Then
            Txt_Tipo.SetFocus
        End If
    End If
End Sub

Public Sub BUSCA_TIPTRABAJADOR(tipo As Integer)
On Error GoTo hand
    Select Case tipo
        Case 1:
                    StrSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(StrSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If CODIGO <> "" Then
                        Me.Txt_Tipo = Trim(CODIGO)
                        Me.Txt_Planilla = Trim(DESCRIPCION)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    FunctButt1.SetFocus
    End Select
    CODIGO = ""
    DESCRIPCION = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub

Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    StrSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case Opcion
    Case 1: StrSQL = StrSQL & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: StrSQL = StrSQL & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = StrSQL
        .Cargar_Datos
        
        CODIGO = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If CODIGO <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!cod_fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
            'SendKeys "{TAB}"
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub



Private Sub TxtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Txtcod_Fabrica.SetFocus
    End If
    Call SoloNumeros(TxtMes, KeyAscii, False, 0, 2)
End Sub



Private Sub TxtSufijo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If TxtSufijo.Text <> "" Then FunctButt1.SetFocus
    End If
    Call SoloNumeros(TxtSufijo, KeyAscii, False, 0, 2)
End Sub
