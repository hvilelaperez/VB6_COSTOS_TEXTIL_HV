VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmCompararSemanalManufacPlanillaVsCotizac 
   Caption         =   "Comparacion Semanal Manufactura Planilla vs Cotizados"
   ClientHeight    =   2070
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5910
   LinkTopic       =   "Form1"
   ScaleHeight     =   2070
   ScaleWidth      =   5910
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   480
      TabIndex        =   3
      Top             =   1320
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   1191
      Custom          =   $"frmCompararSemanalManufacPlanillaVsCotizac.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   650
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos"
      Height          =   975
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   5415
      Begin VB.TextBox txtSemana 
         Height          =   285
         Left            =   2400
         MaxLength       =   2
         TabIndex        =   2
         Top             =   360
         Width           =   615
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   720
         MaxLength       =   4
         TabIndex        =   1
         Top             =   360
         Width           =   615
      End
      Begin VB.Label lblFecha 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   3120
         TabIndex        =   6
         Top             =   360
         Width           =   1995
      End
      Begin VB.Label Label2 
         Caption         =   "Semana:"
         Height          =   255
         Left            =   1560
         TabIndex        =   5
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Año:"
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   360
         Width           =   975
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   2760
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmCompararSemanalManufacPlanillaVsCotizac"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String, Descripcion As String
Dim sRutaLogo As String

Private Sub Form_Load()
    txtAno.Text = Year(Date)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            If txtAno.Text = "" Then MsgBox ("INGRESAR EL AÑO"), vbInformation
            If txtSemana.Text = "" Then MsgBox ("INGRESAR LA SEMANA"), vbInformation
            If txtAno.Text <> "" And txtSemana.Text <> "" Then
                Reporte
            End If
            
        Case "VERERRORES"
            If txtAno.Text = "" Then MsgBox ("INGRESAR EL AÑO"), vbInformation
            If txtSemana.Text = "" Then MsgBox ("INGRESAR LA SEMANA"), vbInformation
            If txtAno.Text <> "" And txtSemana.Text <> "" Then
                VerError
            End If
        
        Case "IMPANA"
            If txtAno.Text = "" Then MsgBox ("INGRESAR EL AÑO"), vbInformation
            If txtSemana.Text = "" Then MsgBox ("INGRESAR LA SEMANA"), vbInformation
            If txtAno.Text <> "" And txtSemana.Text <> "" Then
                IMPRIMIR_ANALITICO
            End If
        
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Sub IMPRIMIR_ANALITICO()
On Error GoTo ErrorImpresion
    Dim oo As Object
     
    Dim Adors1 As New ADODB.Recordset
    Dim rutaLogo As String
    rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
    
    strSql = " EXEC cf_muestra_analitica_produccion_semanal_manufactura_cotizado '" & Trim(txtAno.Text) & "','" & Trim(txtSemana.Text) & "'"
    
    Set Adors1 = CargarRecordSetDesconectado(strSql, cCONNECT)
    
    If Adors1.RecordCount > 0 Then
        Set oo = CreateObject("Excel.Application")
            oo.Workbooks.Open vRuta & "\rptCompararSemanalAnaliticoPlanillaVsCotizac.XLT"
            oo.Visible = True
            oo.displayalerts = False
            oo.Run "reporte", rutaLogo, Trim(txtAno.Text), Trim(txtSemana.Text), lblFecha, Adors1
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

Public Sub BUSCA_SEMANA(Tipo As Integer)
Dim strSql As String
    Select Case Tipo
        Case 1:
                    strSql = "SELECT CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & txtAno.Text & "' AND SEMANA = '" & txtSemana.Text & "' order by Fec_Inicio"
                    lblFecha.Caption = Trim(DevuelveCampo(strSql, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & txtAno.Text & "' order by Fec_Inicio"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtSemana.Text = Trim(Codigo)
                        Me.lblFecha.Caption = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
   AVANZA 13
End Sub


Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtAno.Text) <> "" Then txtSemana.SetFocus
    Else
        Call SoloNumeros(txtAno, KeyAscii, False, 0, 4)
    End If
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtSemana.Text) = "" Then
            Call Me.BUSCA_SEMANA(3)
        Else
            Call Me.BUSCA_SEMANA(1)
        End If
    Else
        Call SoloNumeros(txtSemana, KeyAscii, False, 0, 2)
    End If
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim Rs As New ADODB.Recordset
Dim strSql As String
    
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    
    Set Rs = New ADODB.Recordset

    strSql = "costos_analiza_costos_produccion_semanal_local '" & txtAno & "','" & txtSemana & "'"

    Set Rs = CargarRecordSetDesconectado(strSql, cCONNECT)
    
    Set oo = CreateObject("excel.application")

    oo.Workbooks.Open vRuta & "\rptCompararSemanalManufacPlanillaVsCotizac.xlt"

    oo.Visible = True
    oo.displayalerts = False
    
           oo.Run "reporte", sRutaLogo, txtAno.Text, txtSemana.Text, lblFecha, Rs
    
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Sub VerError()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim Rs As New ADODB.Recordset
Dim strSql As String
Dim Opcion As String
Opcion = "S"
    
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    
    Set Rs = New ADODB.Recordset

    strSql = "costos_analiza_costos_produccion_semanal_local '" & txtAno & "','" & txtSemana & "','" & Opcion & "'"

    Set Rs = CargarRecordSetDesconectado(strSql, cCONNECT)
    
    Set oo = CreateObject("excel.application")

    oo.Workbooks.Open vRuta & "\rptErrorPlanillaVsCotizac.xlt"

    oo.Visible = True
    oo.displayalerts = False
    
           oo.Run "reporte", sRutaLogo, txtAno.Text, txtSemana.Text, lblFecha, Rs
    
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub
