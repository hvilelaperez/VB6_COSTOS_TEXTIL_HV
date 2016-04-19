VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmMuestraDetConsuQyCxOP 
   Caption         =   "CONSUMO DE QUIMICOS DE Q y C POR OP"
   ClientHeight    =   2190
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4155
   LinkTopic       =   "Form1"
   ScaleHeight     =   2190
   ScaleWidth      =   4155
   StartUpPosition =   2  'CenterScreen
   Begin VB.OptionButton optParcial 
      Caption         =   "Resumen"
      Height          =   255
      Left            =   2205
      TabIndex        =   6
      Top             =   1200
      Width           =   1215
   End
   Begin VB.OptionButton optDetallado 
      Caption         =   "Detallado"
      Height          =   255
      Left            =   975
      TabIndex        =   5
      Top             =   1200
      Value           =   -1  'True
      Width           =   975
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   150
      TabIndex        =   7
      Top             =   1560
      Width           =   3855
      _ExtentX        =   6800
      _ExtentY        =   900
      Custom          =   $"frmMuestraDetConsuQyCxOP.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1850
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame fraOP 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      Caption         =   "O/P"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   870
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3915
      Begin VB.CommandButton cmdBuscaFabrica 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1515
         TabIndex        =   8
         Top             =   195
         Width           =   300
      End
      Begin VB.TextBox txtNom_Fabrica 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1815
         TabIndex        =   2
         Top             =   210
         Width           =   2010
      End
      Begin VB.TextBox txtAbr_Fabrica 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   840
         TabIndex        =   1
         Top             =   210
         Width           =   675
      End
      Begin VB.TextBox txtDes_estpro 
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1530
         TabIndex        =   4
         Top             =   495
         Width           =   2295
      End
      Begin VB.TextBox txtCod_Ordpro 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   840
         TabIndex        =   3
         Top             =   495
         Width           =   675
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "FABRICA"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   135
         TabIndex        =   10
         Top             =   232
         Width           =   675
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H80000000&
         Caption         =   "O/P"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   135
         TabIndex        =   9
         Top             =   525
         Width           =   255
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3720
      Top             =   1080
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmMuestraDetConsuQyCxOP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String
Public codigo As String, Descripcion As String
Dim sOption As Integer

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            If optDetallado.Value Then
                Call Reporte_CONSUMOQUIMICOSQCXOP
            Else
                Call Reporte_CONSUMOQUIMICOSQCXOP_PARCIAL
            End If
            
        Case "SALIR"
            Unload Me
    End Select
    
End Sub

Sub Reporte_CONSUMOQUIMICOSQCXOP_PARCIAL()
On Error GoTo Fin

Dim oo As Object, vRutaLogo As String
Dim strSQL As String
Dim oRs As ADODB.Recordset
Dim sTitulo As String

    
    strSQL = "EXEC ti_muestra_consumos_qyc_por_op '" & Trim(txtCod_Ordpro.Text) & "','2'"
    Set oRs = GetRecordset(cCONNECT, strSQL)
    If oRs.RecordCount = 0 Then
        MsgBox "No Existen Registros"
        Exit Sub
    End If
    
    
    
    strSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS " & _
             "WHERE Cod_Empresa = '" & vemp & "'"
    vRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    Screen.MousePointer = 11
    
    Set oo = CreateObject("excel.application")
    sTitulo = "RESUMEN DE CONSUMO DE QUIMICOS DE QyC POR OP : " & Trim(txtCod_Ordpro.Text)
    
    oo.Workbooks.Open vRuta & "\rpt_MuestraConsumosQuimicosQCxOP_Parcial.xlt"
    
    oo.DisplayAlerts = False
    oo.Visible = True
    oo.Run "REPORTE", vRutaLogo, oRs, sTitulo
    'oo.Run "REPORTE", vRutaLogo, oRs
    Screen.MousePointer = vbNormal
    Set oo = Nothing
Exit Sub
Fin:
    Screen.MousePointer = vbNormal
    MsgBox err.Description
End Sub



Sub Reporte_CONSUMOQUIMICOSQCXOP()
On Error GoTo Fin

Dim oo As Object, vRutaLogo As String
Dim strSQL As String
Dim oRs As ADODB.Recordset
Dim sTitulo As String

    
    strSQL = "EXEC ti_muestra_consumos_qyc_por_op '" & Trim(txtCod_Ordpro.Text) & "', '1'"
    Set oRs = GetRecordset(cCONNECT, strSQL)
    If oRs.RecordCount = 0 Then
        MsgBox "No Existen Registros"
        Exit Sub
    End If
    
    
    
    strSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS " & _
             "WHERE Cod_Empresa = '" & vemp & "'"
    vRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    Screen.MousePointer = 11
    
    Set oo = CreateObject("excel.application")
    sTitulo = "DETALLE CONSUMO DE QUIMICOS DE QyC POR OP : " & Trim(txtCod_Ordpro.Text)
    
    oo.Workbooks.Open vRuta & "\rpt_MuestraConsumosQuimicosQCxOP.xlt"
    
    oo.DisplayAlerts = False
    oo.Visible = True
    oo.Run "REPORTE", vRutaLogo, oRs, sTitulo
    'oo.Run "REPORTE", vRutaLogo, oRs
    Screen.MousePointer = vbNormal
    Set oo = Nothing
Exit Sub
Fin:
    Screen.MousePointer = vbNormal
    MsgBox err.Description
End Sub




Private Sub txtAbr_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtAbr_Fabrica.Text) = "" Then
            Call Me.BUSCA_FABRICA(3)
        Else
            Call Me.BUSCA_FABRICA(1)
        End If
    End If
End Sub

Private Sub txtNom_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtNom_Fabrica.Text) = "" Then
            Call Me.BUSCA_FABRICA(3)
        Else
            Call Me.BUSCA_FABRICA(2)
        End If
    End If
End Sub

Private Sub txtCod_Ordpro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtCod_Ordpro = Right("00000" & Trim(txtCod_Ordpro.Text), 5)
        Call Me.BUSCA_OP(1)
        FunctButt1.SetFocus
    End If
End Sub



Private Sub cmdBuscaFabrica_Click()
    Call Me.BUSCA_FABRICA(3)
End Sub




Public Sub BUSCA_OP(tipo As Integer)
    Select Case tipo
        Case 1:
                    strSQL = "SELECT cod_estpro FROM ES_ORDPRO WHERE COD_ORDPRO='" & Trim(Me.txtCod_Ordpro.Text) & "'"
                    strSQL = DevuelveCampo(strSQL, cCONNECT)
                    strSQL = "SELECT Des_estpro FROM ES_ESTPRO WHERE COD_ESTPRO = '" & strSQL & "'"
                    Me.txtDes_estpro.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
'                    Dim oTipo As New frmBusqGeneral2
'                    Dim rs As New ADODB.Recordset
'                    Set oTipo.oParent = Me
'
'                    If Tipo = 2 Then
'                        oTipo.sQuery = "SELECT Abr_Fabrica AS 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Nom_Fabrica LIKE '%" & Trim(Me.txtNom_Fabrica.Text) & "%' ORDER BY Abr_Fabrica"
'                    Else
'                        oTipo.sQuery = "SELECT Abr_Fabrica AS 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA ORDER BY "
'                    End If
'
'                    oTipo.CARGAR_DATOS
'                    oTipo.Show 1
'                    If Codigo <> "" Then
'                        Me.txtAbr_Fabrica.Text = Trim(Codigo)
'                        Me.txtNom_Fabrica.Text = Trim(Descripcion)
'                        Codigo = "": Descripcion = ""
'                        'txtCod_TemCli.SetFocus
'                    End If
'                    Set oTipo = Nothing
'                    Set rs = Nothing
                    
    End Select
    'FunctButt1.SetFocus
End Sub


Public Sub BUSCA_FABRICA(tipo As Integer)
    Select Case tipo
        Case 1:
                    strSQL = "SELECT Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Abr_Fabrica = '" & Trim(Me.txtAbr_Fabrica.Text) & "' ORDER BY Abr_Fabrica"
                    Me.txtNom_Fabrica.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oparent = Me
                    
                    If tipo = 2 Then
                        oTipo.sQuery = "SELECT Abr_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Nom_Fabrica LIKE '%" & Trim(Me.txtNom_Fabrica.Text) & "%' ORDER BY Abr_Fabrica"
                    Else
                        oTipo.sQuery = "SELECT Abr_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA ORDER BY Abr_Fabrica"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.txtAbr_Fabrica.Text = Trim(codigo)
                        Me.txtNom_Fabrica.Text = Trim(Descripcion)
                        codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    Me.txtCod_Ordpro.SetFocus
End Sub
