VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmVtaHilanderiaAnoMes 
   Caption         =   "Ventas Despacho Hilanderia Año - Mes"
   ClientHeight    =   1275
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5730
   LinkTopic       =   "Form1"
   ScaleHeight     =   1275
   ScaleWidth      =   5730
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   825
      Left            =   0
      TabIndex        =   3
      Top             =   -60
      Width           =   5745
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   150
         TabIndex        =   0
         Top             =   390
         Width           =   855
      End
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   1020
         MaxLength       =   2
         TabIndex        =   1
         Top             =   390
         Width           =   615
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Clientes"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2040
         TabIndex        =   5
         Top             =   420
         Value           =   -1  'True
         Width           =   1005
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Exportación Manofactura"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   3150
         TabIndex        =   4
         Top             =   420
         Width           =   2445
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Ano"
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
         Left            =   150
         TabIndex        =   7
         Top             =   195
         Width           =   375
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Mes"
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
         Left            =   1020
         TabIndex        =   6
         Top             =   195
         Width           =   375
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   525
      Left            =   -30
      TabIndex        =   2
      Top             =   750
      Width           =   5760
      _ExtentX        =   10160
      _ExtentY        =   926
      Custom          =   $"frmVtaHilanderiaAnoMes.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1900
      ControlHeigth   =   500
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   30
      Top             =   1290
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmVtaHilanderiaAnoMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private strSQL As String

Private Sub Form_Load()
    Me.txtAno = Year(Date)
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            If Len(Trim(txtAno)) = 0 Then
                MsgBox "Ingrese el año para poder realizar la consulta.....", vbExclamation, Me.Caption
                txtAno.SetFocus
                Exit Sub
            End If
            If Len(Trim(txtMes)) = 0 Then
                MsgBox "Ingrese el mes para poder realizar la consulta.....", vbExclamation, Me.Caption
                txtMes.SetFocus
                Exit Sub
            End If
    
            If Option1.Value = True Then Call Reporte1 _
            Else Call Reporte2
                    
        Case "COMCOSCOT"
            Load frmVtaHilanderiaAnoMes_ComparacionVsCotizado
            With frmVtaHilanderiaAnoMes_ComparacionVsCotizado
                .txtAno.Text = txtAno
                .txtMes.Text = txtMes
                Call .BuscarDatos(True)
                .Show 1
            End With
            FunctButt3.SetFocus
            
        Case "SALIR"
            Unload Me
    End Select
    
End Sub
Sub Reporte3()

Dim rs As New ADODB.Recordset
Dim oo As Object
Dim sRutaLogo As String
On Error GoTo ErrorImpresion

    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptVtaHilanderiaAnoMes3.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", txtAno, txtMes, cCONNECT, sRutaLogo
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub



Sub Reporte2()

Dim rs As New ADODB.Recordset
Dim oo As Object
Dim sRutaLogo As String
On Error GoTo ErrorImpresion

    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptVtaHilanderiaAnoMes2.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", txtAno, txtMes, cCONNECT, sRutaLogo
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Sub Reporte1()

Dim rs As New ADODB.Recordset
Dim oo As Object
Dim sRutaLogo As String
On Error GoTo ErrorImpresion

    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)



    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptVtaHilanderiaAnoMes.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", txtAno, txtMes, cCONNECT, sRutaLogo
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        Me.txtMes.SetFocus
        SelectionText Me.txtMes
End If
End Sub

Private Sub txtMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        txtMes = Format(Me.txtMes, "00")
        Me.FunctButt3.SetFocus
End If
End Sub

