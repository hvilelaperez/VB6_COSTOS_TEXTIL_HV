VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmCostoServicioTintoreriaTelasAnoMes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Costo Servicio Tintoreria Telas - Ano Mes"
   ClientHeight    =   1215
   ClientLeft      =   45
   ClientTop       =   420
   ClientWidth     =   8265
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1215
   ScaleWidth      =   8265
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   765
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   8145
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   7350
         MaxLength       =   2
         TabIndex        =   6
         Top             =   270
         Width           =   615
      End
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   990
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   270
         Width           =   4515
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   6000
         TabIndex        =   1
         Top             =   270
         Width           =   855
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Mes"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   6960
         TabIndex        =   7
         Top             =   315
         Width           =   330
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   2
         Left            =   180
         TabIndex        =   4
         Top             =   315
         Width           =   735
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Ano"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   5610
         TabIndex        =   3
         Top             =   300
         Width           =   330
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   420
      Left            =   5550
      TabIndex        =   5
      Top             =   780
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   741
      Custom          =   $"frmCostoServicioTintoreriaTelasAnoMes.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   400
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   60
      Top             =   810
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmCostoServicioTintoreriaTelasAnoMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSQL As String


Private Sub Form_Load()
    FillAlmacen
    Me.txtAno = Year(Date)
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR": Reporte
        Case "SALIR": Unload Me
    End Select
End Sub

Private Sub cboAlmacen_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then SendKeys "{TAB}"
    SelectionText Me.txtAno
End Sub

Private Sub FillAlmacen()
    Dim rstAux As ADODB.Recordset
     strSQL = "SELECT Cod_Almacen, Nom_Almacen FROM TX_ALMACEN " & _
             "WHERE  Tip_Item = 'T' " & _
             "AND    Tip_Presentacion = 'T' "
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

Sub Reporte()
    Dim oRs As New Recordset
    
    On Error GoTo ErrorImpresion
    strSQL = "COSTOS_MUESTRA_INGRESOS_TELA_TENIDA_ALMACEN_ANO_MES '" & Trim(Left(cboAlmacen.Text, 2)) & "','" & txtAno & "','" & txtmes & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount Then
        Dim oo As Object
        Dim sRutaLogo As String
        Dim sTitulo As String
    
        strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
        sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\rptCostoServicioPostTejeduriaAnoMes.XLT"
        oo.Visible = True
        oo.DisplayAlerts = False
        sTitulo = "[ almacén : " & UCase(Trim(cboAlmacen.Text)) & " ] [ año : " & txtAno & " ] [ mes : " & txtmes & " ]"
        oo.Run "reporte", sRutaLogo, oRs, sTitulo
        Set oo = Nothing
    Else
        MsgBox "No se han encontrado datos para la impresión...", vbExclamation, "Impresion"
    End If
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtmes.SetFocus
        SelectionText Me.txtmes
    End If
End Sub

Private Sub txtmes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtmes = Format(Me.txtmes, "00")
        Me.FunctButt3.SetFocus
    End If
End Sub


