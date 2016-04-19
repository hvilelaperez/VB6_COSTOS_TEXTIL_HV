VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmVentasDespachosTejeduriaAnoMes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ventas Despachos Tejeduría Año-Mes"
   ClientHeight    =   3150
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3900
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
   ScaleHeight     =   3150
   ScaleWidth      =   3900
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1980
      TabIndex        =   6
      Top             =   2730
      Width           =   1125
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   840
      TabIndex        =   5
      Top             =   2730
      Width           =   1125
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2685
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   3795
      Begin VB.OptionButton optOPCION 
         Caption         =   "InkaDesigns Solo Serv. Externo"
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
         Index           =   5
         Left            =   120
         TabIndex        =   12
         Top             =   2250
         Width           =   2955
      End
      Begin VB.OptionButton optOPCION 
         Caption         =   "InkaDesigns Solo Prod. Propia"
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
         Index           =   4
         Left            =   120
         TabIndex        =   11
         Top             =   1968
         Width           =   3045
      End
      Begin VB.OptionButton optOPCION 
         Caption         =   "Hialpesa Solo Serv. Externo"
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
         Index           =   3
         Left            =   120
         TabIndex        =   10
         Top             =   1686
         Width           =   2655
      End
      Begin VB.OptionButton optOPCION 
         Caption         =   "Hialpesa Solo Prod. Propia"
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
         Index           =   2
         Left            =   120
         TabIndex        =   9
         Top             =   1404
         Width           =   2505
      End
      Begin VB.TextBox txtAno 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   570
         TabIndex        =   1
         Top             =   233
         Width           =   765
      End
      Begin VB.TextBox txtMes 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2160
         MaxLength       =   2
         TabIndex        =   2
         Top             =   233
         Width           =   525
      End
      Begin VB.OptionButton optOPCION 
         Caption         =   "Clientes"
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
         Index           =   0
         Left            =   120
         TabIndex        =   4
         Top             =   840
         Width           =   1095
      End
      Begin VB.OptionButton optOPCION 
         Caption         =   "Comparacion costos vs cotizado"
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
         Index           =   1
         Left            =   120
         TabIndex        =   3
         Top             =   1122
         Value           =   -1  'True
         Width           =   3075
      End
      Begin VB.Line Line1 
         X1              =   120
         X2              =   3540
         Y1              =   600
         Y2              =   600
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año"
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
         Left            =   120
         TabIndex        =   8
         Top             =   270
         Width           =   330
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Mes"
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
         Left            =   1560
         TabIndex        =   7
         Top             =   270
         Width           =   360
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   30
      Top             =   780
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmVentasDespachosTejeduriaAnoMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSQL As String
Private iOpcion As Integer

Private Sub Form_Load()
    txtAno = Year(Date)
    txtMes = Right("00" & CStr(Month(Date)), 2)
    iOpcion = 0
    SelectionText Me.txtAno
End Sub

Private Sub optOPCION_Click(Index As Integer)
    iOpcion = Index
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtMes.SetFocus
        SelectionText Me.txtMes
    End If
End Sub

Private Sub txtmes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtMes = Format(Me.txtMes, "00")
        cmdAceptar.SetFocus
    End If
End Sub

Private Sub cmdAceptar_Click()
    Select Case iOpcion
        Case 0: Call Reporte01
        Case Else: Call Reporte02
    End Select
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub


'******************************************************************************************************************************************************************************************************************************************
'==> PROCEDIMIENTOS
'******************************************************************************************************************************************************************************************************************************************
Private Sub Reporte01()

End Sub

Private Sub Reporte02()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    
    If optOPCION(1).Value Then
        strSQL = "EXEC COSTOS_TELA_CRUDA_ENVIADA_EXPORTACION_ANO_MES_COSTOS_PROMEDIOS_CLIENTE '" & txtAno & "', '" & txtMes & "'"
        'TOTAL
        'EXEC COSTOS_TELA_CRUDA_ENVIADA_EXPORTACION_ANO_MES_COSTOS_PROMEDIOS_CLIENTE '2009','05','D','','',''
    End If
    If optOPCION(2).Value Then
        strSQL = "EXEC COSTOS_TELA_CRUDA_ENVIADA_EXPORTACION_ANO_MES_COSTOS_PROMEDIOS_CLIENTE '" & txtAno & "', '" & txtMes & "','D','','P','H'"
        'HIALPESA  CONFECCIONES PROPIA
        'EXEC COSTOS_TELA_CRUDA_ENVIADA_EXPORTACION_ANO_MES_COSTOS_PROMEDIOS_CLIENTE '2009','05','D','','P','H'
    End If
    If optOPCION(3).Value Then
        strSQL = "EXEC COSTOS_TELA_CRUDA_ENVIADA_EXPORTACION_ANO_MES_COSTOS_PROMEDIOS_CLIENTE '" & txtAno & "', '" & txtMes & "','D','','S','H'"
        'HIALPESA SERVICIOS
        'EXEC COSTOS_TELA_CRUDA_ENVIADA_EXPORTACION_ANO_MES_COSTOS_PROMEDIOS_CLIENTE '2009','05','D','','S','H'
    End If
    If optOPCION(4).Value Then
        strSQL = "EXEC COSTOS_TELA_CRUDA_ENVIADA_EXPORTACION_ANO_MES_COSTOS_PROMEDIOS_CLIENTE '" & txtAno & "', '" & txtMes & "','D','','P','I'"
        'INKADEISGNS PROPIA
        'EXEC COSTOS_TELA_CRUDA_ENVIADA_EXPORTACION_ANO_MES_COSTOS_PROMEDIOS_CLIENTE '2009','05','D','','P','I'
    End If
    If optOPCION(5).Value Then
        strSQL = "EXEC COSTOS_TELA_CRUDA_ENVIADA_EXPORTACION_ANO_MES_COSTOS_PROMEDIOS_CLIENTE '" & txtAno & "', '" & txtMes & "','D','','S','I'"
        'INKADESIGNS SERVICIOS
        'EXEC COSTOS_TELA_CRUDA_ENVIADA_EXPORTACION_ANO_MES_COSTOS_PROMEDIOS_CLIENTE '2009','05','D','','S','I'
    End If
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sOpcion As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptVentasDespachosTejeduriaAnoMes_02.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    sOpcion = UCase(optOPCION(iOpcion).Caption)
    oo.Run "reporte", sRutaLogo, oRs, sOpcion
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

