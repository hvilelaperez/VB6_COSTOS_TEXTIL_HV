VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmComparacionMensualPrecioVTAvsCT 
   ClientHeight    =   1980
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5445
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
   ScaleHeight     =   1980
   ScaleWidth      =   5445
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   90
      TabIndex        =   1
      Top             =   930
      Width           =   5235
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
         Height          =   435
         Left            =   3780
         TabIndex        =   5
         Top             =   360
         Width           =   1215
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
         Height          =   435
         Left            =   2460
         TabIndex        =   4
         Top             =   360
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   330
         Left            =   210
         TabIndex        =   2
         Top             =   450
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MMMMMMMM yyyy"
         Format          =   57344003
         CurrentDate     =   37887
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "MES / AÑO"
         Height          =   195
         Left            =   210
         TabIndex        =   3
         Top             =   240
         Width           =   930
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "COMPARACION MENSUAL PRECIO DE VTA vs COSTO TEÑIDO"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   90
      TabIndex        =   0
      Top             =   150
      Width           =   5295
   End
End
Attribute VB_Name = "frmComparacionMensualPrecioVTAvsCT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSQL As String

Private Sub Form_Load()
    dtpAnoMes.Value = Date
    'dtpAnoMes.SetFocus
End Sub


Private Sub cmdAceptar_Click()
    Dim oo As Object
    Dim oRs As New Recordset
    Dim sRutaLogo As String
        
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo,'') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)

    strSQL = "costos_revisa_ventas_tela_tenida_vs_costo '" & Format(dtpAnoMes.Value, "YYYY") & "', '" & Right("00" & Format(dtpAnoMes.Value, "MM"), 2) & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Set oo = CreateObject("excel.application")
        
    oo.Workbooks.Open vRuta & "\rptComparacionMensualPVvsCodtoTEÑIDO.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
        
    oo.Run "reporte", sRutaLogo, oRs
    Set oo = Nothing
    Exit Sub

Errox:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub


