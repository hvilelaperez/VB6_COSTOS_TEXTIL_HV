VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmResumenMenPlanillaHilCC 
   Caption         =   "Resumen Mensual Planilla Hilanderia"
   ClientHeight    =   2010
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6870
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
   ScaleHeight     =   2010
   ScaleWidth      =   6870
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
      Height          =   435
      Left            =   5580
      TabIndex        =   3
      Top             =   1500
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
      Left            =   5580
      TabIndex        =   2
      Top             =   1050
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   120
      TabIndex        =   5
      Top             =   960
      Width           =   5325
      Begin VB.OptionButton optOpciones 
         Caption         =   "Empleados"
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
         Left            =   3360
         TabIndex        =   1
         Top             =   450
         Width           =   1305
      End
      Begin VB.OptionButton optOpciones 
         Caption         =   "Obreros"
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
         Left            =   2190
         TabIndex        =   0
         Top             =   450
         Width           =   1305
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   330
         Left            =   150
         TabIndex        =   7
         Top             =   390
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MMMMMMMM yyyy"
         Format          =   57278467
         CurrentDate     =   37887
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "MES / AÑO"
         Height          =   195
         Left            =   150
         TabIndex        =   6
         Top             =   180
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
      Caption         =   "RESUMEN MENSUAL PLANILLA HILANDERIA POR CENTRO DE COSTO / ESTABLECIMIENTO"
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
      Left            =   0
      TabIndex        =   4
      Top             =   150
      Width           =   6795
   End
End
Attribute VB_Name = "frmResumenMenPlanillaHilCC"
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
    Dim sTitulo As String
    Dim sOpcion As String
        
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo,'') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
        
    sOpcion = IIf(optOpciones(0).Value = True, "O", "E")
    strSQL = "exec COSTOS_DETALLE_HILANDERIA_MENSUAL_ESTABLECIMIENTO '" & Format(dtpAnoMes.Value, "YYYY") & "', '" & Right("00" & Format(dtpAnoMes.Value, "MM"), 2) & "', '" & sOpcion & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Set oo = CreateObject("excel.application")
        
    oo.Workbooks.Open vRuta & "\rptResumenMensualPlanillaHILCCESTA.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    sTitulo = "[ " & Format(dtpAnoMes.Value, "MMMM") & Space(2) & Format(dtpAnoMes.Value, "YYYY") & " ] - "
    sTitulo = sTitulo & "[ " & IIf(optOpciones(0).Value = True, "OBREROS", "EMPLEADOS") & " ]"

    oo.Run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    Exit Sub

Errox:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

