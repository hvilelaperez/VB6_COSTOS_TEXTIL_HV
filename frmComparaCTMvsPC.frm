VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmComparaCTMvsPC 
   ClientHeight    =   2700
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5640
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   2700
   ScaleWidth      =   5640
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   4020
      TabIndex        =   7
      Top             =   2100
      Width           =   1515
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   4020
      TabIndex        =   6
      Top             =   1530
      Width           =   1515
   End
   Begin MSComCtl2.DTPicker dtpAnoMes 
      Height          =   375
      Left            =   1200
      TabIndex        =   0
      Top             =   1140
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "MMM yyyy"
      Format          =   57344003
      CurrentDate     =   37887
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1155
      Left            =   120
      TabIndex        =   3
      Top             =   1440
      Width           =   3765
      Begin VB.OptionButton optOpcion 
         Caption         =   "Sólo Producción Interna"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   5
         Top             =   390
         Width           =   2685
      End
      Begin VB.OptionButton optOpcion 
         Caption         =   "Sólo Producción Externa"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   4
         Top             =   690
         Width           =   2715
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   120
      X2              =   5520
      Y1              =   810
      Y2              =   810
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Mes / Año"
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
      TabIndex        =   2
      Top             =   1200
      Width           =   990
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Comparación Costo Por Tejeduría Mensual Vs Precio/Costo"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   120
      TabIndex        =   1
      Top             =   105
      Width           =   5415
   End
End
Attribute VB_Name = "frmComparaCTMvsPC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSQL As String
Private iIndice As Integer

Private Sub optOpcion_Click(Index As Integer)
    iIndice = Index
End Sub

Private Sub cmdImprimir_Click()
Dim oo As Object
    Dim oRs As New Recordset
    Dim sRutaLogo As String
    Dim sTitulo As String
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    strSQL = "exec Costos_Muestra_Produccion_Tejduria_Mensual_MP_Servicios '" & Format(dtpAnoMes.Value, "YYYY") & "', '" & Right("00" & Format(dtpAnoMes.Value, "MM"), 2) & "', '" & CStr(iIndice + 1) & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    
    Set oo = CreateObject("excel.application")
        
    oo.Workbooks.Open vRuta & "\rptComparaCTMvsPC.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    sTitulo = "[ " & Format(dtpAnoMes.Value, "MMMM yyyy") & " ] - [ " & optOpcion(iIndice).Caption & " ]"
    oo.Run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    Exit Sub

Errox:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Form_Load()
    dtpAnoMes.Value = Date
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub


