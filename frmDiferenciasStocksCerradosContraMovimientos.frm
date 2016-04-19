VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDiferenciasStocksCerradosContraMovimientos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "COSTOS : Diferencia entre Stocks Cerrados Vs Movimientos"
   ClientHeight    =   795
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6270
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   795
   ScaleWidth      =   6270
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   825
      Left            =   30
      TabIndex        =   0
      Top             =   -60
      Width           =   6225
      Begin VB.CommandButton cmdImprimir 
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   3930
         TabIndex        =   2
         Top             =   240
         Width           =   1065
      End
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
         Height          =   405
         Left            =   5010
         TabIndex        =   1
         Top             =   240
         Width           =   1065
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   315
         Left            =   1020
         TabIndex        =   3
         Top             =   270
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "yyyy MMMM"
         Format          =   16908291
         CurrentDate     =   40201
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "AÑO / MES"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   120
         TabIndex        =   4
         Top             =   330
         Width           =   825
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   840
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmDiferenciasStocksCerradosContraMovimientos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSQL As String

Private Sub Form_Load()
    dtpAnoMes.Value = Date
End Sub

Private Sub cmdImprimir_Click()
    On Error GoTo SALTO_ERROR

    Dim sFile As String
    
    Dim oo As Object
    Dim sRutaLogo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cConnect)
    
    Dim sAno As String
    Dim sMes As String
    
    sAno = CStr(Year(dtpAnoMes.Value))
    sMes = Right("00" & CStr(Month(dtpAnoMes.Value)), 2)
    
    Dim oRsAVIOS As Recordset
    Dim oRsHC As Recordset
    Dim oRsTC As Recordset
    Dim oRsTT As Recordset
    
    strSQL = "EXEC COSTOS_ENCUENTRA_DIFERENCIAS_STOCKS_AVIOS '" & sAno & "', '" & sMes & "'"
    Set oRsAVIOS = CargarRecordSetDesconectado(strSQL, cConnect)
    
    strSQL = "EXEC COSTOS_ENCUENTRA_DIFERENCIAS_STOCKS_HILOS_CRUDOS '04', '" & sAno & "', '" & sMes & "'"
    Set oRsHC = CargarRecordSetDesconectado(strSQL, cConnect)
    
    strSQL = "EXEC COSTOS_ENCUENTRA_DIFERENCIAS_STOCKS_TELA_cruda '06', '" & sAno & "', '" & sMes & "'"
    Set oRsTC = CargarRecordSetDesconectado(strSQL, cConnect)
    
    strSQL = "EXEC COSTOS_ENCUENTRA_DIFERENCIAS_STOCKS_TELA_TENIDA '01', '" & sAno & "', '" & sMes & "'"
    Set oRsTT = CargarRecordSetDesconectado(strSQL, cConnect)
    
    sFile = vRuta & "\rptDiferenciaStocksCerradosVsMovimientos.XLT"
    oo.Workbooks.Open sFile
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "reporte", sRutaLogo, sAno, MonthName(Month(dtpAnoMes.Value)), oRsAVIOS, oRsHC, oRsTC, oRsTT
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub
