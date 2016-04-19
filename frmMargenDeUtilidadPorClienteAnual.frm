VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMargenDeUtilidadPorClienteAnual 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Margen de utilidad por cliente anual"
   ClientHeight    =   810
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7050
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   810
   ScaleWidth      =   7050
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   855
      Left            =   0
      TabIndex        =   2
      Top             =   -60
      Width           =   7035
      Begin VB.TextBox txtAño 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   510
         TabIndex        =   0
         Text            =   "2009"
         Top             =   300
         Width           =   645
      End
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   3090
         TabIndex        =   1
         Top             =   300
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "yyyy / MM"
         Format          =   77529091
         CurrentDate     =   37987
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   420
         Left            =   4650
         TabIndex        =   5
         Top             =   240
         Width           =   2220
         _ExtentX        =   3916
         _ExtentY        =   741
         Custom          =   $"frmMargenDeUtilidadPorClienteAnual.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1080
         ControlHeigth   =   400
         ControlSeparator=   10
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año-Mes de Cierre"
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
         Left            =   1290
         TabIndex        =   4
         Top             =   375
         Width           =   1800
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año"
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
         Left            =   120
         TabIndex        =   3
         Top             =   375
         Width           =   375
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   7110
      Top             =   150
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmMargenDeUtilidadPorClienteAnual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSQL As String

Private Sub Form_Load()
    txtAño = Year(Date)
    txtAño.SelStart = 0:  txtAño.SelLength = Len(txtAño)
    DTAnoMes.Value = Date
End Sub

Private Sub txtAño_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then DTAnoMes.SetFocus
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(ActionName)
        Case "IMPRIMIR": Call Imprimir
        Case "SALIR": Unload Me
    End Select
End Sub

Private Sub Imprimir()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim sMes As String * 2
    
    sMes = Right("000" & CStr(Month(DTAnoMes.Value)), 2)
    strSQL = "EXEC GERENCIA_MUESTRA_RENTABILIDAD_CLIENTE_ANUAL '" & txtAño & "', '" & CStr(Year(DTAnoMes)) & " ', '" & sMes & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sAño As String, sAñoCierre As String
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    sAño = txtAño
    sAñoCierre = Format(DTAnoMes.Value, "YYYY, MMMM")
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\rptMargenUtilidadClienteAnual.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, sAño, sAñoCierre
    Set oo = Nothing
    Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


