VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmFlujoDeCajaEgresos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Flujo de Caja"
   ClientHeight    =   9060
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12690
   BeginProperty Font 
      Name            =   "Arial"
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
   ScaleHeight     =   9060
   ScaleWidth      =   12690
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1635
      Left            =   30
      TabIndex        =   0
      Top             =   -90
      Width           =   12645
      Begin VB.TextBox txtFleteAereo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1440
         TabIndex        =   17
         Top             =   1260
         Width           =   765
      End
      Begin VB.CheckBox chkSemanal 
         Caption         =   "Semanal"
         Height          =   255
         Left            =   6300
         TabIndex        =   16
         Top             =   930
         Width           =   1125
      End
      Begin VB.OptionButton optFormato 
         Caption         =   "Formato 04"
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
         Index           =   3
         Left            =   8040
         TabIndex        =   15
         Top             =   645
         Width           =   1725
      End
      Begin VB.TextBox txtSaldoInicial 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1440
         TabIndex        =   13
         Top             =   915
         Width           =   765
      End
      Begin VB.OptionButton optFormato 
         Caption         =   "Formato 03"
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
         Index           =   2
         Left            =   8040
         TabIndex        =   12
         Top             =   330
         Width           =   1725
      End
      Begin VB.OptionButton optFormato 
         Caption         =   "Formato 01"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Index           =   0
         Left            =   6240
         TabIndex        =   11
         Top             =   330
         Value           =   -1  'True
         Width           =   1725
      End
      Begin VB.OptionButton optFormato 
         Caption         =   "Formato 02"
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
         Index           =   1
         Left            =   6240
         TabIndex        =   10
         Top             =   645
         Width           =   1725
      End
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "&Buscar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   11340
         TabIndex        =   4
         Top             =   360
         Width           =   1155
      End
      Begin VB.TextBox txtNumMeses 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1440
         TabIndex        =   2
         Top             =   580
         Width           =   765
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   315
         Left            =   1440
         TabIndex        =   1
         Top             =   240
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "yyyy, MMMM"
         Format          =   58130435
         CurrentDate     =   39853
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "FLETE AEREO"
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
         Left            =   210
         TabIndex        =   18
         Top             =   1320
         Width           =   1020
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "SALDO INICIAL"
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
         Left            =   210
         TabIndex        =   14
         Top             =   982
         Width           =   1200
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "( cálculo de proyección )"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3420
         TabIndex        =   8
         Top             =   300
         Width           =   2115
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "( hacia atrás )"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3450
         TabIndex        =   7
         Top             =   630
         Width           =   1215
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "AÑO  - MES"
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
         Left            =   210
         TabIndex        =   6
         Top             =   307
         Width           =   840
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Nª DE MESES"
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
         Left            =   210
         TabIndex        =   3
         Top             =   637
         Width           =   945
      End
   End
   Begin GridEX20.GridEX grxDatos 
      Height          =   7035
      Left            =   30
      TabIndex        =   9
      Top             =   1590
      Width           =   12645
      _ExtentX        =   22304
      _ExtentY        =   12409
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      TabKeyBehavior  =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmFlujoDeCajaEgresos.frx":0000
      Column(2)       =   "frmFlujoDeCajaEgresos.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmFlujoDeCajaEgresos.frx":016C
      FormatStyle(2)  =   "frmFlujoDeCajaEgresos.frx":02A4
      FormatStyle(3)  =   "frmFlujoDeCajaEgresos.frx":0354
      FormatStyle(4)  =   "frmFlujoDeCajaEgresos.frx":0408
      FormatStyle(5)  =   "frmFlujoDeCajaEgresos.frx":04E0
      FormatStyle(6)  =   "frmFlujoDeCajaEgresos.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmFlujoDeCajaEgresos.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   420
      Left            =   9825
      TabIndex        =   5
      Top             =   8640
      Width           =   2850
      _ExtentX        =   5027
      _ExtentY        =   741
      Custom          =   $"frmFlujoDeCajaEgresos.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   400
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   30
      Top             =   8670
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmFlujoDeCajaEgresos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSQL As String
Private sFormato As String
Private iOPCION As Integer


Private Sub dtpAnoMes_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtNumMeses.SetFocus
End Sub

Private Sub Form_Load()
    Dim sSeguridad As String
        
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    FunctButt1.FunctionsUser = sSeguridad
    dtpAnoMes.Value = Date - 31
End Sub

Private Sub optFormato_Click(Index As Integer)
    iOPCION = Index
    txtSaldoInicial.Enabled = True
    Select Case Index
        Case 0, 1
            txtSaldoInicial.Enabled = False
            txtSaldoInicial.BackColor = &H8000000F
            txtSaldoInicial.Text = 0
        
            txtFleteAereo.Enabled = False
            txtFleteAereo.BackColor = &H8000000F
            txtFleteAereo.Text = 0
        Case 2, 3
            txtSaldoInicial.Enabled = True
            txtSaldoInicial.BackColor = vbWhite
            
            txtFleteAereo.Enabled = True
            txtFleteAereo.BackColor = vbWhite
            
    End Select
End Sub

Private Sub txtNumMeses_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If txtSaldoInicial.Enabled = True Then
            txtSaldoInicial.SetFocus
        Else
            cmdBuscar.SetFocus
        End If
    End If
End Sub

Private Sub txtSaldoInicial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdBuscar.SetFocus
End Sub

Private Sub cmdBuscar_Click()
    Dim sAno As String
    Dim sMes As String
    Dim sMeses As String
    Dim sSaldoInicial As String
    Dim sFleteAreo As String
    Dim sFLG_Prestamo As String
    
    sAno = CStr(Year(dtpAnoMes))
    sMes = Right("00" & CStr(Month(dtpAnoMes)), 2)
    sMeses = Trim(Val(txtNumMeses.Text))
    sSaldoInicial = Trim(Val(txtSaldoInicial.Text))
    sFleteAreo = Trim(Val(txtFleteAereo.Text))
    
    Select Case iOPCION
        Case 0:
            sFormato = "N"
            sFLG_Prestamo = "N"
        Case 1:
            sFormato = "S"
            sFLG_Prestamo = "N"
        Case 2:
            sFormato = "S"
            sFLG_Prestamo = "S"
        Case 3:
            sFormato = "S"
            sFLG_Prestamo = "I"
    End Select
    
    If chkSemanal.Value = 0 Then
        strSQL = "EXEC GERENCIA_MUESTRA_FLUJO_CAJA_GASTOS '" & sAno & "', '" & sMes & "', " & sMeses & ", NULL, '" & sFormato & "', '" & sFLG_Prestamo & "', " & sSaldoInicial & " , " & sFleteAreo
    Else
        strSQL = "EXEC GERENCIA_MUESTRA_FLUJO_CAJA_SEMANAL '" & sAno & "', '" & sMes & "', " & sMeses & ", NULL, '" & sFormato & "', '" & sFLG_Prestamo & "', " & sSaldoInicial & " , " & sFleteAreo
    End If
    
    Set grxDatos.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(ActionName)
        Case "IMPRIMIR": Imprimir
        Case "SALIR": Unload Me
    End Select
End Sub

'***************************************************************************************************************************************************************************************************
'==> PROCEDIMIENTOS LOCALES
'***************************************************************************************************************************************************************************************************

Private Sub Imprimir()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    
    
    Set oRs = grxDatos.ADORecordset
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sAnoMes As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    
    If chkSemanal.Value = 0 Then
        oo.Workbooks.Open vRuta & "\rptFlujoDeCajaEgresos.XLT"
    Else
        oo.Workbooks.Open vRuta & "\rptFlujoDeCajaEgresosSemanal.XLT"
    End If
    

    
    oo.Visible = True
    oo.DisplayAlerts = False
    sAnoMes = Format(dtpAnoMes, "yyyy, MMMM")
    oo.Run "reporte", sRutaLogo, oRs, sAnoMes, CStr(txtNumMeses), cCONNECT, sFormato
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



