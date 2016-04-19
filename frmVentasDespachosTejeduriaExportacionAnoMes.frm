VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmVentasDespachosTejeduriaExportacionAnoMes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ventas Despachos Tintorería Exportación Año-Mes"
   ClientHeight    =   2370
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9465
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2370
   ScaleWidth      =   9465
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt fnbOPeracion 
      Height          =   465
      Left            =   0
      TabIndex        =   17
      Top             =   1920
      Width           =   3045
      _ExtentX        =   5371
      _ExtentY        =   820
      Custom          =   $"frmVentasDespachosTejeduriaExportacionAnoMes.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   3000
      ControlHeigth   =   440
      ControlSeparator=   110
   End
   Begin VB.CommandButton cmdAceptar 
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
      Left            =   7080
      TabIndex        =   3
      Top             =   1950
      Width           =   1185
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
      Left            =   8280
      TabIndex        =   4
      Top             =   1950
      Width           =   1185
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2025
      Left            =   0
      TabIndex        =   5
      Top             =   -90
      Width           =   9465
      Begin VB.CheckBox chkDetalle 
         Caption         =   "DETALLE"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   120
         TabIndex        =   16
         Top             =   870
         Width           =   1155
      End
      Begin VB.Frame Frame2 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   825
         Left            =   120
         TabIndex        =   9
         Top             =   960
         Width           =   9105
         Begin VB.TextBox txtCod_OrdPro 
            Alignment       =   1  'Right Justify
            BackColor       =   &H8000000F&
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   150
            TabIndex        =   13
            Top             =   360
            Width           =   1185
         End
         Begin VB.CommandButton cmdBusTela 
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
            Height          =   320
            Left            =   2430
            TabIndex        =   12
            Tag             =   "..."
            Top             =   360
            Width           =   300
         End
         Begin VB.TextBox txtDes_Tela 
            BackColor       =   &H8000000F&
            Height          =   330
            Left            =   2745
            TabIndex        =   11
            Top             =   360
            Width           =   6150
         End
         Begin VB.TextBox txtCod_Tela 
            BackColor       =   &H8000000F&
            Height          =   330
            Left            =   1410
            MaxLength       =   8
            TabIndex        =   10
            Top             =   360
            Width           =   1005
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "TELA"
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
            Left            =   1410
            TabIndex        =   15
            Top             =   180
            Width           =   390
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "OP"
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
            Left            =   150
            TabIndex        =   14
            Top             =   180
            Width           =   225
         End
      End
      Begin VB.CheckBox chkSoloCotizadoCompleto 
         Caption         =   "SOLO COTIZADO COMPLETO"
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
         Left            =   6810
         TabIndex        =   2
         Top             =   390
         Width           =   2445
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
         Left            =   1800
         MaxLength       =   2
         TabIndex        =   1
         Top             =   270
         Width           =   525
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
         Left            =   510
         TabIndex        =   0
         Top             =   270
         Width           =   765
      End
      Begin VB.Label Label1 
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Height          =   75
         Left            =   120
         TabIndex        =   8
         Top             =   690
         Width           =   9135
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "MES"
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
         Left            =   1470
         TabIndex        =   7
         Top             =   390
         Width           =   300
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "AÑO"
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
         TabIndex        =   6
         Top             =   390
         Width           =   345
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   1980
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmVentasDespachosTejeduriaExportacionAnoMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public CODIGO As String
Public DESCRIPCION As String

Private strSql As String
Private blSW_Detalle As Boolean



Private Sub chkDetalle_Click()
    Select Case chkDetalle.Value
        Case 1
            Txtcod_OrdPro.Text = "": txtCod_Tela.Text = "": TxtDes_Tela.Text = ""
            Txtcod_OrdPro.BackColor = vbWhite: txtCod_Tela.BackColor = vbWhite: TxtDes_Tela.BackColor = vbWhite
            Txtcod_OrdPro.Enabled = True: txtCod_Tela.Enabled = True: TxtDes_Tela.Enabled = True
            Txtcod_OrdPro.SetFocus
            
        Case 0
            Txtcod_OrdPro.BackColor = &H8000000F: txtCod_Tela.BackColor = &H8000000F: TxtDes_Tela.BackColor = &H8000000F
            Txtcod_OrdPro.Enabled = False: txtCod_Tela.Enabled = False: TxtDes_Tela.Enabled = False
    End Select
End Sub

Private Sub fnbOPeracion_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo lblError
Dim strSql As String
    strSql = "EXEC COSTOS_GENERA_PRECIOS_TRANSFERENCIA_TEXTIL '" & txtAno.Text & "','" & txtMes.Text & "'"
    Call ExecuteCommandSQL(cCONNECT, strSql)
    MsgBox "Proceso correctamente realizado!", vbInformation, "Mensaje del Sistema"
Exit Sub
lblError:
    MsgBox err.Description, vbCritical, "Mensaje del Sistema"
End Sub

Private Sub Form_Load()
    blSW_Detalle = False
    txtAno = Year(Date)
    txtMes = Right("00" & CStr(Month(Date)), 2)
    SelectionText Me.txtAno
End Sub



'******************************************************************************************************************************************************************************************************************************************
'==> PARAMETROS IMPRESION AÑO MES (CHECK)
'******************************************************************************************************************************************************************************************************************************************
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

'******************************************************************************************************************************************************************************************************************************************
'==> PARAMETRO PARA IMPRESION DETALLE
'******************************************************************************************************************************************************************************************************************************************
Private Sub txtCod_OrdPro_GotFocus()
    SelectionText Txtcod_OrdPro
End Sub

Private Sub txtCod_OrdPro_KeyPress(KeyAscii As Integer)
    Dim oRs As ADODB.Recordset
    If KeyAscii = 13 Then
        Txtcod_OrdPro.Text = Format(Txtcod_OrdPro, "00000")
        strSql = "SELECT Cod_EstCli, Cod_PurOrd, Fec_DespachoAct FROM ES_ORDPRO " & _
                 "WHERE Cod_OrdPro = '" & Txtcod_OrdPro & "'"
        
        Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
        If oRs.RecordCount = 0 Then
            MsgBox "La OP Nª" & Txtcod_OrdPro.Text & " no existe, ingrese un número válido para la impresión......", vbExclamation, Me.Caption
            Txtcod_OrdPro.SetFocus
        Else
            txtCod_Tela.SetFocus
        End If
    End If
End Sub

Private Sub txtCod_Tela_GotFocus()
    SelectionText txtCod_Tela
End Sub

Private Sub txtCod_Tela_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_Tela.Text) = "" Then
            MsgBox "Ingrese el código de la tela......", vbExclamation, Me.Caption
            txtCod_Tela.SetFocus
        Else
            txtCod_Tela.Text = UCase(CompletaCodigo(Trim(txtCod_Tela.Text), 8, 2))
            strSql = "SELECT Des_Tela FROM TX_TELA WHERE Cod_Tela='" & txtCod_Tela.Text & "'"
            TxtDes_Tela.Text = UCase(DevuelveCampo(strSql, cCONNECT))
            cmdAceptar.SetFocus
        End If
    End If
End Sub

Private Sub cmdBusTela_Click()
    If Trim(txtCod_Tela.Text) <> "" Then
        strSql = "SELECT Cod_Tela as Código, Des_Tela as Descripción FROM TX_TELA WHERE Cod_Tela='" & txtCod_Tela.Text & "'"
    Else
        strSql = "SELECT Cod_Tela as Código, Des_Tela as Descripción FROM TX_TELA WHERE Des_Tela LIKE '" & Trim(TxtDes_Tela.Text) & "%'"
    End If
    
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = strSql
    oTipo.Cargar_Datos
    oTipo.Show 1
    If CODIGO <> "" Then
        txtCod_Tela.Text = CODIGO
        TxtDes_Tela.Text = DESCRIPCION
        cmdAceptar.SetFocus
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub

Private Sub txtdes_tela_GotFocus()
    SelectionText TxtDes_Tela
End Sub

Private Sub txtdes_tela_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(TxtDes_Tela.Text) = "" Then
             MsgBox "Ingrese la descripción de la tela......", vbExclamation, Me.Caption
             TxtDes_Tela.SetFocus
        Else
            cmdBusTela_Click
        End If
    End If
End Sub

'******************************************************************************************************************************************************************************************************************************************
'==> BOTONES
'******************************************************************************************************************************************************************************************************************************************
Private Sub cmdAceptar_Click()
    Select Case chkDetalle.Value
        Case 0: Call Reporte02
        Case 1: Call Reporte03
    End Select
End Sub

Private Sub CmdCancelar_Click()
   Unload Me
End Sub


'******************************************************************************************************************************************************************************************************************************************
'==> PROCEDIMIENTOS
'******************************************************************************************************************************************************************************************************************************************
Private Sub Reporte02()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim sCHK As String
    
    sCHK = "N"
    If chkSoloCotizadoCompleto.Value = 1 Then sCHK = "S"
    strSql = "EXEC costos_muestra_telas_despachadas_confecciones_ano_mes '" & txtAno & "', '" & txtMes & "', '', 'D', '" & sCHK & "'"

    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sAnoMes As String
    
    Set oo = CreateObject("excel.application")
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptVentasDespachosTintoExportacionAnoMes_02.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    sAnoMes = txtAno.Text & "-" & txtMes.Text
    oo.Run "reporte", sRutaLogo, oRs, sAnoMes
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub Reporte03()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    
    strSql = "EXEC COSTOS_MUESTRA_TELAS_DESPACHADAS_CONFECCIONES_ANO_MES_DETALLE '" & txtAno & "', '" & txtMes & "', '" & txtCod_Tela & "', '" & Txtcod_OrdPro & "'"
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sAnoMes As String, sTela As String
    
    Set oo = CreateObject("excel.application")
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptVentasDespachosTintoExportacionAnoMes_02_Detalle.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    sTela = UCase(Trim(TxtDes_Tela)) & "   [" & UCase(Trim(txtCod_Tela)) & " ]"
    sAnoMes = txtAno.Text & "-" & txtMes.Text
    
    oo.Run "reporte", sRutaLogo, oRs, sAnoMes, sTela
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

