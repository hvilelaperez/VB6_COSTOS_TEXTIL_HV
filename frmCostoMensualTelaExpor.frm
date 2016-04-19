VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmCostoMensualTelaExpor 
   Caption         =   "Costos Mensuales Telas Exportacion"
   ClientHeight    =   5385
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9915
   LinkTopic       =   "Form1"
   ScaleHeight     =   5385
   ScaleWidth      =   9915
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkSinCotizado 
      Caption         =   "Sólo sin cotizado"
      Height          =   195
      Left            =   3480
      TabIndex        =   12
      Top             =   530
      Width           =   4575
   End
   Begin VB.Frame fraActualiza 
      Caption         =   "Actualizar Cotizado Telas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1425
      Left            =   3120
      TabIndex        =   8
      Top             =   1800
      Visible         =   0   'False
      Width           =   2925
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   480
         Left            =   300
         TabIndex        =   11
         Top             =   750
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   847
         Custom          =   $"frmCostoMensualTelaExpor.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   450
         ControlSeparator=   0
      End
      Begin VB.TextBox txtCostoKG 
         Height          =   285
         Left            =   1290
         TabIndex        =   10
         Top             =   300
         Width           =   1335
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Cotizado KG :"
         Height          =   195
         Left            =   180
         TabIndex        =   9
         Top             =   330
         Width           =   975
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   480
      Left            =   2910
      TabIndex        =   7
      Top             =   4860
      Width           =   4395
      _ExtentX        =   7752
      _ExtentY        =   847
      Custom          =   $"frmCostoMensualTelaExpor.frx":0097
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1450
      ControlHeigth   =   450
      ControlSeparator=   0
   End
   Begin VB.CommandButton cmdBuscar 
      Caption         =   "Buscar"
      Height          =   375
      Left            =   8700
      TabIndex        =   5
      Top             =   150
      Width           =   885
   End
   Begin VB.OptionButton optInka 
      Caption         =   "Inka Designs"
      Height          =   195
      Left            =   4500
      TabIndex        =   3
      Top             =   210
      Width           =   1245
   End
   Begin VB.OptionButton optHialpesa 
      Caption         =   "Hialpesa"
      Height          =   195
      Left            =   3450
      TabIndex        =   2
      Top             =   210
      Value           =   -1  'True
      Width           =   1245
   End
   Begin MSComCtl2.DTPicker dtpAnoMes 
      Height          =   285
      Left            =   1230
      TabIndex        =   1
      Top             =   165
      Width           =   1755
      _ExtentX        =   3096
      _ExtentY        =   503
      _Version        =   393216
      CustomFormat    =   "MMMM yyyy"
      Format          =   56819715
      CurrentDate     =   39948
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3945
      Left            =   90
      TabIndex        =   6
      Top             =   900
      Width           =   9795
      _ExtentX        =   17277
      _ExtentY        =   6959
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmCostoMensualTelaExpor.frx":0195
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmCostoMensualTelaExpor.frx":04E7
      Column(2)       =   "frmCostoMensualTelaExpor.frx":05AF
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmCostoMensualTelaExpor.frx":0653
      FormatStyle(2)  =   "frmCostoMensualTelaExpor.frx":078B
      FormatStyle(3)  =   "frmCostoMensualTelaExpor.frx":083B
      FormatStyle(4)  =   "frmCostoMensualTelaExpor.frx":08EF
      FormatStyle(5)  =   "frmCostoMensualTelaExpor.frx":09C7
      FormatStyle(6)  =   "frmCostoMensualTelaExpor.frx":0A7F
      FormatStyle(7)  =   "frmCostoMensualTelaExpor.frx":0B5F
      FormatStyle(8)  =   "frmCostoMensualTelaExpor.frx":1017
      ImageCount      =   1
      ImagePicture(1) =   "frmCostoMensualTelaExpor.frx":1463
      PrinterProperties=   "frmCostoMensualTelaExpor.frx":17B5
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1140
      Top             =   3900
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "[Expresado en Dolares]"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   90
      TabIndex        =   4
      Top             =   510
      Width           =   2085
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Año : Mes :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   210
      Width           =   990
   End
End
Attribute VB_Name = "frmCostoMensualTelaExpor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdBuscar_Click()
Dim strSql As String, scampo As String

If chkSinCotizado.Value = 0 Then
    scampo = "N"

Else
    scampo = "S"
End If

If optHialpesa.Value Then
    strSql = "GERENCIAL_ANALISIS_TELA_COSTO_CLIENTE_ANO_MES '38','00001','" & dtpAnoMes.Year & "','" & Format(dtpAnoMes.Month, "00") & "','R','" & scampo & "'"
Else
    strSql = "GERENCIAL_ANALISIS_TELA_COSTO_CLIENTE_ANO_MES '38','00623','" & dtpAnoMes.Year & "','" & Format(dtpAnoMes.Month, "00") & "','R','" & scampo & "'"
End If

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
GridEX1.Columns("COD_COMB").Visible = False

End Sub

Private Sub Form_Load()
    Me.FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    dtpAnoMes.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "ACTCOTTEL"
    GridEX1.Enabled = False
    fraActualiza.Visible = True
    txtCostoKG.Text = GridEX1.Value(GridEX1.Columns("Cotizado_Kg").Index)
    txtCostoKG.SetFocus
Case "SALIR"
    Unload Me
End Select
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
Dim strSql As String
Dim sEmpresa As String

If optHialpesa.Value Then
    strSql = "GERENCIAL_ANALISIS_TELA_COSTO_CLIENTE_ANO_MES '38','00001','" & dtpAnoMes.Year & "','" & Format(dtpAnoMes.Month, "00") & "','R'"
    sEmpresa = "HIALPESA"
Else
    strSql = "GERENCIAL_ANALISIS_TELA_COSTO_CLIENTE_ANO_MES '38','00623','" & dtpAnoMes.Year & "','" & Format(dtpAnoMes.Month, "00") & "','R'"
    sEmpresa = "INKADESIGNS"
End If
    
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptCostosMensualesTelasExportacion.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False

    Dim adoRs As New ADODB.Recordset
    Set adoRs = CargarRecordSetDesconectado(strSql, cCONNECT)

    oo.Run "reporte", adoRs, dtpAnoMes.Year & " - " & Format(dtpAnoMes.Month, "00"), sEmpresa
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
Dim sSql As String
    sSql = "exec costos_actualiza_COSTOS_COTIZADO_TELAS_OP '" & GridEX1.Value(GridEX1.Columns("OP").Index) & "'," & GridEX1.Value(GridEX1.Columns("Cod_Tela").Index) & ",'" & GridEX1.Value(GridEX1.Columns("COD_COMB").Index) & "'," & txtCostoKG.Text
    ExecuteCommandSQL cCONNECT, sSql
    GridEX1.Enabled = True
    fraActualiza.Visible = False
    txtCostoKG.Text = "0"
    MsgBox "Se actualizo correctamente los datos.", vbInformation, "Mensaje del Sistema"
    cmdBuscar_Click
Case "CANCELAR"
    GridEX1.Enabled = True
    fraActualiza.Visible = False
    txtCostoKG.Text = "0"
End Select
End Sub


