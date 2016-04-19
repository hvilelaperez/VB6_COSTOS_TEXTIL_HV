VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmCostoProduccion 
   Caption         =   "Costos Por Proceso Tintoreria"
   ClientHeight    =   6195
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10035
   LinkTopic       =   "Form1"
   ScaleHeight     =   6195
   ScaleWidth      =   10035
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdBuscar 
      Caption         =   "Buscar"
      Height          =   495
      Left            =   8520
      TabIndex        =   13
      Top             =   480
      Width           =   1125
   End
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   8055
      Begin VB.Frame frm3 
         Height          =   975
         Left            =   2640
         TabIndex        =   9
         Top             =   240
         Visible         =   0   'False
         Width           =   3615
         Begin VB.TextBox txtOT 
            Height          =   285
            Left            =   1440
            TabIndex        =   10
            Top             =   360
            Width           =   735
         End
         Begin VB.Label Label4 
            Caption         =   "OT"
            Height          =   255
            Left            =   1080
            TabIndex        =   11
            Top             =   360
            Width           =   495
         End
      End
      Begin VB.Frame frm2 
         Height          =   975
         Left            =   2640
         TabIndex        =   6
         Top             =   240
         Visible         =   0   'False
         Width           =   3615
         Begin VB.TextBox txtAno 
            Height          =   285
            Left            =   1680
            MaxLength       =   4
            TabIndex        =   7
            Top             =   360
            Width           =   855
         End
         Begin VB.Label Label2 
            Caption         =   "Año :"
            Height          =   255
            Left            =   960
            TabIndex        =   8
            Top             =   360
            Width           =   735
         End
      End
      Begin VB.Frame frm1 
         Height          =   975
         Left            =   2640
         TabIndex        =   4
         Top             =   240
         Width           =   3615
         Begin MSComCtl2.DTPicker dtpAnoMes 
            Height          =   285
            Left            =   840
            TabIndex        =   5
            Top             =   360
            Width           =   1755
            _ExtentX        =   3096
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MMMM yyyy"
            Format          =   17235971
            CurrentDate     =   39948
         End
      End
      Begin VB.OptionButton opt3 
         Caption         =   "Año"
         Height          =   195
         Left            =   120
         TabIndex        =   3
         Top             =   960
         Width           =   1245
      End
      Begin VB.OptionButton opt2 
         Caption         =   "Partida"
         Height          =   195
         Left            =   120
         TabIndex        =   2
         Top             =   600
         Width           =   1245
      End
      Begin VB.OptionButton opt1 
         Caption         =   "Año / Mes : "
         Height          =   195
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   1245
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3945
      Left            =   120
      TabIndex        =   12
      Top             =   1560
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
      ImagePicture1   =   "FrmCostoProduccion.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmCostoProduccion.frx":0352
      Column(2)       =   "FrmCostoProduccion.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmCostoProduccion.frx":04BE
      FormatStyle(2)  =   "FrmCostoProduccion.frx":05F6
      FormatStyle(3)  =   "FrmCostoProduccion.frx":06A6
      FormatStyle(4)  =   "FrmCostoProduccion.frx":075A
      FormatStyle(5)  =   "FrmCostoProduccion.frx":0832
      FormatStyle(6)  =   "FrmCostoProduccion.frx":08EA
      FormatStyle(7)  =   "FrmCostoProduccion.frx":09CA
      FormatStyle(8)  =   "FrmCostoProduccion.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmCostoProduccion.frx":12CE
      PrinterProperties=   "FrmCostoProduccion.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   480
      Left            =   7020
      TabIndex        =   14
      Top             =   5640
      Width           =   2940
      _ExtentX        =   5186
      _ExtentY        =   847
      Custom          =   $"FrmCostoProduccion.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1450
      ControlHeigth   =   450
      ControlSeparator=   0
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   960
      Top             =   5760
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmCostoProduccion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Codigo As String
Public Descripcion As String
Public tipoAdd As String

Dim strSql As String, lvCod_Area As String, lvAno As String, lvMes As String

Private Sub cmdBuscar_Click()


If opt1.Value = True Then
    strSql = "costos_ver_Tintoreria_Resumen_Procesos_Prorateo '" & dtpAnoMes.Year & "','" & Format(dtpAnoMes.Month, "00") & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    CONFIGURA_GRID1
ElseIf opt2.Value = True Then
    strSql = "costos_tintoreria_muestra_conceptos_procesos_partidas '2','" & txtOT.Text & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    CONFIGURA_GRID2

Else
    strSql = "costos_ver_Tintoreria_Resumen_Procesos_Prorateo_anual '" & txtAno.Text & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    CONFIGURA_GRID3

End If

End Sub
Private Sub CONFIGURA_GRID3()

GridEX1.Columns("Proceso").Width = 1500
GridEX1.Columns("Proceso").Caption = "Proceso"
GridEX1.Columns("Aspecto").Width = 1000
GridEX1.Columns("Aspecto").Caption = "Aspecto"
GridEX1.Columns("Ene").Width = 1000
GridEX1.Columns("Feb").Width = 1000
GridEX1.Columns("Mar").Width = 1000
GridEX1.Columns("Abr").Width = 1000
GridEX1.Columns("May").Width = 1000
GridEX1.Columns("Jun").Width = 1000
GridEX1.Columns("Jul").Width = 1000
GridEX1.Columns("Ago").Width = 1000
GridEX1.Columns("Seti").Width = 1000
GridEX1.Columns("Oct").Width = 1000
GridEX1.Columns("Nov").Width = 1000
GridEX1.Columns("Dic").Width = 1000
GridEX1.Columns("Total").Width = 1200
GridEX1.Columns("Tipo").Width = 0

End Sub

Private Sub CONFIGURA_GRID2()

GridEX1.Columns("Partida").Width = 1500
GridEX1.Columns("Partida").Caption = "Partida"
GridEX1.Columns("Tela").Width = 2000
GridEX1.Columns("Tela").Caption = "Tela"
GridEX1.Columns("Cod_Comb").Width = 1000
GridEX1.Columns("Cod_Comb").Caption = "Comb"
GridEX1.Columns("Color").Width = 1000
GridEX1.Columns("Color").Caption = "Color"
GridEX1.Columns("Concepto").Width = 1000
GridEX1.Columns("Concepto").Caption = "Concepto"
GridEX1.Columns("Proceso").Width = 1000
GridEX1.Columns("Proceso").Caption = "Proceso"
GridEX1.Columns("Imp_Soles").Width = 1000
GridEX1.Columns("Imp_Soles").Caption = "Soles"
GridEX1.Columns("Imp_DOlares").Width = 1000
GridEX1.Columns("Imp_DOlares").Caption = "Dolares"
GridEX1.Columns("Kilos").Width = 1000
GridEX1.Columns("Kilos").Caption = "Kilos"
GridEX1.Columns("Minutos_Prorateo").Width = 1500
GridEX1.Columns("Minutos_Prorateo").Caption = "MinutosProrateo"
GridEX1.Columns("Kilos_Maquina_Proceso").Width = 1500
GridEX1.Columns("Kilos_Maquina_Proceso").Caption = "KilosMaquinaProceso"
GridEX1.Columns("Ano").Width = 700
GridEX1.Columns("Ano").Caption = "Ano"
GridEX1.Columns("Mes").Width = 700
GridEX1.Columns("Mes").Caption = "Mes"
End Sub


Private Sub CONFIGURA_GRID1()

GridEX1.Columns("Cod_Proceso_Tinto").Width = 1500
GridEX1.Columns("Cod_Proceso_Tinto").Caption = "ProcesoTinto"
GridEX1.Columns("Descripcion").Width = 2000
GridEX1.Columns("Descripcion").Caption = "Descripcion"
GridEX1.Columns("Kilos").Width = 1000
GridEX1.Columns("Kilos").Caption = "Kilos"
GridEX1.Columns("Minutos_Proceso").Width = 1500
GridEX1.Columns("Minutos_Proceso").Caption = "MinutosProceso"
GridEX1.Columns("Soles").Width = 1000
GridEX1.Columns("Soles").Caption = "Soles"
GridEX1.Columns("Dolares").Width = 1000
GridEX1.Columns("Dolares").Caption = "Dolares"

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub


Sub Reporte()
    Dim oRs As New Recordset
    Dim sPeriodo As String
    Dim sTitulo As String, RRUTA As String
    
    
    On Error GoTo SALTO_ERROR
    
    If opt2.Value = True Then
        strSql = "costos_tintoreria_muestra_conceptos_procesos_partidas '2','" & txtOT.Text & "'"
        sTitulo = "Partida: " & txtOT.Text
        RRUTA = "\RptCostosProcesosTinto2.XLT"
    ElseIf opt1.Value = True Then
        sTitulo = "Año - Mes: " & dtpAnoMes.Year & " / " & Format(dtpAnoMes.Month, "00")
        strSql = "costos_ver_Tintoreria_Resumen_Procesos_Prorateo '" & dtpAnoMes.Year & "','" & Format(dtpAnoMes.Month, "00") & "'"
        RRUTA = "\RptCostosProcesosTinto.XLT"
    ElseIf opt3.Value = True Then
        sTitulo = "Año: " & txtAno.Text
        strSql = "costos_ver_Tintoreria_Resumen_Procesos_Prorateo_anual '" & txtAno.Text & "'"
        RRUTA = "\RptCostosProcesosTinto3.XLT"
    End If
 
 
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos bajo los" & vbNewLine & "criterios indicados......", vbExclamation
        Exit Sub
    End If
    Dim oo As Object
    Dim sRutaLogo As String

    Set oo = CreateObject("excel.application")
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    oo.Workbooks.Open vRuta & RRUTA
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    
    Exit Sub
SALTO_ERROR:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
    

End Sub

Private Sub opt1_Click()
frm1.Visible = True
frm2.Visible = False
frm3.Visible = False
dtpAnoMes.SetFocus
End Sub

Private Sub opt2_Click()
frm1.Visible = False
frm2.Visible = False
frm3.Visible = True
txtOT.SetFocus
End Sub

Private Sub opt3_Click()
frm1.Visible = False
frm2.Visible = True
frm3.Visible = False
txtAno.SetFocus
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        cmdBuscar.SetFocus
    End If

End Sub

Private Sub txtOT_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Me.txtOT = Format(Me.txtOT, "00000")
        cmdBuscar.SetFocus
    End If

End Sub
