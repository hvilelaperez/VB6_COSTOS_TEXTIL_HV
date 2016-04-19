VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmResumenVentasMensuales 
   Caption         =   "Resumen Mensual Salidas Tejeduria Cliente"
   ClientHeight    =   6690
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10440
   LinkTopic       =   "Form1"
   ScaleHeight     =   6690
   ScaleWidth      =   10440
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   525
      Left            =   2880
      TabIndex        =   5
      Top             =   6120
      Width           =   4470
      _ExtentX        =   7885
      _ExtentY        =   926
      Custom          =   $"FrmResumenVentasMensuales.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   500
      ControlSeparator=   110
   End
   Begin VB.Frame Ç 
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10335
      Begin VB.Frame Frame1 
         Height          =   495
         Left            =   3360
         TabIndex        =   6
         Top             =   120
         Width           =   4335
         Begin VB.OptionButton Option1 
            Caption         =   "Por Familia Tela"
            Height          =   255
            Left            =   2280
            TabIndex        =   8
            Top             =   160
            Width           =   1455
         End
         Begin VB.OptionButton OptCliente 
            Caption         =   "Por Cliente"
            Height          =   255
            Left            =   720
            TabIndex        =   7
            Top             =   160
            Value           =   -1  'True
            Width           =   1455
         End
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   8760
         TabIndex        =   1
         Top             =   135
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   1080
         TabIndex        =   2
         Top             =   285
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   23658499
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5145
      Left            =   0
      TabIndex        =   4
      Top             =   840
      Width           =   10365
      _ExtentX        =   18283
      _ExtentY        =   9075
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmResumenVentasMensuales.frx":010C
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmResumenVentasMensuales.frx":045E
      Column(2)       =   "FrmResumenVentasMensuales.frx":0526
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmResumenVentasMensuales.frx":05CA
      FormatStyle(2)  =   "FrmResumenVentasMensuales.frx":0702
      FormatStyle(3)  =   "FrmResumenVentasMensuales.frx":07B2
      FormatStyle(4)  =   "FrmResumenVentasMensuales.frx":0866
      FormatStyle(5)  =   "FrmResumenVentasMensuales.frx":093E
      FormatStyle(6)  =   "FrmResumenVentasMensuales.frx":09F6
      FormatStyle(7)  =   "FrmResumenVentasMensuales.frx":0AD6
      FormatStyle(8)  =   "FrmResumenVentasMensuales.frx":0F8E
      ImageCount      =   1
      ImagePicture(1) =   "FrmResumenVentasMensuales.frx":13DA
      PrinterProperties=   "FrmResumenVentasMensuales.frx":172C
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6480
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmResumenVentasMensuales"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub Form_Load()
DTAnoMes.Value = Date
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oparent Is Nothing Then oparent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "RESUMEN"
    Call Resumen
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Call CARGA_GRID
End Sub


Sub CARGA_GRID()
If OptCliente Then
    strSQL = "COSTOS_RESUMEN_MENSUAL_TELA_CRUDA_TEJEDURIA_DESPACHOS '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
Else
    strSQL = "COSTOS_RESUMEN_MENSUAL_TELA_CRUDA_TEJEDURIA_DESPACHOS_FAMILIA_TELA '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
End If

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

If OptCliente Then
    GridEX1.Columns("flg_clientepropio").Width = 0
    GridEX1.Columns("Origen").Width = 0
    GridEX1.Columns("nom_cliente").Width = 3100
    GridEX1.Columns("tipo").Width = 1900
    GridEX1.Columns("caracteristica").Width = 2000
End If

End Sub

Sub Reporte()
On Error GoTo errReporte
Dim oo As Object, Cadena, Periodo As String

Periodo = Year(DTAnoMes) & " - " & Format(Month(DTAnoMes), "00")

    Set oo = CreateObject("excel.application")
    If OptCliente Then
        Cadena = "COSTOS_RESUMEN_MENSUAL_TELA_CRUDA_TEJEDURIA_DESPACHOS '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        oo.Workbooks.Open vRuta & "\RptResumenMensualVentas.xlt"
    Else
        Cadena = "COSTOS_RESUMEN_MENSUAL_TELA_CRUDA_TEJEDURIA_DESPACHOS_FAMILIA_TELA '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        oo.Workbooks.Open vRuta & "\RptResumenMensualVentasFam.xlt"
    End If
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Cadena, Periodo, cCONNECT
    Set oo = Nothing

Exit Sub
errReporte:
    ErrorHandler err, "Reporte"
End Sub

Sub Resumen()
On Error GoTo errReporte
Dim oo As Object, Cadena, Periodo As String

Periodo = Year(DTAnoMes) & " - " & Format(Month(DTAnoMes), "00")
Cadena = "COSTOS_RESUMEN_MENSUAL_TELA_CRUDA_TEJEDURIA_DESPACHOS_GUIAS '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"

    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\RptResumenGuiasFActuras.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Periodo, Cadena, cCONNECT
    Set oo = Nothing

Exit Sub
errReporte:
    ErrorHandler err, "Reporte"
End Sub

