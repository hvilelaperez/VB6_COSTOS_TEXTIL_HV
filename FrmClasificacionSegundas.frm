VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmClasificacionSegundas 
   Caption         =   "Clasificacion Segundas"
   ClientHeight    =   6255
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13260
   LinkTopic       =   "Form1"
   ScaleHeight     =   6255
   ScaleWidth      =   13260
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraSegunsasPorOrdenes 
      Caption         =   "Segundas Por Ordenes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1932
      Left            =   960
      TabIndex        =   16
      Top             =   2280
      Width           =   4452
      Begin VB.Frame Frame2 
         Height          =   972
         Left            =   360
         TabIndex        =   17
         Top             =   240
         Width           =   3732
         Begin MSComCtl2.DTPicker dtpFechaFin 
            Height          =   252
            Left            =   2160
            TabIndex        =   21
            Top             =   600
            Width           =   1332
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   56819713
            CurrentDate     =   39505
         End
         Begin MSComCtl2.DTPicker dtpFechaInicio 
            Height          =   252
            Left            =   2160
            TabIndex        =   20
            Top             =   204
            Width           =   1332
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   56819713
            CurrentDate     =   39505
         End
         Begin VB.Label Label4 
            Caption         =   "Fecha Final  :"
            Height          =   252
            Left            =   360
            TabIndex        =   19
            Top             =   600
            Width           =   1092
         End
         Begin VB.Label Label3 
            Caption         =   "Fecha Inicial :"
            Height          =   252
            Left            =   360
            TabIndex        =   18
            Top             =   240
            Width           =   1092
         End
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   516
         Left            =   1080
         TabIndex        =   22
         Top             =   1320
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmClasificacionSegundas.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame Ç 
      Height          =   1455
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   13212
      Begin VB.Frame FraFecha 
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   495
         Left            =   2040
         TabIndex        =   13
         Top             =   120
         Width           =   2175
         Begin MSComCtl2.DTPicker DTFecha 
            Height          =   280
            Left            =   0
            TabIndex        =   14
            Top             =   165
            Width           =   1770
            _ExtentX        =   3122
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "MM / yyyy"
            Format          =   56819713
            CurrentDate     =   37987
         End
      End
      Begin VB.Frame FraNP 
         BorderStyle     =   0  'None
         Height          =   705
         Left            =   1920
         TabIndex        =   5
         Top             =   600
         Visible         =   0   'False
         Width           =   5505
         Begin VB.TextBox Txtcod_Fabrica 
            Height          =   285
            Left            =   960
            TabIndex        =   8
            Top             =   70
            Width           =   735
         End
         Begin VB.TextBox TxtDes_Fabrica 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1800
            TabIndex        =   7
            Top             =   70
            Width           =   3405
         End
         Begin VB.TextBox Txtcod_OrdPro 
            Height          =   285
            Left            =   960
            TabIndex        =   10
            Top             =   420
            Width           =   735
         End
         Begin VB.TextBox TxtDescripcion 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1800
            TabIndex        =   6
            Top             =   420
            Width           =   3390
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "OP"
            Height          =   195
            Left            =   120
            TabIndex        =   11
            Top             =   480
            Width           =   225
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica"
            Height          =   195
            Left            =   120
            TabIndex        =   9
            Top             =   150
            Width           =   525
         End
      End
      Begin VB.OptionButton OptNP 
         Caption         =   "Fabrica - OP"
         Height          =   255
         Left            =   360
         TabIndex        =   4
         Top             =   720
         Width           =   1215
      End
      Begin VB.OptionButton OptFecha 
         Caption         =   "Fecha"
         Height          =   255
         Left            =   360
         TabIndex        =   3
         Top             =   320
         Value           =   -1  'True
         Width           =   975
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   516
         Left            =   11880
         TabIndex        =   12
         Top             =   480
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
      Begin VB.Label LblDiaAbierto 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Dia Abierto : "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   270
         Left            =   7200
         TabIndex        =   15
         Top             =   240
         Width           =   1395
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3948
      Left            =   0
      TabIndex        =   1
      Top             =   1440
      Width           =   13212
      _ExtentX        =   23310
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
      ImagePicture1   =   "FrmClasificacionSegundas.frx":0090
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmClasificacionSegundas.frx":03E2
      Column(2)       =   "FrmClasificacionSegundas.frx":04AA
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmClasificacionSegundas.frx":054E
      FormatStyle(2)  =   "FrmClasificacionSegundas.frx":0686
      FormatStyle(3)  =   "FrmClasificacionSegundas.frx":0736
      FormatStyle(4)  =   "FrmClasificacionSegundas.frx":07EA
      FormatStyle(5)  =   "FrmClasificacionSegundas.frx":08C2
      FormatStyle(6)  =   "FrmClasificacionSegundas.frx":097A
      FormatStyle(7)  =   "FrmClasificacionSegundas.frx":0A5A
      FormatStyle(8)  =   "FrmClasificacionSegundas.frx":0F12
      ImageCount      =   1
      ImagePicture(1) =   "FrmClasificacionSegundas.frx":135E
      PrinterProperties=   "FrmClasificacionSegundas.frx":16B0
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   624
      Left            =   0
      TabIndex        =   2
      Top             =   5520
      Width           =   13128
      _ExtentX        =   23151
      _ExtentY        =   1111
      Custom          =   $"FrmClasificacionSegundas.frx":1888
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   600
      ControlSeparator=   38
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   5400
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmClasificacionSegundas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo, Descripcion As String
Dim i As Integer




Private Sub dtpFechaInicio_CloseUp()
    Me.dtpFechaFin.SetFocus
End Sub

Private Sub dtpFechaInicio_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    Me.dtpFechaFin.SetFocus
End If
End Sub
Private Sub dtpFechaFin_CloseUp()
    Me.FunctButt3.SetFocus
End Sub

Private Sub dtpFechaFin_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    Me.FunctButt3.SetFocus
End If
End Sub

Private Sub Form_Load()
Dim sSeguridad As String
    
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt1.FunctionsUser = sSeguridad
DTFecha.Value = Date
LblDiaAbierto.Caption = LblDiaAbierto.Caption & DevuelveCampo("select fec_dia_abierto from tg_control", cCONNECT)

fraSegunsasPorOrdenes.Visible = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADD"
    Load FrmManteClasificacion
    Set FrmManteClasificacion.oParent = Me
    FrmManteClasificacion.sAccion = "I"
    FrmManteClasificacion.Show vbModal
    
    If FrmManteClasificacion.vOK = True Then
        'Me.DTFecha.Value = FrmManteClasificacion.DTClasificacion.Value
        BUSCAR
        GridEX1.Row = GridEX1.RowCount
        FrmClasificacionDetalle.Add = 1
        Call FunctButt1_ActionClick(0, 0, "DET")
    End If
    Set FrmManteClasificacion = Nothing
Case "MOD"
    If GridEX1.RowCount = 0 Then Exit Sub
    Load FrmManteClasificacion
    FrmManteClasificacion.sAccion = "U"
    FrmManteClasificacion.TxtCorrelativo.Text = Val(GridEX1.Value(GridEX1.Columns("num_corre").Index))
    FrmManteClasificacion.TxtDescripcion.Text = GridEX1.Value(GridEX1.Columns("descripcion").Index)
    FrmManteClasificacion.DTClasificacion.Value = GridEX1.Value(GridEX1.Columns("Fecha_clasificacion").Index)
    FrmManteClasificacion.Show vbModal
    Set FrmManteClasificacion = Nothing
    BUSCAR
Case "ELI"
    If GridEX1.RowCount = 0 Then Exit Sub
    Load FrmManteClasificacion
    FrmManteClasificacion.sAccion = "D"
    FrmManteClasificacion.TxtCorrelativo.Text = Val(GridEX1.Value(GridEX1.Columns("num_corre").Index))
    FrmManteClasificacion.TxtDescripcion.Text = GridEX1.Value(GridEX1.Columns("descripcion").Index)
    FrmManteClasificacion.DTClasificacion.Value = GridEX1.Value(GridEX1.Columns("Fecha_clasificacion").Index)
    FrmManteClasificacion.fraDatos.Enabled = False
    FrmManteClasificacion.Show vbModal
    Set FrmManteClasificacion = Nothing
    BUSCAR
Case "DET"
    If GridEX1.RowCount = 0 Then Exit Sub
    Load FrmClasificacionDetalle
    FrmClasificacionDetalle.TxtCorrelativo.Text = Val(GridEX1.Value(GridEX1.Columns("num_corre").Index))
    FrmClasificacionDetalle.TxtDescripcion.Text = GridEX1.Value(GridEX1.Columns("Descripcion").Index)
    FrmClasificacionDetalle.CARGA_GRID
    'FrmClasificacionDetalle.fechaClasificacion = GridEX1.Value(GridEX1.Columns("Fecha_clasificacion").Index)
    If FrmClasificacionDetalle.Add = 1 Then
        Call FrmClasificacionDetalle.FunctButt1_ActionClick(0, 0, "ADICIONAR")
    End If
    i = GridEX1.Row
    FrmClasificacionDetalle.Show vbModal
    Set FrmClasificacionDetalle = Nothing
Case "REPDES"
    Load FrmCCReportexDespacho
    FrmCCReportexDespacho.Show vbModal
    Set FrmCCReportexDespacho = Nothing
    
Case "IMPCAL"
    If GridEX1.RowCount = 0 Then Exit Sub
    Reporte


   
Case "CIERRE"
    Load frmCierredelDia
    frmCierredelDia.Show 1
    Set frmCierredelDia = Nothing
Case "ENVIO2DASPRESALDOS"
    If GridEX1.RowCount = 0 Then Exit Sub
    Load frmEnvioSegundasaPreSaldos
    frmEnvioSegundasaPreSaldos.correlativo = Val(GridEX1.Value(GridEX1.Columns("num_corre").Index))
    frmEnvioSegundasaPreSaldos.Show 1
    Set frmEnvioSegundasaPreSaldos = Nothing
Case "ELIENVIO2DAPRESALDOS"
    If GridEX1.RowCount = 0 Then Exit Sub
    If MsgBox("Esta Seguro de Eliminar", vbYesNo + vbInformation, "IMPORTANTE") = vbYes Then
            EliminarEnvio2daaPreSaldos
    End If
    
Case "IMPOPRANFECHAS"
        fraSegunsasPorOrdenes.Visible = True
        dtpFechaInicio.SetFocus
        dtpFechaInicio.Value = Date
        dtpFechaFin.Value = Date
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Reporte()
On Error GoTo Errox
 
Dim Cadena As String
Dim oo As Object
Dim Ruta As String

Cadena = " CC_Muestra_Detalles_Clasificacion_Segundas '" & DTFecha.Value & "' ,'" & DTFecha.Value & "' "
 
Ruta = vRuta & "\RptSegundasXcalidad.XLT"
Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "reporte", Cadena, DTFecha.Value, cCONNECT
Set oo = Nothing
Exit Sub

Errox:
    ErrorHandler err, "Reporte"
End Sub


Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
BUSCAR
End Sub

Sub BUSCAR()
strSQL = "CC_Muestra_Cabeceras_Conf_Clasificacion '" & IIf(OptFecha, "1", "2") & "','" & DTFecha.Value & "','" & TxtCod_Fabrica.Text & "','" & Txtcod_OrdPro.Text & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Num_corre").Width = 700
GridEX1.Columns("Descripcion").Width = 3000
GridEX1.Columns("fecha_Creacion").Width = 2000
GridEX1.Columns("fecha_Clasificacion").Width = 1500

GridEX1.Columns("Num_corre").Caption = "Corre."
GridEX1.Columns("fecha_Creacion").Caption = "Creacion"
GridEX1.Columns("fecha_Clasificacion").Caption = "Clasificacion"
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        ReporteSexOP
    Case "SALIR"
        Unload Me
End Select
End Sub

Private Sub OptFecha_Click()
If OptFecha Then
    FraFecha.Visible = True
    FraNP.Visible = False
Else
    FraFecha.Visible = False
    FraNP.Visible = True
    TxtCod_Fabrica.SetFocus
End If
End Sub

Private Sub OptNP_Click()
If OptFecha Then
    FraFecha.Visible = True
    FraNP.Visible = False
Else
    FraFecha.Visible = False
    FraNP.Visible = True
    TxtCod_Fabrica.SetFocus
End If
End Sub

Sub Busca_Fabrica()
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
oTipo.sQuery = "select abr_Fabrica, Nom_Fabrica from tg_fabrica"
oTipo.Cargar_Datos
oTipo.Show 1

If Codigo <> "" Then
     TxtCod_Fabrica.Text = Trim(Codigo)
     TxtDes_Fabrica.Text = Trim(Descripcion)
     TxtCod_Fabrica.Tag = DevuelveCampo("select cod_fabrica from tg_fabrica where abr_fabrica ='" & TxtCod_Fabrica.Text & "'", cCONNECT)
     Codigo = "": Descripcion = ""
     Txtcod_OrdPro.SetFocus
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
Busca_Fabrica
End Sub

Private Sub Txtcod_OrdPro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(Txtcod_OrdPro.Text) <> "" Then
        Txtcod_OrdPro.Text = Right("00000" & Txtcod_OrdPro.Text, 5)
        strSQL = "select dbo.cf_Devuelve_Des_EstPro('" & TxtCod_Fabrica.Text & "','" & Txtcod_OrdPro.Text & "')"
        TxtDescripcion.Text = DevuelveCampo(strSQL, cCONNECT)
        SendKeys "{TAB}"
    End If
End If
End Sub


Private Sub EliminarEnvio2daaPreSaldos()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    
    Screen.MousePointer = vbHourglass
    
    Con.ConnectionString = cCONNECT
    Con.Open
    
        Con.BeginTrans

        strSQL = "EXEC CC_Eliminacion_Envio_Segundas_a_Pre_Saldos    '" & _
        Val(GridEX1.Value(GridEX1.Columns("num_corre").Index)) & "','" & _
        vusu & "','" & _
        ComputerName() & "'"
        
        Con.Execute strSQL
       
        Con.CommitTrans
        
        Screen.MousePointer = vbDefault
        
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        
        Unload Me
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    Screen.MousePointer = vbDefault
    ErrorHandler err, "Eliminar_Envio de Segundas a Pre Saldos"
End Sub

Sub ReporteSexOP()
Dim oo As Object
On Error GoTo ErrorImpresion
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptSegundasPorOrdenes.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", Me.dtpFechaInicio, Me.dtpFechaFin, vemp, cCONNECT
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

