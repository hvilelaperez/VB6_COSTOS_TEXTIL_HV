VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmCalProdTinto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Costos de Produccion Tintoreria"
   ClientHeight    =   7245
   ClientLeft      =   105
   ClientTop       =   1110
   ClientWidth     =   11700
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7245
   ScaleWidth      =   11700
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame2 
         Caption         =   "Moneda"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   3720
         TabIndex        =   6
         Top             =   120
         Width           =   3495
         Begin VB.OptionButton OptSol 
            Caption         =   "Soles"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   600
            TabIndex        =   8
            Top             =   280
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton OptDol 
            Caption         =   "Dolares"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   2040
            TabIndex        =   7
            Top             =   280
            Width           =   1215
         End
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   10200
         TabIndex        =   1
         Top             =   255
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
         TabIndex        =   0
         Top             =   350
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   58327043
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   450
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5400
      Left            =   0
      TabIndex        =   2
      Top             =   1080
      Width           =   11610
      _ExtentX        =   20479
      _ExtentY        =   9525
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmCalProdTinto.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmCalProdTinto.frx":0352
      Column(2)       =   "FrmCalProdTinto.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmCalProdTinto.frx":04BE
      FormatStyle(2)  =   "FrmCalProdTinto.frx":05F6
      FormatStyle(3)  =   "FrmCalProdTinto.frx":06A6
      FormatStyle(4)  =   "FrmCalProdTinto.frx":075A
      FormatStyle(5)  =   "FrmCalProdTinto.frx":0832
      FormatStyle(6)  =   "FrmCalProdTinto.frx":08EA
      FormatStyle(7)  =   "FrmCalProdTinto.frx":09CA
      FormatStyle(8)  =   "FrmCalProdTinto.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmCalProdTinto.frx":12CE
      PrinterProperties=   "FrmCalProdTinto.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2700
      TabIndex        =   3
      Top             =   6600
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   900
      Custom          =   $"FrmCalProdTinto.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6240
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmCalProdTinto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim STRSQL As String, lvCod_Area As String
 
Private Sub CONFIGURA_GRID()
GridEX1.Columns("Cliente").Width = 2100
GridEX1.Columns("Cliente").Caption = "Cliente"
GridEX1.Columns("Partida").Width = 660
GridEX1.Columns("Partida").Caption = "Partida"
GridEX1.Columns("Tela").Width = 900
GridEX1.Columns("Tela").Caption = "Tela"
GridEX1.Columns("Nombre_Tela").Width = 2625
GridEX1.Columns("Nombre_Tela").Caption = "Des Tela"
GridEX1.Columns("Comb").Width = 675
GridEX1.Columns("Comb").Caption = "Comb"
GridEX1.Columns("Nombre_Comb").Width = 1200
GridEX1.Columns("Nombre_Comb").Caption = "Des Comb"
GridEX1.Columns("Talla").Width = 570
GridEX1.Columns("Talla").Caption = "Talla"
GridEX1.Columns("Color").Width = 705
GridEX1.Columns("Color").Caption = "Color"
GridEX1.Columns("Nombre_Color").Width = 2160
GridEX1.Columns("Nombre_Color").Caption = "Nombre Color"
GridEX1.Columns("Gama").Width = 435
GridEX1.Columns("Gama").Caption = "Gama"
GridEX1.Columns("Nombre_Gama").Width = 825
GridEX1.Columns("Nombre_Gama").Caption = "Des Gama"
GridEX1.Columns("Tipo_Receta").Width = 405
GridEX1.Columns("Tipo_Receta").Caption = "Tip Receta"
GridEX1.Columns("Nombre_Tipo").Width = 1170
GridEX1.Columns("Nombre_Tipo").Caption = "Nom Tipo"
GridEX1.Columns("Kilos_Tenidos_1ras").Width = 585
GridEX1.Columns("Kilos_Tenidos_1ras").Caption = "K Ten 1ras"
GridEX1.Columns("Kilos_Tenidos_2das").Width = 420
GridEX1.Columns("Kilos_Tenidos_2das").Caption = "K Ten 2das"
GridEX1.Columns("Horas_Acumuladas").Width = 420
GridEX1.Columns("Horas_Acumuladas").Caption = "H Acu"
GridEX1.Columns("Horas_Mes").Width = 465
GridEX1.Columns("Horas_Mes").Caption = "H Mes"
GridEX1.Columns("Depreciacion_Parcial").Width = 765
GridEX1.Columns("Depreciacion_Parcial").Caption = "Dep Par"
GridEX1.Columns("Agua_Parcial").Width = 765
GridEX1.Columns("Agua_Parcial").Caption = "Agua Par"
GridEX1.Columns("Otros_Costos_Indirectos").Width = 645
GridEX1.Columns("Otros_Costos_Indirectos").Caption = "Otr Cos Ind"
GridEX1.Columns("Mo_Directa_Parcial").Width = 615
GridEX1.Columns("Mo_Directa_Parcial").Caption = "Mo_Directa_Parcial"
GridEX1.Columns("Mo_InDirecta_Parcial").Width = 690
GridEX1.Columns("Mo_InDirecta_Parcial").Caption = "Mo_InDirecta_Parcial"
GridEX1.Columns("Costo_Parcial_ICG").Width = 735
GridEX1.Columns("Costo_Parcial_ICG").Caption = "Costo_Parcial_ICG"
GridEX1.Columns("Energia_Parcial").Width = 630
GridEX1.Columns("Energia_Parcial").Caption = "Energia_Parcial"
GridEX1.Columns("Gastos_Adm_Parcial").Width = 570
GridEX1.Columns("Gastos_Adm_Parcial").Caption = "Gastos_Adm_Parcial"
GridEX1.Columns("Gastos_Fin_Parcial").Width = 480
GridEX1.Columns("Gastos_Fin_Parcial").Caption = "Gastos_Fin_Parcial"
GridEX1.Columns("Gastos_Vtas_Parcial").Width = 450
GridEX1.Columns("Gastos_Vtas_Parcial").Caption = "Gastos_Vtas_Parcial"
GridEX1.Columns("Costo_Parcial_QYC").Width = 480
GridEX1.Columns("Costo_Parcial_QYC").Caption = "Costo_Parcial_QYC"
GridEX1.Columns("Depreciacion_Acum").Width = 675
GridEX1.Columns("Depreciacion_Acum").Caption = "Depreciacion_Acum"
GridEX1.Columns("Otros_Costos_Indirectos_Acum").Width = 780
GridEX1.Columns("Otros_Costos_Indirectos_Acum").Caption = "Otros_Costos_Indirectos_Acum"
GridEX1.Columns("Mo_Directa_Acum").Width = 615
GridEX1.Columns("Mo_Directa_Acum").Caption = "Mo_Directa_Acum"
GridEX1.Columns("Mo_InDirecta_Acum").Width = 840
GridEX1.Columns("Mo_InDirecta_Acum").Caption = "Mo_InDirecta_Acum"
GridEX1.Columns("Costo_Acum_ICG").Width = 705
GridEX1.Columns("Costo_Acum_ICG").Caption = "Costo_Acum_ICG"
GridEX1.Columns("Energia_Acum").Width = 765
GridEX1.Columns("Energia_Acum").Caption = "Energia_Acum"
GridEX1.Columns("Gastos_Adm_Acum").Width = 600
GridEX1.Columns("Gastos_Adm_Acum").Caption = "Gastos_Adm_Acum"
GridEX1.Columns("Gastos_Fin_Acum").Width = 615
GridEX1.Columns("Gastos_Fin_Acum").Caption = "Gastos_Fin_Acum"
GridEX1.Columns("Gastos_Vtas_Acum").Width = 675
GridEX1.Columns("Gastos_Vtas_Acum").Caption = "Gastos_Vtas_Acum"
GridEX1.Columns("Costo_Acum_QYC").Width = 735
GridEX1.Columns("Costo_Acum_QYC").Caption = "Costo_Acum_QYC"
GridEX1.Columns("NP").Width = 795
GridEX1.Columns("NP").Caption = "NP"
GridEX1.Columns("cod_maquina_tinto").Width = 825
GridEX1.Columns("cod_maquina_tinto").Caption = "cod_maquina_tinto"
GridEX1.Columns("des_maquina_tinto").Width = 1095
GridEX1.Columns("des_maquina_tinto").Caption = "des_maquina_tinto"
End Sub
 
Private Sub DTAnoMes_Change()
  GridEX1.ClearFields
End Sub

Private Sub DTAnoMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then FunctButt2.SetFocus
End Sub
 
Private Sub Form_Load()
  Dim oFrm As New Frm_Toolbar
    oFrm.CambiarContenedor Me
    Set oFrm = Nothing
  DTAnoMes = Date
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub
 
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo hand
Dim sFecha As Date, lvSql As String

 
Select Case ActionName
Case "IMPRIMIR"
  Reporte
Case "REPROCESO"
  With frmTipoReproceso
    .Show 1
    If .strOption <> "" Then
      lvSql = "costos_proratea_conceptos_por_ti_ordtra_tintoreria_items_mes '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & .strOption & "'"
      'VB.Screen.MousePointer = vbHourglass
      ExecuteCommandSQL cCONNECT, lvSql
      BUSCAR
      VB.Screen.MousePointer = vbDefault
      MsgBox "El Porceso concluyo Satisfactoriamente", vbInformation, "AVISO"
    End If
  End With
Case "SALIR"
Unload Me

Case "SOLOMUESTRAS"
  Reporte2
Case "SUNAT"
    Reporte_SUNAT
End Select
 
Exit Sub
hand:
    MsgBox err.Description, vbCritical
    'ErrorHandler err, ActionName
    'VB.Screen.MousePointer = vbDefault
    'MsgBox err.Description, vbCritical
End Sub
 
 Private Sub Reporte_SUNAT()

On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
Dim oRs As ADODB.Recordset




lvSql = "costos_muestra_analitico_por_ti_ordtra_tintoreria_items_mes_saldos_sunat '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & IIf(OptSol.Value, "S", "D") & "'"
    
    
    Set oRs = GetRecordset(cCONNECT, lvSql)
    
    If oRs.RecordCount = 0 Then
        MsgBox "No Existen Registros"
        Exit Sub
    End If
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Calculo_Costos_Producidos_x_Tintoreria_Sunat.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", oRs, IIf(OptSol.Value, "S", "D"), Format(Month(DTAnoMes), "00") & "/" & Year(DTAnoMes)
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

 
Sub BUSCAR()
 
Dim sFecha As Date
On Error GoTo hand
 
  sFecha = "01 " & Format(DTAnoMes, "MMM yyyy")
  sFecha = DateAdd("m", 1, sFecha)
  sFecha = DateAdd("d", -1, sFecha)
  
  VB.Screen.MousePointer = vbHourglass
  
  STRSQL = "costos_muestra_analitico_por_ti_ordtra_tintoreria_items_mes '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & IIf(OptSol.Value, "S", "D") & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(STRSQL, cCONNECT)
  CONFIGURA_GRID
  
  VB.Screen.MousePointer = 0
  
Exit Sub
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub
 
Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
BUSCAR
End Sub

Sub Reporte2()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    If GridEX1.RowCount = 0 Then Exit Sub
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Calculo_Costos_Producidos_x_Tintoreria2.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    STRSQL = "costos_muestra_analitico_por_ti_ordtra_tintoreria_items_mes_muestras '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & IIf(OptSol.Value, "S", "D") & "'"
    oo.Run "reporte", STRSQL, IIf(OptSol.Value, "S", "D"), Format(Month(DTAnoMes), "00") & "/" & Year(DTAnoMes), cCONNECT
    
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    If GridEX1.RowCount = 0 Then Exit Sub
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Calculo_Costos_Producidos_x_Tintoreria.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", GridEX1.ADORecordset, IIf(OptSol.Value, "S", "D"), Format(Month(DTAnoMes), "00") & "/" & Year(DTAnoMes)
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub OptDol_Click()
  GridEX1.ClearFields
End Sub

Private Sub OptSol_Click()
  GridEX1.ClearFields
End Sub
