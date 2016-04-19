VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmCalProdTejeduria 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Costos de Produccion Tejeduria"
   ClientHeight    =   7230
   ClientLeft      =   180
   ClientTop       =   1095
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7230
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   11775
      Begin VB.Frame Frame3 
         Caption         =   "Maquina"
         Height          =   735
         Left            =   7440
         TabIndex        =   9
         Top             =   120
         Width           =   2655
         Begin VB.OptionButton optVirtual 
            Caption         =   "Virtual"
            Height          =   195
            Left            =   1440
            TabIndex        =   11
            Top             =   360
            Width           =   975
         End
         Begin VB.OptionButton optReal 
            Caption         =   "Real"
            Height          =   195
            Left            =   360
            TabIndex        =   10
            Top             =   360
            Value           =   -1  'True
            Width           =   735
         End
      End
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
            TabIndex        =   8
            Top             =   280
            Width           =   1215
         End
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
            TabIndex        =   7
            Top             =   280
            Value           =   -1  'True
            Width           =   855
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
         Format          =   58130435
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
      Width           =   11730
      _ExtentX        =   20690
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
      ImagePicture1   =   "FrmCalProdTejeduria.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmCalProdTejeduria.frx":0352
      Column(2)       =   "FrmCalProdTejeduria.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmCalProdTejeduria.frx":04BE
      FormatStyle(2)  =   "FrmCalProdTejeduria.frx":05F6
      FormatStyle(3)  =   "FrmCalProdTejeduria.frx":06A6
      FormatStyle(4)  =   "FrmCalProdTejeduria.frx":075A
      FormatStyle(5)  =   "FrmCalProdTejeduria.frx":0832
      FormatStyle(6)  =   "FrmCalProdTejeduria.frx":08EA
      FormatStyle(7)  =   "FrmCalProdTejeduria.frx":09CA
      FormatStyle(8)  =   "FrmCalProdTejeduria.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmCalProdTejeduria.frx":12CE
      PrinterProperties=   "FrmCalProdTejeduria.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   525
      Left            =   600
      TabIndex        =   3
      Top             =   6555
      Width           =   10995
      _ExtentX        =   19394
      _ExtentY        =   926
      Custom          =   $"FrmCalProdTejeduria.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1470
      ControlHeigth   =   500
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
Attribute VB_Name = "FrmCalProdTejeduria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim lvCod_Area As String
Dim Maquina As String
Public strSQL As String
 
Private Sub CONFIGURA_GRID()
On Error GoTo hand
GridEX1.Columns("Cliente").Width = 2700
GridEX1.Columns("Cliente").Caption = "Cliente"
GridEX1.Columns("NP").Width = 2505
GridEX1.Columns("NP").Caption = "NP"
GridEX1.Columns("OT").Width = 750
GridEX1.Columns("OT").Caption = "OT"
GridEX1.Columns("Sec").Width = 585
GridEX1.Columns("Sec").Caption = "Sec"
GridEX1.Columns("Tela").Width = 1005
GridEX1.Columns("Tela").Caption = "Tela"
GridEX1.Columns("Tipo").Width = 585
GridEX1.Columns("Tipo").Caption = "Tipo"
GridEX1.Columns("Nombre_Tela").Width = 2025
GridEX1.Columns("Nombre_Tela").Caption = "Nombre Tela"
GridEX1.Columns("Comb").Width = 705
GridEX1.Columns("Comb").Caption = "Comb"
GridEX1.Columns("Nombre_Comb").Width = 1815
GridEX1.Columns("Nombre_Comb").Caption = "Nombre Comb"
GridEX1.Columns("Talla").Width = 1500
GridEX1.Columns("Talla").Caption = "Talla"
GridEX1.Columns("Kilos_Tejidos").Width = 1050
GridEX1.Columns("Kilos_Tejidos").Caption = "Kilos_Tejidos"
GridEX1.Columns("Horas_Mes").Width = 975
GridEX1.Columns("Horas_Mes").Caption = "Horas Mes"
GridEX1.Columns("Depreciacion_Parcial").Width = 1125
GridEX1.Columns("Depreciacion_Parcial").Caption = "Depre Parcial"
GridEX1.Columns("Otros_Costos_Indirectos").Width = 1080
GridEX1.Columns("Otros_Costos_Indirectos").Caption = "Otr Cost Ind"
GridEX1.Columns("Mo_Directa_Parcial").Width = 1500
GridEX1.Columns("Mo_Directa_Parcial").Caption = "Mo Directa_ arcial"
GridEX1.Columns("Mo_InDirecta_Parcial").Width = 1500
GridEX1.Columns("Mo_InDirecta_Parcial").Caption = "Mo InDirecta Parcial"
GridEX1.Columns("Costo_Parcial_ICG").Width = 1500
GridEX1.Columns("Costo_Parcial_ICG").Caption = "Costo Parcial ICG"
GridEX1.Columns("Energia_Parcial").Width = 1500
GridEX1.Columns("Energia_Parcial").Caption = "Energia Parcial"
GridEX1.Columns("Gastos_Adm_Parcial").Width = 1500
GridEX1.Columns("Gastos_Adm_Parcial").Caption = "Gastos Adm_Parcial"
GridEX1.Columns("Gastos_Fin_Parcial").Width = 1500
GridEX1.Columns("Gastos_Fin_Parcial").Caption = "Gastos Fin Parcial"
GridEX1.Columns("Gastos_Vtas_Parcial").Width = 1500
GridEX1.Columns("Gastos_Vtas_Parcial").Caption = "Gastos Vtas Parcial"
GridEX1.Columns("Maquina").Width = 870
GridEX1.Columns("Maquina").Caption = "Maquina"
GridEX1.Columns("Proveedor").Width = 1500
GridEX1.Columns("Proveedor").Caption = "Proveedor"
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"

End Sub
 
Private Sub DTAnoMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then FunctButt2.SetFocus
End Sub
 
Private Sub Form_Load()
Maquina = "N"
    Dim mfecha As String
    mfecha = DevuelveCampo("SELECT DBO.TG_MUESTRA_SIGUIENTE_ANO_MES_COSTOS ()", cCONNECT)
    Me.DTAnoMes = mfecha
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
  
  
End Sub
 
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 
Dim sFecha As Date, strSQL As String
On Error GoTo hand
 
Select Case ActionName
Case "IMPRIMIR"
  Reporte
Case "REPROCESO"
  If MsgBox("DESEA PRORATEAR ESTE MES DE TEJEDURIA", vbYesNo, "ADVERTENCIA") = vbYes Then
    On Error GoTo Fin
    sFecha = "01 " & Format(DTAnoMes, "MMM yyyy")
    sFecha = DateAdd("m", 1, sFecha)
    sFecha = DateAdd("d", -1, sFecha)
    Screen.MousePointer = vbHourglass
    strSQL = "costos_proratea_conceptos_por_tx_ordtra_tejeduria_items_mes '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    'ExecuteCommandSQL cCONNECT, strSQL
    Call ExecuteSQL(cCONNECT, strSQL)
    BUSCAR
    Screen.MousePointer = vbDefault
    MsgBox "SE HA EFECTUADO CON EXITO LA OPERACION", vbInformation, "AVISO"
    
    Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
 
  End If
Case "ERRORES"
    Load FrmErroresValorizacion
    FrmErroresValorizacion.sAno = Year(DTAnoMes)
    FrmErroresValorizacion.sMes = Format(Month(DTAnoMes), "00")
    FrmErroresValorizacion.DTAnoMes.Value = Me.DTAnoMes.Value
    FrmErroresValorizacion.CARGA_GRID
    FrmErroresValorizacion.Show 1
    Set FrmErroresValorizacion = Nothing
Case "HILADOS"
    Load FrmResumenValHilados
    FrmResumenValHilados.sAno = Year(DTAnoMes.Value)
    FrmResumenValHilados.sMes = Month(DTAnoMes.Value)
    FrmResumenValHilados.DTAnoMes.Value = DTAnoMes.Value
    FrmResumenValHilados.BUSCAR
    FrmResumenValHilados.Show vbModal
    Set FrmResumenValHilados = Nothing
Case "PRODINTERNA"
    If GridEX1.RowCount = 0 Then Exit Sub
    Call Prod_Interna
    
Case "OTS"
    'If gridex1.RowCount = 0 Then Exit Sub
    Call ImprimirReporte
    
Case "SALIR"
Unload Me
End Select
 
Exit Sub
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub
 
Sub BUSCAR()
 
Dim sFecha As Date, strSQL As String
On Error GoTo hand
 
  sFecha = "01 " & Format(DTAnoMes, "MMM yyyy")
  sFecha = DateAdd("m", 1, sFecha)
  sFecha = DateAdd("d", -1, sFecha)
  VB.Screen.MousePointer = vbHourglass
  strSQL = "costos_muestra_analitico_por_tx_ordtra_tejeduria_items_mes '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & IIf(OptSol.Value, "S", "D") & "','" & Maquina & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  CONFIGURA_GRID
  VB.Screen.MousePointer = 0
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub
 
Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
BUSCAR
End Sub

 
Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Calculo_Costos_Producidos_x_Tejeduria.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    lvSql = "costos_muestra_analitico_por_tx_ordtra_tejeduria_items_mes '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & IIf(OptSol.Value, "S", "D") & "','" & Maquina & "'"
    oo.Run "reporte", lvSql, cCONNECT, IIf(OptSol.Value, "S", "D"), Format(Month(DTAnoMes), "00") & "/" & Year(DTAnoMes)
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub

Sub Prod_Interna()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String

    lvSql = "costos_muestra_hilados_produccion_interna_por_proveedor '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptHiladosSalidasProduccionInterna.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "reporte", Format(Month(DTAnoMes), "00") & "/" & Year(DTAnoMes), lvSql, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub


Private Sub optReal_Click()
Maquina = "N"
End Sub

Private Sub optVirtual_Click()
Maquina = "S"
End Sub




Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " EXEC tj_muestra_ots_sin_datos_standard '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Ots_Sin_Datos_Standar.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, Year(DTAnoMes), Format(Month(DTAnoMes), "00")
Set oo = Nothing
 
Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub
