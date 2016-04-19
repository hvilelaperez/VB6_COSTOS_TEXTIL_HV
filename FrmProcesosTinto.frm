VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmProcesosTinto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Procesos Tintoreria Año Mes"
   ClientHeight    =   6945
   ClientLeft      =   45
   ClientTop       =   2055
   ClientWidth     =   10635
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   6945
   ScaleWidth      =   10635
   Begin VB.Frame Ç 
      Height          =   735
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   10575
      Begin VB.TextBox txtDes_Maquina 
         Height          =   285
         Left            =   4185
         TabIndex        =   2
         Top             =   308
         Width           =   2190
      End
      Begin VB.TextBox txtCod_Maquina 
         Height          =   285
         Left            =   3255
         TabIndex        =   1
         Top             =   308
         Width           =   900
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   9120
         TabIndex        =   3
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
         Left            =   960
         TabIndex        =   0
         Top             =   285
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   23986179
         CurrentDate     =   37987
      End
      Begin VB.Label Label12 
         Caption         =   "Máquina :"
         Height          =   210
         Left            =   2520
         TabIndex        =   8
         Top             =   345
         Width           =   735
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   360
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5400
      Left            =   0
      TabIndex        =   4
      Top             =   840
      Width           =   10530
      _ExtentX        =   18574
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
      ImagePicture1   =   "FrmProcesosTinto.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmProcesosTinto.frx":0352
      Column(2)       =   "FrmProcesosTinto.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmProcesosTinto.frx":04BE
      FormatStyle(2)  =   "FrmProcesosTinto.frx":05F6
      FormatStyle(3)  =   "FrmProcesosTinto.frx":06A6
      FormatStyle(4)  =   "FrmProcesosTinto.frx":075A
      FormatStyle(5)  =   "FrmProcesosTinto.frx":0832
      FormatStyle(6)  =   "FrmProcesosTinto.frx":08EA
      FormatStyle(7)  =   "FrmProcesosTinto.frx":09CA
      FormatStyle(8)  =   "FrmProcesosTinto.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmProcesosTinto.frx":12CE
      PrinterProperties=   "FrmProcesosTinto.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3840
      TabIndex        =   5
      Top             =   6360
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmProcesosTinto.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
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
Attribute VB_Name = "FrmProcesosTinto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String, lvCod_Area As String, lvAno As String, lvMes As String
 
Private Sub CONFIGURA_GRID()
  GridEX1.Columns("Fecha_inicio").Width = 1995
  GridEX1.Columns("Fecha_inicio").Caption = "Fecha inicio"
  GridEX1.Columns("Fecha_fin").Width = 1980
  GridEX1.Columns("Fecha_fin").Caption = "Fecha fin"
  GridEX1.Columns("Kgs_Crudo").Width = 810
  GridEX1.Columns("Kgs_Crudo").Caption = "Kgs Crudo"
  GridEX1.Columns("Partida").Width = 705
  GridEX1.Columns("Partida").Caption = "Partida"
  GridEX1.Columns("COD_COLOR").Width = 855
  GridEX1.Columns("COD_COLOR").Caption = "Cod Color"
  GridEX1.Columns("DES_COLOR").Width = 2340
  GridEX1.Columns("DES_COLOR").Caption = "Des Color"
  GridEX1.Columns("Observaciones").Width = 2565
  GridEX1.Columns("Observaciones").Caption = "Observaciones"
End Sub
 
Private Sub DTAnoMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub
 
Private Sub Form_Unload(Cancel As Integer)
  If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub
 
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim sFecha As Date
Dim strSQL As String
On Error GoTo hand
 
Select Case ActionName
Case "IMPRIMIR"
  If GridEX1.RowCount = 0 Then Exit Sub
  Reporte
Case "SALIR"
  Unload Me
End Select
 
Exit Sub
hand:
    Screen.MousePointer = vbDefault
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub
 
Sub BUSCAR()
 
Dim sFecha As Date
On Error GoTo hand
 
  sFecha = "01 " & Format(DTAnoMes, "MMM yyyy")
  sFecha = DateAdd("m", 1, sFecha)
  sFecha = DateAdd("d", -1, sFecha)
 
  strSQL = "TI_MUESTRA_TIEMPOS_DE_PROCESO_POR_ANO_MES '" & Trim(txtCod_Maquina) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
  Screen.MousePointer = vbHourglass
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  CONFIGURA_GRID
  lvAno = Year(DTAnoMes)
  lvMes = Format(Month(DTAnoMes), "00")
  Screen.MousePointer = vbDefault
Exit Sub
hand:
    Screen.MousePointer = vbDefault
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub
 
Sub Modifica()
  If GridEX1.RowCount = 0 Then Exit Sub
  With frmActualizaMinutosRollos
    .lvCod_Ordtra = GridEX1.Value(GridEX1.Columns("OT").Index)
    .lvNum_Secuencia = GridEX1.Value(GridEX1.Columns("Num_Secuencia").Index)
    .lvNum_Rollo = GridEX1.Value(GridEX1.Columns("Num_Rollo").Index)
    .txtMinutos = GridEX1.Value(GridEX1.Columns("Minutos_Produccion").Index)
    .Show 1
    If .lvSW Then BUSCAR
  End With
End Sub
Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
BUSCAR
End Sub

Private Sub GridEX1_DblClick()
Modifica
End Sub

Private Sub GridEX1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Modifica
End Sub

Private Sub txtCod_Maquina_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then BUSCAMAQUINA 1
End Sub

Private Sub txtDes_Maquina_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then BUSCAMAQUINA 2
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Procesos_tintoreria_Ano_Mes.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", GridEX1.ADORecordset, txtCod_Maquina & " -" & txtDes_Maquina, Year(DTAnoMes) & "-" & Format(Month(DTAnoMes), "00")
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub


Private Sub BUSCAMAQUINA(Opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset
    strSQL = "ti_muestra_maquinas_tintoreria"
    txtCod_Maquina = ""
    txtDes_Maquina = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .CARGAR_DATOS
        .DGridLista.Columns("Cod_Maquina_Tinto").Caption = "Cod"
        .DGridLista.Columns("Cod_Maquina_Tinto").Width = 990
        .DGridLista.Columns("Des_Maquina_Tinto").Width = 2100
        .DGridLista.Columns("Des_Maquina_Tinto").Caption = "Des Maquina Tinto"
        .DGridLista.Columns("Proveedor").Width = 2385
        .DGridLista.Columns("Proveedor").Caption = "Proveedor"
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            txtCod_Maquina = Trim(rstAux!Cod_Maquina_Tinto)
            txtDes_Maquina = Trim(rstAux!Des_Maquina_Tinto)
            FunctButt2.SetFocus
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Descuento (" & Opcion & ")"
End Sub


