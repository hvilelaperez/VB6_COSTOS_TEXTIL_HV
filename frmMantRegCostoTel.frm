VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMantRegCostoTel 
   Caption         =   "Registro Costos Telefonía"
   ClientHeight    =   5415
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6555
   LinkTopic       =   "Form1"
   ScaleHeight     =   5415
   ScaleWidth      =   6555
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraPri 
      Height          =   555
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6375
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "&Buscar"
         Height          =   345
         Left            =   4680
         TabIndex        =   1
         Top             =   150
         Width           =   1065
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   960
         TabIndex        =   2
         Top             =   180
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   55443459
         CurrentDate     =   39775
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   90
         TabIndex        =   3
         Top             =   240
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3960
      Left            =   0
      TabIndex        =   4
      Top             =   600
      Width           =   6375
      _ExtentX        =   11245
      _ExtentY        =   6985
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmMantRegCostoTel.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmMantRegCostoTel.frx":0352
      Column(2)       =   "frmMantRegCostoTel.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmMantRegCostoTel.frx":04BE
      FormatStyle(2)  =   "frmMantRegCostoTel.frx":05F6
      FormatStyle(3)  =   "frmMantRegCostoTel.frx":06A6
      FormatStyle(4)  =   "frmMantRegCostoTel.frx":075A
      FormatStyle(5)  =   "frmMantRegCostoTel.frx":0832
      FormatStyle(6)  =   "frmMantRegCostoTel.frx":08EA
      FormatStyle(7)  =   "frmMantRegCostoTel.frx":09CA
      FormatStyle(8)  =   "frmMantRegCostoTel.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmMantRegCostoTel.frx":12CE
      PrinterProperties=   "frmMantRegCostoTel.frx":1620
   End
   Begin FunctionsButtons.FunctButt fnbOperacion 
      Height          =   510
      Left            =   120
      TabIndex        =   5
      Top             =   4680
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   900
      Custom          =   $"frmMantRegCostoTel.frx":17F8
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
Attribute VB_Name = "frmMantRegCostoTel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSQL As String

Private Sub Buscar()
strSQL = "up_man_registro_costo_telefonia 'V','" & Year(dtpAnoMes.Value) & "','" & Format(Month(dtpAnoMes.Value), "00") & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.FrozenColumns = 3
End Sub

Private Sub cmdBuscar_Click()
Buscar
End Sub

Private Sub fnbOperacion_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
' If GridEX1.RowCount = 0 Then Exit Sub
    Load frmMantRegCostoTelADD
    frmMantRegCostoTelADD.sAccion = "I"
    frmMantRegCostoTelADD.sANo = Year(dtpAnoMes.Value)
    frmMantRegCostoTelADD.sMes = Format(Month(dtpAnoMes.Value), "00")
    frmMantRegCostoTelADD.Show vbModal
    Buscar
    Set frmMantRegCostoTelADD = Nothing
Case "MODIFICAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    frmMantRegCostoTelADD.sAccion = "U"
    frmMantRegCostoTelADD.sANo = Year(dtpAnoMes.Value)
    frmMantRegCostoTelADD.sMes = Format(Month(dtpAnoMes.Value), "00")
    frmMantRegCostoTelADD.TxtCod_Linea = Trim(GridEX1.Value(GridEX1.Columns("cod_linea_telefonica").Index))
    frmMantRegCostoTelADD.TxtCod_Linea.Enabled = False
    frmMantRegCostoTelADD.TxtDes_Linea = Trim(GridEX1.Value(GridEX1.Columns("descripcion").Index))
    frmMantRegCostoTelADD.TxtDes_Linea.Enabled = False
    frmMantRegCostoTelADD.txtImporte = Trim(GridEX1.Value(GridEX1.Columns("importe").Index))
    frmMantRegCostoTelADD.Show vbModal
    Buscar
    Set frmMantRegCostoTelADD = Nothing
   
 

Case "ELIMINAR"
Eliminar


Case "IMPRIMIR"
ImprimirReporte
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub Form_Load()
Dim sSeguridad As String
 sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
 fnbOperacion.FunctionsUser = sSeguridad
dtpAnoMes.Value = Date
End Sub


Sub Eliminar()
On Error GoTo errGrabar
strSQL = "exec up_man_registro_costo_telefonia 'D','" & Year(dtpAnoMes.Value) & "','" & Format(Month(dtpAnoMes.Value), "00") & "','" & Trim(GridEX1.Value(GridEX1.Columns("cod_linea_telefonica").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("importe").Index)) & "'"
      
      If (MsgBox("Esta seguro que desea eliminar el Registro Costo Telefonia?", vbYesNo, "Consulta")) = vbYes Then
        ExecuteCommandSQL cCONNECT, strSQL
        MsgBox ("Se elimino correctamente")
        Call Buscar
                       
      End If

Exit Sub
errGrabar:
        MsgBox err.Description, vbCritical, "Grabar"
End Sub




 Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " EXEC Muestra_prorrateo_llamadas_telefonicas_salientes '" & Year(dtpAnoMes.Value) & "','" & Format(Month(dtpAnoMes.Value), "00") & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Registro_CostoTelefonia.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, Year(dtpAnoMes.Value), Format(Month(dtpAnoMes.Value), "00")
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox err.Description, vbCritical, "Impresion"
End Sub
