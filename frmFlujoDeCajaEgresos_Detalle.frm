VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmFlujoDeCajaEgresos_Detalle 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Item - Detalle "
   ClientHeight    =   8385
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9825
   BeginProperty Font 
      Name            =   "Verdana"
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
   ScaleHeight     =   8385
   ScaleWidth      =   9825
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX grxDatos 
      Height          =   7785
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9825
      _ExtentX        =   17330
      _ExtentY        =   13732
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
      Column(1)       =   "frmFlujoDeCajaEgresos_Detalle.frx":0000
      Column(2)       =   "frmFlujoDeCajaEgresos_Detalle.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmFlujoDeCajaEgresos_Detalle.frx":016C
      FormatStyle(2)  =   "frmFlujoDeCajaEgresos_Detalle.frx":02A4
      FormatStyle(3)  =   "frmFlujoDeCajaEgresos_Detalle.frx":0354
      FormatStyle(4)  =   "frmFlujoDeCajaEgresos_Detalle.frx":0408
      FormatStyle(5)  =   "frmFlujoDeCajaEgresos_Detalle.frx":04E0
      FormatStyle(6)  =   "frmFlujoDeCajaEgresos_Detalle.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmFlujoDeCajaEgresos_Detalle.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   7140
      TabIndex        =   1
      Top             =   7800
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   1005
      Custom          =   $"frmFlujoDeCajaEgresos_Detalle.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   550
      ControlSeparator=   10
   End
End
Attribute VB_Name = "frmFlujoDeCajaEgresos_Detalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Tipo As String
Public sAnoMes  As String
Public NumMeses As String


Private strSQL As String

 Public Sub Cargar(ByVal Tipo As String)
 Select Case Tipo
 Case "41", "42", "43", "44", "45", "46", "47", "48", "49"
    strSQL = "EXEC GERENCIA_MUESTRA_FLUJO_CAJA_DEUDA_DETALLE '" & Tipo & "'"
    Set grxDatos.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
 Case "13"
    strSQL = "EXEC GERENCIAL_FLUJO_CAJA_DEUDA_FACTURAS_DOLARES_DETALLE "
    Set grxDatos.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

End Select
 End Sub
 
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Imprimir
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub Imprimir()
    On Error GoTo SALTO_ERROR
    
    Dim oo As Object
    Dim sRutaLogo As String, sAnoMes As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = CStr(DevuelveCampo(strSQL, cCONNECT))
    
    oo.Workbooks.Open vRuta & "\rptFlujoDeCajaEgresosDetalle.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, grxDatos.ADORecordset, sAnoMes, NumMeses
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

