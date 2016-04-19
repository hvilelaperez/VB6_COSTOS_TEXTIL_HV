VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmVerPrendaTolerancia 
   Caption         =   "Ver Detalle"
   ClientHeight    =   4320
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12690
   LinkTopic       =   "Form1"
   ScaleHeight     =   4320
   ScaleWidth      =   12690
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   4095
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11055
      _ExtentX        =   19500
      _ExtentY        =   7223
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmVerPrendaTolerancia.frx":0000
      Column(2)       =   "frmVerPrendaTolerancia.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmVerPrendaTolerancia.frx":016C
      FormatStyle(2)  =   "frmVerPrendaTolerancia.frx":02A4
      FormatStyle(3)  =   "frmVerPrendaTolerancia.frx":0354
      FormatStyle(4)  =   "frmVerPrendaTolerancia.frx":0408
      FormatStyle(5)  =   "frmVerPrendaTolerancia.frx":04E0
      FormatStyle(6)  =   "frmVerPrendaTolerancia.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmVerPrendaTolerancia.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1110
      Left            =   11280
      TabIndex        =   1
      Top             =   480
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   1958
      Custom          =   $"frmVerPrendaTolerancia.frx":0850
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmVerPrendaTolerancia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
Public sCodProveedor As String
Public sCod_OrdPro As String
Public sCod_FamItem As String


Sub Cargar_Grid()
On Error GoTo Fall
Dim strSQL As String
    strSQL = "cf_muestra_prendas_proveedores_exceso_tolerancia_segundas_detalle '" & sCodProveedor & "','" & sCod_FamItem & "','" & sCod_OrdPro & "'"
    Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Me.GridEX1.Columns("tipo_movimiento").Width = 3500
    
    Exit Sub
Fall:
    MsgBox err.Description
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
    ImprimirReporte
    Case "SALIR"
        Unload Me
        
    End Select
End Sub


 Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
7
strSQL = "cf_muestra_prendas_proveedores_exceso_tolerancia_segundas_detalle '" & sCodProveedor & "','" & sCod_FamItem & "','" & sCod_OrdPro & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Control_Prendas_Segundas.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo
Set oo = Nothing

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub
