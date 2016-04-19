VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_ManCosMinConf 
   Caption         =   "Mantenimiento Costos Minutos Confección"
   ClientHeight    =   5025
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10890
   LinkTopic       =   "Form1"
   ScaleHeight     =   5025
   ScaleWidth      =   10890
   StartUpPosition =   3  'Windows Default
   Begin GridEX20.GridEX DG_EstCli 
      Height          =   4050
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   10680
      _ExtentX        =   18838
      _ExtentY        =   7144
      Version         =   "2.0"
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   1
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "Frm_ManCosMinConf.frx":0000
      Column(2)       =   "Frm_ManCosMinConf.frx":00C8
      FormatStylesCount=   8
      FormatStyle(1)  =   "Frm_ManCosMinConf.frx":016C
      FormatStyle(2)  =   "Frm_ManCosMinConf.frx":02A4
      FormatStyle(3)  =   "Frm_ManCosMinConf.frx":0354
      FormatStyle(4)  =   "Frm_ManCosMinConf.frx":0408
      FormatStyle(5)  =   "Frm_ManCosMinConf.frx":04E0
      FormatStyle(6)  =   "Frm_ManCosMinConf.frx":0598
      FormatStyle(7)  =   "Frm_ManCosMinConf.frx":0678
      FormatStyle(8)  =   "Frm_ManCosMinConf.frx":0724
      ImageCount      =   0
      PrinterProperties=   "Frm_ManCosMinConf.frx":07D4
   End
   Begin FunctionsButtons.FunctButt FuncButt1 
      Height          =   675
      Left            =   3218
      TabIndex        =   1
      Top             =   4200
      Width           =   4455
      _ExtentX        =   7858
      _ExtentY        =   1191
      Custom          =   $"Frm_ManCosMinConf.frx":09AC
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1080
      ControlHeigth   =   650
      ControlSeparator=   30
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   360
      Top             =   4440
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_ManCosMinConf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSql  As String
Public Codigo As String
Public Descripcion As String
Dim vCod_Cliente  As String

Private Sub Form_Load()
Dim sSeguridad As String
    
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FuncButt1.FunctionsUser = sSeguridad

buscar

End Sub

Sub buscar()
On Error GoTo ERRX
Dim vBookmark  As Variant
    
    vBookmark = DG_EstCli.Row
    
    strSql = "EXEC DBO.Costos_Minutos_Confeccion 'C'"
    Set DG_EstCli.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    
    Call formato_grid
        
    DG_EstCli.Row = vBookmark
Exit Sub

ERRX:
    errores err.Number
End Sub


Sub formato_grid()

DG_EstCli.Columns("Cod_Tipo_Prendas_Costo").Width = 1000
DG_EstCli.Columns("Cod_Tipo_Prendas_Costo").Caption = "Codigo"

DG_EstCli.Columns("Descripcion").Width = 2000

DG_EstCli.Columns("Costo_Minuto_Corte_Dolares").Width = 2000
DG_EstCli.Columns("Costo_Minuto_Corte_Dolares").Caption = "Costo Muestra Corte Dolares"

DG_EstCli.Columns("Costo_Minuto_Costura_Dolares").Caption = 2000
DG_EstCli.Columns("Costo_Minuto_Costura_Dolares").Caption = "Costo Muestra Costura Dolares"

DG_EstCli.Columns("Costo_Minuto_Acabados_Dolares").Width = 2000
DG_EstCli.Columns("Costo_Minuto_Acabados_Dolares").Caption = "Costo Muestra Acabados Dolares"

DG_EstCli.Columns("Costo_Minuto_Aseguramiento_Dolares").Width = 2000
DG_EstCli.Columns("Costo_Minuto_Aseguramiento_Dolares").Caption = "Costo Muestra Aseguramiento Dolares"



End Sub

Private Sub FuncButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim sFecha As Date, lvSql As String
On Error GoTo hand

Select Case ActionName
Case "ADICIONAR"

  With Frm_DetCosMinConf
    .SACCION = "I"
    .Show 1
     buscar
  End With
  
Case "MODIFICAR"

  If DG_EstCli.RowCount = 0 Then Exit Sub
  With Frm_DetCosMinConf
    .txtCod = DG_EstCli.Value(DG_EstCli.Columns("Cod_Tipo_Prendas_Costo").Index)
    .txtDes = DG_EstCli.Value(DG_EstCli.Columns("descripcion").Index)
    .txtcorte = DG_EstCli.Value(DG_EstCli.Columns("Costo_Minuto_Corte_Dolares").Index)
    .txtcostura = DG_EstCli.Value(DG_EstCli.Columns("Costo_Minuto_Costura_Dolares").Index)
    .txtacabados = DG_EstCli.Value(DG_EstCli.Columns("Costo_Minuto_Acabados_Dolares").Index)
    .txtaseguramiento = DG_EstCli.Value(DG_EstCli.Columns("Costo_Minuto_Aseguramiento_Dolares").Index)
    .txtCod.Enabled = False
    .txtDes.Enabled = False
    .SACCION = "U"
    .Show 1
     buscar
  End With
Case "ELIMINAR"
  If DG_EstCli.RowCount = 0 Then Exit Sub
  If MsgBox("ESTA SEGURO DE ELIMINAR?", vbYesNo, "ELIMINACION") = vbYes Then
 
    lvSql = "Costos_Minutos_Confeccion 'D','" & DG_EstCli.Value(DG_EstCli.Columns("Cod_Tipo_Prendas_Costo").Index) & "'"
  
    ExecuteCommandSQL cCONNECT, lvSql
    buscar
  End If

Case "SALIR"
 Unload Me
End Select

Exit Sub
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub
