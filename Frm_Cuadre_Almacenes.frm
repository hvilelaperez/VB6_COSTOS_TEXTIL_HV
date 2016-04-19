VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form Frm_Cuadre_Almacenes 
   Caption         =   "Cuadre De Almacenes 38 y 07"
   ClientHeight    =   6915
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10590
   LinkTopic       =   "Form1"
   ScaleHeight     =   6915
   ScaleWidth      =   10590
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   8040
      TabIndex        =   8
      Top             =   6360
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Cuadre_Almacenes.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame2 
      Height          =   5295
      Left            =   0
      TabIndex        =   1
      Top             =   960
      Width           =   10575
      Begin GridEX20.GridEX GridEX1 
         Height          =   5055
         Left            =   75
         TabIndex        =   3
         Top             =   120
         Width           =   10455
         _ExtentX        =   18441
         _ExtentY        =   8916
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Cuadre_Almacenes.frx":0090
         Column(2)       =   "Frm_Cuadre_Almacenes.frx":0158
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Cuadre_Almacenes.frx":01FC
         FormatStyle(2)  =   "Frm_Cuadre_Almacenes.frx":0334
         FormatStyle(3)  =   "Frm_Cuadre_Almacenes.frx":03E4
         FormatStyle(4)  =   "Frm_Cuadre_Almacenes.frx":0498
         FormatStyle(5)  =   "Frm_Cuadre_Almacenes.frx":0570
         FormatStyle(6)  =   "Frm_Cuadre_Almacenes.frx":0628
         ImageCount      =   0
         PrinterProperties=   "Frm_Cuadre_Almacenes.frx":0708
      End
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10575
      Begin VB.OptionButton Opt_Diferencias 
         Caption         =   "Diferencias"
         Height          =   195
         Left            =   2640
         TabIndex        =   7
         Top             =   480
         Width           =   1335
      End
      Begin VB.OptionButton Opt_Todo 
         Caption         =   "Todo"
         Height          =   195
         Left            =   2640
         TabIndex        =   6
         Top             =   240
         Value           =   -1  'True
         Width           =   975
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   9000
         TabIndex        =   2
         Top             =   240
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   1080
         TabIndex        =   4
         Top             =   240
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   65536003
         CurrentDate     =   37887
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año-Mes"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   240
         Width           =   630
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   6480
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Cuadre_Almacenes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sopcion As String
Public sDopcion As String
Private Sub Form_Load()
dtpAnoMes.Value = Date
sopcion = ""
sDopcion = "Todos"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
CARGA_GRID
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        If GridEX1.RowCount = 0 Then Exit Sub
        Reporte
    Case "SALIR"
        Unload Me

End Select

End Sub
Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Rpt_CuadreAlmacenes.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "reporte", GridEX1.ADORecordset, Year(dtpAnoMes) & "-" & Format(Month(dtpAnoMes), "00"), sDopcion, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub


Public Sub CARGA_GRID()
Dim strSQL As String
On Error GoTo err_Carga

strSQL = "exec costos_cuadre_almacen_38_07_mes_soles_kilos '" & Format(dtpAnoMes, "YYYY") & "','" & Format(dtpAnoMes, "MM") & "','" & sopcion & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.FrozenColumns = 5


GridEX1.Columns("COD_ORDTRA").Width = 900
GridEX1.Columns("COD_ORDTRA").Caption = "Partida"


GridEX1.Columns("COD_TELA").Width = 1100
GridEX1.Columns("COD_TELA").Caption = "Tela"

GridEX1.Columns("COD_COMB").Width = 900
GridEX1.Columns("COD_COMB").Caption = "Comb"

GridEX1.Columns("COD_COLOR").Width = 900
GridEX1.Columns("COD_COLOR").Caption = "Color"

GridEX1.Columns("COD_TALLA").Width = 600
GridEX1.Columns("COD_TALLA").Caption = "Talla"


GridEX1.Columns("SOLES_ENVIADOS_38").Width = 1200
GridEX1.Columns("SOLES_ENVIADOS_38").Caption = "S/ Enviados 38"

GridEX1.Columns("KILOS_ENVIADOS_38").Width = 1200
GridEX1.Columns("KILOS_ENVIADOS_38").Caption = "Kg Enviados 38"

GridEX1.Columns("SOLES_RECIBIDOS").Width = 1200
GridEX1.Columns("SOLES_RECIBIDOS").Caption = "S/. Recibidos"

GridEX1.Columns("KILOS_RECIBIDOS").Width = 1100
GridEX1.Columns("KILOS_RECIBIDOS").Caption = "KG Recibidos"

GridEX1.Columns("DIFERENCIA").Width = 1100
GridEX1.Columns("DIFERENCIA").Caption = "Diferencia"






GridEX1.FrozenColumns = 4

Exit Sub
err_Carga:
    ErrorHandler err, "CARGA_GRID"
End Sub

Private Sub Opt_Diferencias_Click()
sopcion = "D"
sDopcion = "Diferencias"
End Sub

Private Sub Opt_Todo_Click()
sopcion = ""
sDopcion = "Todos"
End Sub
