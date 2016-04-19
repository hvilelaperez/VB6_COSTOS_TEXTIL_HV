VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_Analitico 
   Caption         =   "Analitico De Partidas"
   ClientHeight    =   6300
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10830
   LinkTopic       =   "Form1"
   ScaleHeight     =   6300
   ScaleWidth      =   10830
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   8280
      TabIndex        =   1
      Top             =   5760
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Analitico.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5775
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10815
      _ExtentX        =   19076
      _ExtentY        =   10186
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_Analitico.frx":0090
      Column(2)       =   "Frm_Analitico.frx":0158
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Analitico.frx":01FC
      FormatStyle(2)  =   "Frm_Analitico.frx":0334
      FormatStyle(3)  =   "Frm_Analitico.frx":03E4
      FormatStyle(4)  =   "Frm_Analitico.frx":0498
      FormatStyle(5)  =   "Frm_Analitico.frx":0570
      FormatStyle(6)  =   "Frm_Analitico.frx":0628
      ImageCount      =   0
      PrinterProperties=   "Frm_Analitico.frx":0708
   End
End
Attribute VB_Name = "Frm_Analitico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public scod_fabrica As String
Public scod_ordpro As String
Public Cadena As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "SALIR"
        Unload Me
End Select
End Sub
Public Sub CARGA_GRID()
Dim strSQL As String
Dim fmtAux As JSFmtCondition
On Error GoTo err_Carga

strSQL = "exec COSTOS_MUESTRA_DETALLE_POR_NP_PARTIDA '" & scod_fabrica & "','" & scod_ordpro & "'"
Cadena = strSQL

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set fmtAux = GridEX1.FmtConditions.Add(GridEX1.Columns("cod_ordtra").Index, jgexEqual, UCase(Trim("TOTAL")))
fmtAux.FormatStyle.BackColor = &HC0C000 '&H808000
    
GridEX1.Columns("cod_ordtra").Caption = "Partida"
GridEX1.Columns("cod_ordtra").Width = 700

GridEX1.Columns("Tela").Width = 2500
GridEX1.Columns("Comb").Width = 1500
GridEX1.Columns("Color").Width = 1600
GridEX1.Columns("Talla").Width = 600

GridEX1.Columns("Kilos_a_corte").Width = 1100
GridEX1.Columns("Costo_kg_hilado").Width = 1100
GridEX1.Columns("Costo_acumulado_tejeduria").Width = 1100
GridEX1.Columns("Costo_acumulado_tinto").Width = 1100
'GridEX1.Columns("Costo_kg_tinto").Width = 1100
GridEX1.Columns("horas_proceso").Width = 1100
GridEX1.Columns("Costo_QYC").Width = 1100
GridEX1.Columns("kgs_crudo_tenidos").Width = 1100

Exit Sub
err_Carga:
    ErrorHandler err, "CARGA_GRID"
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object

    Set oo = CreateObject("excel.application")
    
    
    oo.Workbooks.Open vRuta & "\Rpt_Analitico_Partida.XLT"
       
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Cadena, scod_ordpro, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub





