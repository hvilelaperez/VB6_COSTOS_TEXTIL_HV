VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmDetalleManoObra 
   Caption         =   "Detalle"
   ClientHeight    =   5175
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12450
   LinkTopic       =   "frmDetalleManoObra"
   ScaleHeight     =   5175
   ScaleWidth      =   12450
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexLista 
      Height          =   3945
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   12120
      _ExtentX        =   21378
      _ExtentY        =   6959
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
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
      Column(1)       =   "frmDetalleManoObra.frx":0000
      Column(2)       =   "frmDetalleManoObra.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmDetalleManoObra.frx":016C
      FormatStyle(2)  =   "frmDetalleManoObra.frx":02A4
      FormatStyle(3)  =   "frmDetalleManoObra.frx":0354
      FormatStyle(4)  =   "frmDetalleManoObra.frx":0408
      FormatStyle(5)  =   "frmDetalleManoObra.frx":04E0
      FormatStyle(6)  =   "frmDetalleManoObra.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmDetalleManoObra.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4440
      TabIndex        =   1
      Top             =   4320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~IMPRIMIR~True~True~&Imprimir~0~0~1~~0~False~False~&Imprimir~~1~0~SALIR~True~True~&Salir~1~0~3~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmDetalleManoObra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

 Public sCodfabrica As String
 Public sCod_OrdPro As String
 Public sAnio As String
 Public sSem As String
 Public sSector As String



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
    Reporte
    Case "SALIR"
        Unload Me
    End Select
End Sub

Public Sub MostrarLista()
On Error GoTo ErrDet
Dim fmcAux As JSFmtCondition
    
    Screen.MousePointer = 11
    
    Strsql = "EXEC COSTOS_ENCUENTRA_DETALLE_NP_ANO_SEMANA_SECTOR '" & sCod_fabrica & _
           "', '" & sCod_OrdPro & "', '" & sAnio & "', '" & _
           sSem & "', '" & sSector & "'"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)
    
    'gexLista.Columns("Almacen").Width = 2865
    'gexLista.Columns("Num_MovStk").Width = 780
    'gexLista.Columns("Num_Guia").Width = 1020
    'gexLista.Columns("Proveedor").Width = 2025
    'gexLista.Columns("Fec_MovStk").Width = 990
    'gexLista.Columns("Tipo_Mov").Width = 1920
    'gexLista.Columns("Prendas").Width = 720
    'gexLista.Columns("Imp_Dolares").Width = 1020
    
    'gexLista.Columns("Almacen").Caption = "Almacen"
    'gexLista.Columns("Num_MovStk").Caption = "Nro.Mov."
    'gexLista.Columns("Num_Guia").Caption = "Guia"
    'gexLista.Columns("Proveedor").Caption = "Proveedor"
    'gexLista.Columns("Fec_MovStk").Caption = "Fec.Mov."
    'gexLista.Columns("Tipo_Mov").Caption = "T.Movim."
    'gexLista.Columns("Prendas").Caption = "Prendas"
    'gexLista.Columns("Imp_Dolares").Caption = "Importe(US$)"
    
    Screen.MousePointer = 0
Exit Sub
ErrDet:
    sErr = err.Description
    Screen.MousePointer = 0
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

Sub Reporte()
Dim Strsql As String
Dim sMaquina As String
Dim sMaterial As String
On Error GoTo Errox
 
Dim oo As Object
Dim Ruta As String
Ruta = ""

Ruta = vRuta & "\DetalleCostosmanoXRegistro.XLT"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "reporte", gexLista.ADORecordset
Set oo = Nothing
Exit Sub

Errox:
    ErrorHandler err, "Reporte"
End Sub
