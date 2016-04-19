VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmCosDetCnf 
   Caption         =   "Form1"
   ClientHeight    =   6015
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14190
   LinkTopic       =   "Form1"
   ScaleHeight     =   6015
   ScaleWidth      =   14190
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexLista 
      Height          =   5265
      Left            =   60
      TabIndex        =   0
      Top             =   45
      Width           =   14040
      _ExtentX        =   24765
      _ExtentY        =   9287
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
      Column(1)       =   "frmCosDetCnf.frx":0000
      Column(2)       =   "frmCosDetCnf.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmCosDetCnf.frx":016C
      FormatStyle(2)  =   "frmCosDetCnf.frx":02A4
      FormatStyle(3)  =   "frmCosDetCnf.frx":0354
      FormatStyle(4)  =   "frmCosDetCnf.frx":0408
      FormatStyle(5)  =   "frmCosDetCnf.frx":04E0
      FormatStyle(6)  =   "frmCosDetCnf.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmCosDetCnf.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5835
      TabIndex        =   1
      Top             =   5430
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
Attribute VB_Name = "frmCosDetCnf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_fabrica As String, sCod_OrdPro As String, sCod_Almacen As String, _
       sAno As String, sMes As String, sProceso As String
Dim strSQL As String, sErr As String, sTit As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "SALIR"
        Unload Me
    End Select
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
    
    If gexLista.RowCount = 0 Then Exit Sub
    
    strSQL = "select ruta_logo from seguridad..seg_empresas where cod_Empresa='" & vemp1 & "'"
    
    Screen.MousePointer = 11
    
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\CostServCnf.xlt"
    oo.Visible = True
    oo.Run "REPORTE", sCod_fabrica, sCod_OrdPro, sCod_Almacen, sAno, sMes, CStr(DevuelveCampo(strSQL, cCONNECT)), cCONNECT
    
    Screen.MousePointer = vbNormal
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
ErrorImpresion:
    Screen.MousePointer = 0
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

Public Sub MostrarLista()
On Error GoTo ErrDet
Dim fmcAux As JSFmtCondition
    
    Me.Caption = "Detalle de Servicios de Confeccion : " & sCod_OrdPro & " Almacen : " & _
                 sCod_Almacen & " Año-Mes : " & sAno & "-" & sMes
    
    Screen.MousePointer = 11
    
    strSQL = "EXEC CT_MUESTRA_SERVICIOS_CONFECCION_DETALLE_OP '" & sCod_fabrica & _
           "', '" & sCod_OrdPro & "', '" & sCod_Almacen & "', '" & _
           sAno & "', '" & sMes & "','" & sProceso & "'"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    gexLista.Columns("Almacen").Width = 2865
    gexLista.Columns("Num_MovStk").Width = 780
    gexLista.Columns("Num_Guia").Width = 1020
    gexLista.Columns("Proveedor").Width = 2025
    gexLista.Columns("Fec_MovStk").Width = 990
    gexLista.Columns("Tipo_Mov").Width = 1920
    gexLista.Columns("Prendas").Width = 720
    gexLista.Columns("Imp_Dolares").Width = 1020
    
    gexLista.Columns("Almacen").Caption = "Almacen"
    gexLista.Columns("Num_MovStk").Caption = "Nro.Mov."
    gexLista.Columns("Num_Guia").Caption = "Guia"
    gexLista.Columns("Proveedor").Caption = "Proveedor"
    gexLista.Columns("Fec_MovStk").Caption = "Fec.Mov."
    gexLista.Columns("Tipo_Mov").Caption = "T.Movim."
    gexLista.Columns("Prendas").Caption = "Prendas"
    gexLista.Columns("Imp_Dolares").Caption = "Importe(US$)"
    
    Screen.MousePointer = 0
Exit Sub
ErrDet:
    sErr = err.Description
    Screen.MousePointer = 0
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

