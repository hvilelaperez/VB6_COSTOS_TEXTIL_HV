VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmResHilTelServ 
   Caption         =   "Resumen Hilos/Telas en servicio mensual"
   ClientHeight    =   5895
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10650
   LinkTopic       =   "Form1"
   ScaleHeight     =   5895
   ScaleWidth      =   10650
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4080
      TabIndex        =   8
      Top             =   5310
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmResHilTelServ.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX gexLista 
      Height          =   4185
      Left            =   -15
      TabIndex        =   7
      Top             =   1020
      Width           =   10590
      _ExtentX        =   18680
      _ExtentY        =   7382
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmResHilTelServ.frx":008E
      Column(2)       =   "frmResHilTelServ.frx":0156
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmResHilTelServ.frx":01FA
      FormatStyle(2)  =   "frmResHilTelServ.frx":0332
      FormatStyle(3)  =   "frmResHilTelServ.frx":03E2
      FormatStyle(4)  =   "frmResHilTelServ.frx":0496
      FormatStyle(5)  =   "frmResHilTelServ.frx":056E
      FormatStyle(6)  =   "frmResHilTelServ.frx":0626
      ImageCount      =   0
      PrinterProperties=   "frmResHilTelServ.frx":0706
   End
   Begin VB.Frame Frame1 
      Height          =   1005
      Left            =   15
      TabIndex        =   5
      Top             =   15
      Width           =   10590
      Begin VB.OptionButton optTelTen 
         Caption         =   "Tela Teñida en Servicio de Post-Teñido"
         Height          =   255
         Left            =   2775
         TabIndex        =   3
         Top             =   675
         Width           =   3525
      End
      Begin VB.OptionButton optTelaCru 
         Caption         =   "Tela Cruda en Servicio de Teñido"
         Height          =   255
         Left            =   2775
         TabIndex        =   2
         Top             =   420
         Width           =   3075
      End
      Begin VB.OptionButton optHilo 
         Caption         =   "Hilo en Servicio de Tejido"
         Height          =   255
         Left            =   2775
         TabIndex        =   1
         Top             =   150
         Width           =   3075
      End
      Begin MSComCtl2.DTPicker dtpFecIni 
         Height          =   285
         Left            =   945
         TabIndex        =   0
         Top             =   345
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "yyyy MMM"
         Format          =   54853635
         CurrentDate     =   38894
      End
      Begin FunctionsButtons.FunctButt fnbBuscar 
         Height          =   495
         Left            =   9120
         TabIndex        =   4
         Top             =   285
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
      Begin VB.Label Label1 
         Caption         =   "Año/Mes"
         Height          =   195
         Left            =   165
         TabIndex        =   6
         Top             =   390
         Width           =   735
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   630
      Top             =   5445
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmResHilTelServ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String, sErr As String, sTit As String

Private Sub dtpFecIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub fnbBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo ErrBusq
    
    sTit = "Mostrar "
    strSQL = "EXEC "
    Select Case True
    Case optHilo
        sTit = sTit & " Hilo Crudo en servicio de Tejido"
        strSQL = strSQL & "COSTOS_STOCKS_EN_SERVICIO_HILADOS_TEJE_RESUMEN"
    Case optTelaCru
        sTit = sTit & " Tela Cruda en servicio de Teñido"
        strSQL = strSQL & "COSTOS_STOCKS_EN_SERVICIO_TENIDO_RESUMEN"
    Case optTelTen
        sTit = sTit & " Tela Teñida en servicio de Post-Teñido"
        strSQL = strSQL & "COSTOS_STOCKS_EN_SERVICIO_POST_TENIDO_RESUMEN"
    End Select
    strSQL = strSQL & " '" & Format(dtpFecIni, "yyyy") & "', '" & Format(dtpFecIni, "mm") & "'"
    
    Screen.MousePointer = 11
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    gexLista.Columns("DES_PROVEEDOR").Width = 3390
    gexLista.Columns("SER_ORDCOMP").Width = 375
    gexLista.Columns("COD_ORDCOMP").Width = 885
    gexLista.Columns("Enviado_Soles").Width = 945
    gexLista.Columns("Entregado_Soles").Width = 1095
    gexLista.Columns("Saldo_Soles").Width = 765
    gexLista.Columns("FEC_ULT_ENTREGA").Width = 990
    gexLista.Columns("SALDO_TOTAL").Width = 1170
    gexLista.Columns("SALDO_POR_AJUSTAR").Width = 600
    
    gexLista.Columns("DES_PROVEEDOR").Caption = "Proveedor"
    gexLista.Columns("SER_ORDCOMP").Caption = "Ser"
    gexLista.Columns("COD_ORDCOMP").Caption = "Ord.Comp."
    gexLista.Columns("Enviado_Soles").Caption = "S/.Enviado"
    gexLista.Columns("Entregado_Soles").Caption = "S/.Entregado"
    gexLista.Columns("Saldo_Soles").Caption = "S/.Saldo"
    gexLista.Columns("FEC_ULT_ENTREGA").Caption = "Ult.Entrega"
    gexLista.Columns("SALDO_TOTAL").Visible = False
    gexLista.Columns("SALDO_POR_AJUSTAR").Visible = False
    
    Screen.MousePointer = 0
Exit Sub
ErrBusq:
    sErr = err.Description
    Screen.MousePointer = 0
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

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
    
    'fnbBuscar_ActionClick 0, 0, ""
    
    If Me.gexLista.RowCount = 0 Then Exit Sub
    
    strSQL = "select ruta_logo from seguridad..seg_empresas where cod_Empresa='" & vemp & "'"
    
    Screen.MousePointer = 11
    
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\ReshiloTelaServ.xlt"
    oo.Visible = True
    oo.Run "REPORTE", Format(dtpFecIni, "yyyy"), Format(dtpFecIni, "mm"), _
    gexLista.ADORecordset.Clone, CStr(DevuelveCampo(strSQL, cCONNECT)), cCONNECT
    
    Screen.MousePointer = vbNormal
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
ErrorImpresion:
    Screen.MousePointer = 0
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub


Private Sub optHilo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub optTelaCru_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub optTelTen_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub
