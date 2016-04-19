VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmCosDetIn 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Partidas de Tela a Prod. Valorizadas"
   ClientHeight    =   6075
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   14190
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6075
   ScaleWidth      =   14190
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX gexLista 
      Height          =   5265
      Left            =   60
      TabIndex        =   0
      Top             =   60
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
      Column(1)       =   "frmCosDetIn.frx":0000
      Column(2)       =   "frmCosDetIn.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmCosDetIn.frx":016C
      FormatStyle(2)  =   "frmCosDetIn.frx":02A4
      FormatStyle(3)  =   "frmCosDetIn.frx":0354
      FormatStyle(4)  =   "frmCosDetIn.frx":0408
      FormatStyle(5)  =   "frmCosDetIn.frx":04E0
      FormatStyle(6)  =   "frmCosDetIn.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmCosDetIn.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5835
      TabIndex        =   1
      Top             =   5445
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
Attribute VB_Name = "frmCosDetIn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sDes As String, sCod_Fabrica As String, sCod_OrdPro As String, sCod_Tela As String, _
       sCod_Comb As String, sCod_Color As String, sCod_Talla As String, sAno As String, _
       sMes As String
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
    
    oo.Workbooks.Open vRuta & "\PartTelVal.xlt"
    oo.Visible = True
    oo.Run "REPORTE", sCod_Fabrica, sCod_OrdPro, sCod_Tela, sCod_Comb, sCod_Color, _
    sCod_Talla, sAno, sMes, CStr(DevuelveCampo(strSQL, cCONNECT)), cCONNECT
    
    Screen.MousePointer = vbNormal
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
ErrorImpresion:
    Screen.MousePointer = 0
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & Err.Description, vbCritical, "Impresion"
End Sub

Public Sub MostrarLista()
On Error GoTo ErrDet
Dim fmcAux As JSFmtCondition
    
    Me.Caption = "Partidas de Tela a Prod. Valorizadas O/P : " & sCod_OrdPro & " Tela : " & _
                 sCod_Tela & " Año-Mes : " & sAno & "-" & sMes
    
    Screen.MousePointer = 11
    
    strSQL = "EXEC CT_MUESTRA_PARTIDAS_TELA_A_PRODUCCION_OP_VALORIZADAS '" & sCod_Fabrica & _
           "', '" & sCod_OrdPro & "', '" & sCod_Tela & "', '" & sCod_Comb & "', '" & _
           sCod_Color & "', '" & sCod_Talla & "', '" & sAno & "', '" & sMes & "'"
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    gexLista.Columns("Proveedor").Width = 1560
    gexLista.Columns("Partida").Width = 1230
    gexLista.Columns("Tela").Width = 2490
    gexLista.Columns("Color").Width = 615
    gexLista.Columns("Nombre_Color").Width = 1965
    gexLista.Columns("Kilos").Width = 765
    gexLista.Columns("Costo_Kilos_Dol").Width = 810
    gexLista.Columns("Imp_Soles").Width = 870
    gexLista.Columns("Imp_Dolares").Width = 930
    gexLista.Columns("Tipo_Movimiento").Width = 1935
    gexLista.Columns("Fecha").Width = 945
    
    gexLista.Columns("Costo_Kilos_Dol").Caption = "Costo Kg.(US$)"
    gexLista.Columns("Imp_Soles").Caption = "Importe(S/.)"
    gexLista.Columns("Imp_Dolares").Caption = "Importe(US$)"
    gexLista.Columns("Tipo_Movimiento").Caption = "Tip.Movim."
    
    Screen.MousePointer = 0
Exit Sub
ErrDet:
    sErr = Err.Description
    Screen.MousePointer = 0
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub


