VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmTelasOpVal 
   Caption         =   "Telas Valorizadas por Año-Mes-OP"
   ClientHeight    =   6285
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10680
   LinkTopic       =   "Form1"
   ScaleHeight     =   6285
   ScaleWidth      =   10680
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   885
      Left            =   60
      TabIndex        =   5
      Top             =   0
      Width           =   10515
      Begin FunctionsButtons.FunctButt fnbBuscar 
         Height          =   495
         Left            =   8970
         TabIndex        =   2
         Top             =   195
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
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   2100
         MaxLength       =   2
         TabIndex        =   1
         Top             =   315
         Width           =   435
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   1320
         MaxLength       =   4
         TabIndex        =   0
         Top             =   315
         Width           =   705
      End
      Begin VB.Label Label1 
         Caption         =   "Año Mes"
         Height          =   225
         Left            =   360
         TabIndex        =   6
         Top             =   345
         Width           =   825
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4095
      TabIndex        =   4
      Top             =   5700
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmTelasOpVal.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX gexTela 
      Height          =   4695
      Left            =   60
      TabIndex        =   3
      Top             =   900
      Width           =   10515
      _ExtentX        =   18547
      _ExtentY        =   8281
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmTelasOpVal.frx":0090
      Column(2)       =   "frmTelasOpVal.frx":0158
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmTelasOpVal.frx":01FC
      FormatStyle(2)  =   "frmTelasOpVal.frx":0334
      FormatStyle(3)  =   "frmTelasOpVal.frx":03E4
      FormatStyle(4)  =   "frmTelasOpVal.frx":0498
      FormatStyle(5)  =   "frmTelasOpVal.frx":0570
      FormatStyle(6)  =   "frmTelasOpVal.frx":0628
      ImageCount      =   0
      PrinterProperties=   "frmTelasOpVal.frx":0708
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   390
      Top             =   5700
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmTelasOpVal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String, sErr As String, sTit As String

Private Sub fnbBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo ErrBusq
Dim fmtAux As JSFmtCondition

    sTit = "Muestra Telas Valorizadas O/P"
    strSQL = "EXEC CT_MUESTRA_TELAS_VALORIZADAS_ANO_MES_OP '" & txtAno & _
             "', '" & txtMes & "'"
    Screen.MousePointer = 11
    Set gexTela.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Set fmtAux = gexTela.FmtConditions.Add(gexTela.Columns("Tipo").Index, jgexEqual, 2)
    fmtAux.FormatStyle.BackColor = &H80000018
    
    gexTela.Columns("Tipo").Width = 240
    gexTela.Columns("OP").Width = 540
    gexTela.Columns("Estilo_Cliente").Width = 1500
    gexTela.Columns("Abr_cliente").Width = 660
    gexTela.Columns("Descripcion").Width = 1650
    gexTela.Columns("Tela").Width = 1140
    gexTela.Columns("Comb").Width = 1080
    gexTela.Columns("Color").Width = 1080
    gexTela.Columns("Talla").Width = 525
    gexTela.Columns("Kilos").Width = 765
    gexTela.Columns("Importe_Valorizado_Soles").Width = 1050
    gexTela.Columns("Importe_Valorizado_Dolares").Width = 1500
    gexTela.Columns("Costo_Kg_Dolares").Width = 1140
    
    gexTela.Columns("Tipo").Visible = False
    gexTela.Columns("OP").Caption = "NP"
    gexTela.Columns("Estilo_Cliente").Caption = "Estilo Cliente"
    gexTela.Columns("Abr_cliente").Caption = "Cliente"
    gexTela.Columns("Descripcion").Caption = "Descripcion"
    gexTela.Columns("Tela").Caption = "Tela"
    gexTela.Columns("Comb").Caption = "Combinac."
    gexTela.Columns("Color").Caption = "Color"
    gexTela.Columns("Talla").Caption = "Talla"
    gexTela.Columns("Kilos").Caption = "Kilos"
    gexTela.Columns("Importe_Valorizado_Soles").Caption = "Imp.Val S/."
    gexTela.Columns("Importe_Valorizado_Dolares").Caption = "Imp.Val US$"
    gexTela.Columns("Costo_Kg_Dolares").Caption = "Costo Kg US$"
    
    gexTela.FrozenColumns = 3
    
    Screen.MousePointer = 0
Exit Sub
ErrBusq:
    sErr = err.Description
    Screen.MousePointer = 0
    
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

Private Sub fnbBuscar_GotFocus()
    fnbBuscar_ActionClick 0, 0, ""
End Sub

Private Sub Form_Unload(Cancel As Integer)
'    If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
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
    
    If gexTela.RowCount = 0 Then Exit Sub
    
    strSQL = "select ruta_logo from seguridad..seg_empresas where cod_Empresa='" & vemp1 & "'"
    
    Screen.MousePointer = 11
        
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\TelasOpVal.xlt"
    oo.Visible = True
    oo.Run "REPORTE", gexTela.ADORecordset, txtAno, txtMes, CStr(DevuelveCampo(strSQL, cCONNECT)), cCONNECT
    
    Screen.MousePointer = vbNormal
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
ErrorImpresion:
    Screen.MousePointer = 0
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        txtMes = Format(txtMes, "00")
        SendKeys "{TAB}"
    End If
End Sub
