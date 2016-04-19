VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmValorizacionHiloCrudoTintoHilos 
   Caption         =   "Valorizacion "
   ClientHeight    =   6060
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11520
   LinkTopic       =   "Form1"
   ScaleHeight     =   6060
   ScaleWidth      =   11520
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraValorizar 
      Caption         =   "Valorizar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   3000
      TabIndex        =   8
      Top             =   3120
      Visible         =   0   'False
      Width           =   4095
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   840
         TabIndex        =   11
         Top             =   1320
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmValorizacionHiloCrudoTintoHilos.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.TextBox TxtImpValorizado 
         Height          =   285
         Left            =   2400
         TabIndex        =   9
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox TxtImpValorizadoDol 
         Height          =   285
         Left            =   2400
         TabIndex        =   10
         Top             =   765
         Width           =   1095
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Imp. Valorizado Soles"
         Height          =   195
         Left            =   480
         TabIndex        =   13
         Top             =   450
         Width           =   1515
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Imp. Valorizado Dolares"
         Height          =   195
         Left            =   480
         TabIndex        =   12
         Top             =   840
         Width           =   1665
      End
   End
   Begin VB.Frame Ç 
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   4095
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   10080
         TabIndex        =   2
         Top             =   135
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   8160
         TabIndex        =   3
         Top             =   240
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   60096515
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   7200
         TabIndex        =   5
         Top             =   360
         Width           =   750
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         Height          =   195
         Index           =   2
         Left            =   240
         TabIndex        =   4
         Top             =   315
         Width           =   660
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3120
      TabIndex        =   6
      Top             =   5505
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"FrmValorizacionHiloCrudoTintoHilos.frx":008D
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4545
      Left            =   0
      TabIndex        =   7
      Top             =   840
      Width           =   11445
      _ExtentX        =   20188
      _ExtentY        =   8017
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmValorizacionHiloCrudoTintoHilos.frx":0167
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmValorizacionHiloCrudoTintoHilos.frx":04B9
      Column(2)       =   "FrmValorizacionHiloCrudoTintoHilos.frx":0581
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmValorizacionHiloCrudoTintoHilos.frx":0625
      FormatStyle(2)  =   "FrmValorizacionHiloCrudoTintoHilos.frx":075D
      FormatStyle(3)  =   "FrmValorizacionHiloCrudoTintoHilos.frx":080D
      FormatStyle(4)  =   "FrmValorizacionHiloCrudoTintoHilos.frx":08C1
      FormatStyle(5)  =   "FrmValorizacionHiloCrudoTintoHilos.frx":0999
      FormatStyle(6)  =   "FrmValorizacionHiloCrudoTintoHilos.frx":0A51
      FormatStyle(7)  =   "FrmValorizacionHiloCrudoTintoHilos.frx":0B31
      FormatStyle(8)  =   "FrmValorizacionHiloCrudoTintoHilos.frx":0FE9
      ImageCount      =   1
      ImagePicture(1) =   "FrmValorizacionHiloCrudoTintoHilos.frx":1435
      PrinterProperties=   "FrmValorizacionHiloCrudoTintoHilos.frx":1787
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   600
      Top             =   5640
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmValorizacionHiloCrudoTintoHilos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub Form_Load()
DTAnoMes.Value = Date
FillAlmacen
End Sub

Private Sub FillAlmacen()
Dim rstAux As ADODB.Recordset, strSQL As String
    
    strSQL = "TH_MUESTRA_ALMACENES_TINTO_CRUDO"
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    cboAlmacen.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            cboAlmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
            .MoveNext
        Loop
        .Close
    End With
    If cboAlmacen.ListCount > 0 Then cboAlmacen.ListIndex = 0
    Set rstAux = Nothing
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oparent Is Nothing Then oparent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "VALORIZAR"
    FraValorizar.Visible = True
    TxtImpValorizado.Text = GridEX1.Value(GridEX1.Columns("Imp_Valorizado_Soles").Index)
    TxtImpValorizadoDol.Text = GridEX1.Value(GridEX1.Columns("Imp_Valorizado_Dolares").Index)
    TxtImpValorizado.SetFocus
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Call CARGA_GRID
End Sub

Sub CARGA_GRID()
strSQL = "costos_th_muestra_ingresos_hilados_crudos_por_valorizar '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Num_MovStk").Width = 750
GridEX1.Columns("Num_Secuencia").Width = 550
GridEX1.Columns("Nom_Cliente").Width = 1500
GridEX1.Columns("Guia").Width = 1800
GridEX1.Columns("Hilado").Width = 1000
GridEX1.Columns("Cod_Calidad").Width = 900
GridEX1.Columns("Kgs_Pesados").Width = 1200
GridEX1.Columns("Imp_Valorizado_Soles").Width = 1800
GridEX1.Columns("Imp_Valorizado_Dolares").Width = 1800

GridEX1.Columns("Num_MovStk").Caption = "Mov."
GridEX1.Columns("Num_Secuencia").Caption = "Sec."
GridEX1.Columns("Nom_Cliente").Caption = "Cliente"
GridEX1.Columns("Imp_Valorizado_Soles").Caption = "Imp. Valoriz. S/."
GridEX1.Columns("Imp_Valorizado_Soles").Caption = "Imp. Valoriz. USD"

GridEX1.FrozenColumns = 5

End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptValorizacionMatPrimaTelCru.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    strSQL = "costos_th_muestra_ingresos_hilados_crudos_por_valorizar '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    oo.Run "reporte", strSQL, cboAlmacen.Text, Year(DTAnoMes) & "-" & Format(Month(DTAnoMes), "00"), cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Call Valorizar
End Select
FraValorizar.Visible = False
End Sub

Private Sub TxtImpValorizado_GotFocus()
SelectionText TxtImpValorizado
End Sub

Private Sub TxtImpValorizado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
Else
    Call SoloNumeros(TxtImpValorizado, KeyAscii, True, 3)
End If
End Sub

Private Sub TxtImpValorizadoDol_GotFocus()
SelectionText TxtImpValorizadoDol
End Sub

Private Sub TxtImpValorizadoDol_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
Else
    Call SoloNumeros(TxtImpValorizadoDol, KeyAscii, True, 3)
End If
End Sub


Sub Valorizar()
On Error GoTo errValorizar

If Trim(TxtImpValorizado.Text) = "" Then TxtImpValorizado.Text = "0"
If Trim(TxtImpValorizadoDol.Text) = "" Then TxtImpValorizadoDol.Text = "0"

strSQL = "costos_actualiza_val_th_movistk_crudo_clientes '" & Mid(cboAlmacen.Text, 1, 2) & "','" & GridEX1.Value(GridEX1.Columns("Num_MovStk").Index) & "','" & GridEX1.Value(GridEX1.Columns("Num_Secuencia").Index) & "'," & CDbl(TxtImpValorizado.Text) & "," & CDbl(TxtImpValorizadoDol.Text)
ExecuteCommandSQL cCONNECT, strSQL

Call CARGA_GRID

Exit Sub
errValorizar:
    MsgBox err.Description, vbCritical, "Valorizar"
End Sub
