VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMantRepXCC 
   Caption         =   "Repuestos por Centro Costo Ano-Mes"
   ClientHeight    =   5340
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6780
   LinkTopic       =   "Form1"
   ScaleHeight     =   5340
   ScaleWidth      =   6780
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraPri 
      Height          =   555
      Left            =   60
      TabIndex        =   1
      Top             =   30
      Width           =   6615
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "&Buscar"
         Height          =   345
         Left            =   5040
         TabIndex        =   4
         Top             =   150
         Width           =   1065
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   960
         TabIndex        =   2
         Top             =   180
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   61407235
         CurrentDate     =   39775
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   90
         TabIndex        =   3
         Top             =   240
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3960
      Left            =   60
      TabIndex        =   0
      Top             =   630
      Width           =   6630
      _ExtentX        =   11695
      _ExtentY        =   6985
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmMantRepXCC.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmMantRepXCC.frx":0352
      Column(2)       =   "frmMantRepXCC.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmMantRepXCC.frx":04BE
      FormatStyle(2)  =   "frmMantRepXCC.frx":05F6
      FormatStyle(3)  =   "frmMantRepXCC.frx":06A6
      FormatStyle(4)  =   "frmMantRepXCC.frx":075A
      FormatStyle(5)  =   "frmMantRepXCC.frx":0832
      FormatStyle(6)  =   "frmMantRepXCC.frx":08EA
      FormatStyle(7)  =   "frmMantRepXCC.frx":09CA
      FormatStyle(8)  =   "frmMantRepXCC.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmMantRepXCC.frx":12CE
      PrinterProperties=   "frmMantRepXCC.frx":1620
   End
   Begin FunctionsButtons.FunctButt fnbOperacion 
      Height          =   510
      Left            =   893
      TabIndex        =   5
      Top             =   4740
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   900
      Custom          =   $"frmMantRepXCC.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   4590
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmMantRepXCC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdBuscar_Click()
    buscar
End Sub

Private Sub buscar()
    Dim strSQL As String

    
strSQL = "costos_hilanderia_muestra_REPUESTOS_CENTRO_COSTOS '" & Year(dtpAnoMes.Value) & "','" & Format(Month(dtpAnoMes.Value), "00") & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.Columns("COD_CENCOSTO").Width = 1500
    GridEX1.Columns("DES_CENCOSTO").Width = 2000
    GridEX1.Columns("Soles").Width = 1000
    GridEX1.Columns("Dolares").Width = 1000
    
    GridEX1.Columns("COD_CENCOSTO").Caption = "Cod. Centro Costo"
    GridEX1.Columns("DES_CENCOSTO").Caption = "Descripcion"
End Sub


Private Sub fnbOperacion_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim sdesc As String
Select Case ActionName
Case "ADICIONAR"
    Load FrmManteRepuestos_CC
    Set FrmManteRepuestos_CC.oParent = Me
    FrmManteRepuestos_CC.sAccion = "I"
    FrmManteRepuestos_CC.sano = Year(dtpAnoMes.Value)
    FrmManteRepuestos_CC.smes = Format(Month(dtpAnoMes.Value), "00")
    FrmManteRepuestos_CC.Show vbModal
    
    If FrmManteRepuestos_CC.vOK = True Then
        buscar
        GridEX1.Row = GridEX1.RowCount
    End If
    Set FrmManteRepuestos_CC = Nothing
Case "MODIFICAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Load FrmManteRepuestos_CC
    FrmManteRepuestos_CC.sAccion = "U"
    sdesc = DevuelveCampo("select  Des_CenCosto   from cn_centrocostos where Cod_CenCosto ='" & GridEX1.Value(GridEX1.Columns("COD_CENCOSTO").Index) & "'", cCONNECT)
    FrmManteRepuestos_CC.TxtDes_cc.Text = sdesc
    FrmManteRepuestos_CC.sano = Year(dtpAnoMes.Value)
    FrmManteRepuestos_CC.smes = Format(Month(dtpAnoMes.Value), "00")
    FrmManteRepuestos_CC.TxtCod_cc.Text = Trim(GridEX1.Value(GridEX1.Columns("COD_CENCOSTO").Index))
    FrmManteRepuestos_CC.txtsoles.Text = GridEX1.Value(GridEX1.Columns("soles").Index)
    FrmManteRepuestos_CC.txtdolares.Text = GridEX1.Value(GridEX1.Columns("dolares").Index)
    FrmManteRepuestos_CC.Show vbModal
    Set FrmManteRepuestos_CC = Nothing
    buscar

Case "ELIMINAR"
 If GridEX1.RowCount > 0 Then
    If MsgBox("Esta seguro de Elimnar el centro de costo? ", vbYesNo, "ADVERTENCIA") = vbYes Then
      sSql = "costos_hilanderia_actualiza_REPUESTOS_CENTRO_COSTOS '" & "D" & "','" & Year(dtpAnoMes.Value) & "','" & Format(Month(dtpAnoMes.Value), "00") & "','" & Trim(GridEX1.Value(GridEX1.Columns("COD_CENCOSTO").Index)) & "','" & GridEX1.Value(GridEX1.Columns("soles").Index) & "','" & GridEX1.Value(GridEX1.Columns("dolares").Index) & "'"
      ExecuteCommandSQL cCONNECT, sSql
      buscar
    End If
  End If
Case "SALIR"
    Unload Me
End Select
End Sub
