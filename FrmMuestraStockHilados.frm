VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmMuestraStockHilados 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Stock Hilados Hilanderia"
   ClientHeight    =   10260
   ClientLeft      =   285
   ClientTop       =   675
   ClientWidth     =   15780
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   10260
   ScaleWidth      =   15780
   Begin VB.Frame frLeyenda 
      Height          =   945
      Left            =   13980
      TabIndex        =   13
      Top             =   9270
      Width           =   1755
      Begin VB.Label Label5 
         Caption         =   "Reservado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   15
         Top             =   600
         Width           =   1065
      End
      Begin VB.Label Label4 
         Caption         =   "Disponible"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   14
         Top             =   240
         Width           =   1005
      End
      Begin VB.Shape shpReservado 
         BackColor       =   &H00BBFFBB&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H80000012&
         Height          =   315
         Left            =   120
         Top             =   540
         Width           =   315
      End
      Begin VB.Shape shpDisponible 
         BackColor       =   &H00B8FBFE&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H80000012&
         Height          =   315
         Left            =   120
         Top             =   180
         Width           =   315
      End
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   15735
      Begin VB.Frame frFechas 
         BorderStyle     =   0  'None
         Height          =   650
         Left            =   6120
         TabIndex        =   10
         Top             =   200
         Visible         =   0   'False
         Width           =   2295
         Begin MSComCtl2.DTPicker dtpDesde 
            Height          =   285
            Left            =   750
            TabIndex        =   5
            Top             =   0
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   503
            _Version        =   393216
            Format          =   90505217
            CurrentDate     =   38831
         End
         Begin MSComCtl2.DTPicker dtpHasta 
            Height          =   285
            Left            =   750
            TabIndex        =   6
            Top             =   360
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   503
            _Version        =   393216
            Format          =   90505217
            CurrentDate     =   38831
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Hasta :"
            Height          =   195
            Left            =   0
            TabIndex        =   12
            Top             =   405
            Width           =   510
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Desde :"
            DataField       =   " "
            Height          =   195
            Left            =   0
            TabIndex        =   11
            Top             =   45
            Width           =   555
         End
      End
      Begin VB.OptionButton optSinStock 
         Caption         =   "Todos Lotes"
         Height          =   195
         Left            =   3960
         TabIndex        =   4
         Top             =   600
         Width           =   1215
      End
      Begin VB.OptionButton optConStock 
         Caption         =   "Solo Lotes Con Stock"
         Height          =   195
         Left            =   3960
         TabIndex        =   3
         Top             =   240
         Value           =   -1  'True
         Width           =   1935
      End
      Begin VB.TextBox TxtCodFib 
         Height          =   285
         Left            =   600
         MaxLength       =   1
         TabIndex        =   1
         Top             =   360
         Width           =   360
      End
      Begin VB.TextBox txtDesFib 
         Height          =   285
         Left            =   990
         MaxLength       =   50
         TabIndex        =   2
         Top             =   360
         Width           =   2760
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   8370
         TabIndex        =   0
         Top             =   285
         Width           =   7200
         _ExtentX        =   12700
         _ExtentY        =   900
         Custom          =   $"FrmMuestraStockHilados.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fibra :"
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   405
         Width           =   435
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   8160
      Left            =   0
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   1080
      Width           =   15735
      _ExtentX        =   27755
      _ExtentY        =   14393
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmMuestraStockHilados.frx":01E6
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmMuestraStockHilados.frx":0538
      Column(2)       =   "FrmMuestraStockHilados.frx":0600
      FormatStylesCount=   10
      FormatStyle(1)  =   "FrmMuestraStockHilados.frx":06A4
      FormatStyle(2)  =   "FrmMuestraStockHilados.frx":07DC
      FormatStyle(3)  =   "FrmMuestraStockHilados.frx":088C
      FormatStyle(4)  =   "FrmMuestraStockHilados.frx":0940
      FormatStyle(5)  =   "FrmMuestraStockHilados.frx":0A18
      FormatStyle(6)  =   "FrmMuestraStockHilados.frx":0AD0
      FormatStyle(7)  =   "FrmMuestraStockHilados.frx":0BB0
      FormatStyle(8)  =   "FrmMuestraStockHilados.frx":1068
      FormatStyle(9)  =   "FrmMuestraStockHilados.frx":14B4
      FormatStyle(10) =   "FrmMuestraStockHilados.frx":1548
      ImageCount      =   1
      ImagePicture(1) =   "FrmMuestraStockHilados.frx":15DC
      PrinterProperties=   "FrmMuestraStockHilados.frx":192E
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   3480
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmMuestraStockHilados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String, Descripcion As String
Dim sCod_Almacen, sDes_Almacen As String
Dim vBookmark As Variant

 
Private Sub configura_grid()
On Error GoTo hand

GridEX1.Columns("conchilc").Width = 1095
GridEX1.Columns("conchilc").Caption = "Cod Antiguo"
GridEX1.Columns("conccorc").Width = 1050
GridEX1.Columns("conccorc").Caption = "Cod Lote"
GridEX1.Columns("contconc").Width = 4200
GridEX1.Columns("conctejc").Width = 1065
GridEX1.Columns("conctejc").Caption = "Cod Hilado"
GridEX1.Columns("contconc").Caption = "Desripcion"
GridEX1.Columns("Kilos").Width = 1125
GridEX1.Columns("Kilos").Caption = "Kilos"
GridEX1.Columns("CAJAS").Width = 810
GridEX1.Columns("CAJAS").Caption = "Cajas"
GridEX1.Columns("BOLSAS").Width = 930
GridEX1.Columns("BOLSAS").Caption = "Bolsas"
GridEX1.Columns("OTROS").Width = 825
GridEX1.Columns("OTROS").Caption = "Otros"
GridEX1.Columns("Conos").Width = 750
GridEX1.Columns("Conos").Caption = "Conos"
GridEX1.Columns("Pre_Hilo").Visible = False

Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"

End Sub



Private Sub Form_Load()
  FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
  dtpDesde = Date
  dtpHasta = Date
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub
 
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 
Dim strSQL As String
On Error GoTo hand
 
Select Case ActionName
Case "BUSCAR"
  Buscar
Case "VERDETALLE"
  If GridEX1.RowCount = 0 Then Exit Sub
  VerDetalle
Case "IMPRIMIR"
  Reporte
Case "RESERVAR"
  If GridEX1.RowCount = 0 Or _
        CInt(GridEX1.Value(GridEX1.Columns("Flg_Stock_Reservado").Index)) = 2 Then Exit Sub
  vBookmark = GridEX1.Row
  RESERVAR
  
  If Frm_Reservar.strresev = "1" Then
     Buscar
  End If
  
  GridEX1.Row = vBookmark
Case "DISPONIBLE"
  If GridEX1.RowCount = 0 Or _
        CInt(GridEX1.Value(GridEX1.Columns("Flg_Stock_Reservado").Index)) = 1 Then Exit Sub
  vBookmark = GridEX1.Row
  DISPONIBLE
  
  If Frm_Reservar.strresev = "2" Then
     Buscar
  End If
  
  GridEX1.Row = vBookmark
Case "SALIR"
Unload Me
End Select
 
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub
Sub VerDetalle()

Dim strSQL As String, strFec_Ini As String, strFec_Fin As String

  If optSinStock Then
    strFec_Ini = "'" & dtpDesde & "'"
    strFec_Fin = "'" & dtpHasta & "'"
  Else
    strFec_Ini = "NULL"
    strFec_Fin = "NULL"
  End If
 
  With frmMuestraGeneral
    .strSQL = "Hilado_2004..Hi_Muestra_Detalle_Mov_Hilado_Detalle '" & GridEX1.Value(GridEX1.Columns("conccorc").Index) & "'," & strFec_Ini & "," & strFec_Fin
    .Buscar
    .GridEX1.Columns("Tipo_Ope").Width = 4275
    .GridEX1.Columns("Tipo_Ope").Caption = "Movimiento"
    .GridEX1.Columns("Fecha").Width = 1200
    .GridEX1.Columns("Nro_Doc").Width = 1800
    .GridEX1.Columns("Kilos_Ing").Width = 1185
    .GridEX1.Columns("Kilos_Ing").Caption = "Kilos Ingreso"
    .GridEX1.Columns("Kilos_Sal").Width = 1185
    .GridEX1.Columns("Kilos_Sal").Caption = "Kilos Salida"
    .GridEX1.Columns("Tipo").Visible = False
    .Caption = "Detalle Movimiento " & GridEX1.Value(GridEX1.Columns("conctejc").Index) & " - " & GridEX1.Value(GridEX1.Columns("conccorc").Index) & "  " & GridEX1.Value(GridEX1.Columns("contconc").Index)
    .Show 1
  End With
  
End Sub
 
Sub Buscar()
 
Dim strSQL As String, strFec_Ini As String, strFec_Fin As String
On Error GoTo hand

  If optSinStock Then
    strFec_Ini = "'" & dtpDesde & "'"
    strFec_Fin = "'" & dtpHasta & "'"
  Else
    strFec_Ini = "NULL"
    strFec_Fin = "NULL"
  End If
 
  VB.Screen.MousePointer = vbHourglass
  strSQL = "HILADO_2004..stockdiarioshilados 'X','" & vusu & "','" & TxtCodFib & "'," & strFec_Ini & "," & strFec_Fin
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  configura_grid
  VB.Screen.MousePointer = 0
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub
 
Sub Reporte()
On Error GoTo ErrorImpresion

    With Frm_ImpDiscosto
        If optSinStock Then
          .strFechaIni = "'" & dtpDesde & "'"
          .strFechaFin = "'" & dtpHasta & "'"
        Else
          .strFechaIni = "NULL"
          .strFechaFin = "NULL"
        End If
        
        .strCodFib = TxtCodFib
        .Show 1
    End With
  
    Exit Sub
ErrorImpresion:
    MsgBox "Hubo error en la impresion del Reporte de Stock de Hilados " & err.Description, vbCritical, "Impresion"
End Sub

Sub RESERVAR()

Dim strSQL As String

  With Frm_Reservar
    .opcResev = 1
  
    Select Case CInt(GridEX1.Value(GridEX1.Columns("Flg_Stock_Reservado").Index))
        Case 0
            .strresev = 0
            .optReservado.Value = False
            .optNoReservado = True
        Case 1
            .strresev = .opcResev
            .optReservado.Value = True
            .optNoReservado = False
        Case 2
            .strresev = 0
            .optReservado.Value = False
            .optNoReservado = True
    End Select
    .strsalcartc = GridEX1.Value(GridEX1.Columns("conccorc").Index)
    .Caption = "Reservar " & GridEX1.Value(GridEX1.Columns("conccorc").Index)
    .Show 1
  End With

End Sub

Sub DISPONIBLE()

Dim strSQL As String

  With Frm_Reservar
    .opcResev = 2

    Select Case CInt(GridEX1.Value(GridEX1.Columns("Flg_Stock_Reservado").Index))
        Case 0
            .strresev = 0
            .optReservado.Value = False
            .optNoReservado = True
        Case 1
            .strresev = 0
            .optReservado.Value = False
            .optNoReservado = True
        Case 2
            .strresev = .opcResev
            .optReservado.Value = True
            .optNoReservado = False
    End Select
    .strsalcartc = GridEX1.Value(GridEX1.Columns("conccorc").Index)
    .Caption = "Disponible " & GridEX1.Value(GridEX1.Columns("conccorc").Index)
    .Show 1
  End With

End Sub

Private Sub GridEX1_DblClick()
  FunctButt1_ActionClick 1, 0, "VERDETALLE"
End Sub

Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
    If RowBuffer.Value(GridEX1.Columns("Flg_Stock_Reservado").Index) = "1" Then
        RowBuffer.RowStyle = "RESERVADO"
    ElseIf RowBuffer.Value(GridEX1.Columns("Flg_Stock_Reservado").Index) = "2" Then
        RowBuffer.RowStyle = "DISPONIBLE"
    End If
End Sub

Private Sub optConStock_Click()
  frFechas.Visible = False
End Sub

Private Sub optSinStock_Click()
  frFechas.Visible = True
End Sub

Private Sub TxtCodFib_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyReturn Then BUSCAFIBRA 1
End Sub

Private Sub txtDesFib_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyReturn Then BUSCAFIBRA 2
End Sub

Private Sub BUSCAFIBRA(Opcion As Integer)
Dim strSQL As String

On Error GoTo fin
Dim rstAux As ADODB.Recordset
    strSQL = "SELECT Cod_Fibra, Descripcion FROM Hi_Fibras "
    TxtCodFib = Trim(TxtCodFib)
    txtDesFib = Trim(txtDesFib)
    Select Case Opcion
    Case 1: strSQL = strSQL & "where Cod_Fibra like '%" & TxtCodFib & "%'"
    Case 2: strSQL = strSQL & "where Descripcion like '%" & txtDesFib & "%'"
    End Select
    TxtCodFib = ""
    txtDesFib = ""
    With frmBusqGeneral
        Set .oParent = Me
        .SQuery = strSQL
        .CARGAR_DATOS
        
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCodFib = Trim(rstAux!Cod_Fibra)
            txtDesFib = Trim(rstAux!Descripcion)
            SendKeys "{TAB}"
            SendKeys "{TAB}"
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Descuento (" & Opcion & ")"
End Sub

