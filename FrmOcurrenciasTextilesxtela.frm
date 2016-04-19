VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmOcurrenciasTextilesxtela 
   Caption         =   "Ocurrencias Textiles por Tela"
   ClientHeight    =   6945
   ClientLeft      =   1860
   ClientTop       =   2625
   ClientWidth     =   11760
   Icon            =   "FrmOcurrenciasTextilesxtela.frx":0000
   LockControls    =   -1  'True
   ScaleHeight     =   6945
   ScaleWidth      =   11760
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   11655
      Begin VB.TextBox txtCodComb 
         Height          =   285
         Left            =   6840
         TabIndex        =   2
         Top             =   240
         Width           =   540
      End
      Begin VB.TextBox txtNomCom 
         Height          =   285
         Left            =   7410
         TabIndex        =   3
         Top             =   240
         Width           =   2550
      End
      Begin VB.TextBox txtCodTela 
         Height          =   285
         Left            =   720
         TabIndex        =   0
         Top             =   270
         Width           =   900
      End
      Begin VB.TextBox txtNomtela 
         Height          =   285
         Left            =   1770
         TabIndex        =   1
         Top             =   270
         Width           =   3390
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   10200
         TabIndex        =   4
         Top             =   130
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Combinacion"
         Height          =   195
         Index           =   0
         Left            =   5760
         TabIndex        =   9
         Top             =   285
         Width           =   915
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tela"
         Height          =   195
         Index           =   2
         Left            =   240
         TabIndex        =   6
         Top             =   315
         Width           =   315
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5400
      Left            =   0
      TabIndex        =   7
      Top             =   840
      Width           =   11610
      _ExtentX        =   20479
      _ExtentY        =   9525
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmOcurrenciasTextilesxtela.frx":000C
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmOcurrenciasTextilesxtela.frx":035E
      Column(2)       =   "FrmOcurrenciasTextilesxtela.frx":0426
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmOcurrenciasTextilesxtela.frx":04CA
      FormatStyle(2)  =   "FrmOcurrenciasTextilesxtela.frx":0602
      FormatStyle(3)  =   "FrmOcurrenciasTextilesxtela.frx":06B2
      FormatStyle(4)  =   "FrmOcurrenciasTextilesxtela.frx":0766
      FormatStyle(5)  =   "FrmOcurrenciasTextilesxtela.frx":083E
      FormatStyle(6)  =   "FrmOcurrenciasTextilesxtela.frx":08F6
      FormatStyle(7)  =   "FrmOcurrenciasTextilesxtela.frx":09D6
      FormatStyle(8)  =   "FrmOcurrenciasTextilesxtela.frx":0E8E
      ImageCount      =   1
      ImagePicture(1) =   "FrmOcurrenciasTextilesxtela.frx":12DA
      PrinterProperties=   "FrmOcurrenciasTextilesxtela.frx":162C
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3360
      TabIndex        =   8
      Top             =   6360
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   900
      Custom          =   $"FrmOcurrenciasTextilesxtela.frx":1804
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6240
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmOcurrenciasTextilesxtela"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo, Descripcion As String
 
Private Sub CONFIGURA_GRID()
On Error GoTo hand

GridEX1.Columns("OT").Width = 1500
GridEX1.Columns("OT").Caption = "OT"
GridEX1.Columns("Tipo").Width = 1050
GridEX1.Columns("Tipo").Caption = "Tipo"
GridEX1.Columns("Caracteristica").Width = 1800
GridEX1.Columns("Caracteristica").Caption = "Caracteristica"
GridEX1.Columns("Num_Secuencia").Width = 1365
GridEX1.Columns("Num_Secuencia").Caption = "Num_Secuencia"
GridEX1.Columns("Cod_Maquina_Tejeduria").Width = 1845
GridEX1.Columns("Cod_Maquina_Tejeduria").Caption = "Cod_Maquina_Tejeduria"
GridEX1.Columns("Proveedor").Width = 1770
GridEX1.Columns("Proveedor").Caption = "Proveedor"
GridEX1.Columns("Cod_Tela").Width = 1500
GridEX1.Columns("Cod_Tela").Caption = "Cod_Tela"
GridEX1.Columns("Nombre_Tela").Width = 1500
GridEX1.Columns("Nombre_Tela").Caption = "Nombre_Tela"
GridEX1.Columns("Color").Width = 1500
GridEX1.Columns("Color").Caption = "Color"
GridEX1.Columns("Familia_Tejeduria").Width = 1500
GridEX1.Columns("Familia_Tejeduria").Caption = "Familia_Tejeduria"
GridEX1.Columns("Hilos").Width = 1500
GridEX1.Columns("Hilos").Caption = "Hilos"
GridEX1.Columns("Nom_Cliente").Width = 1500
GridEX1.Columns("Nom_Cliente").Caption = "Nom_Cliente"
GridEX1.Columns("Stock_Kilos").Width = 1035
GridEX1.Columns("Stock_Kilos").Caption = "Stock_Kilos"
GridEX1.Columns("Stock_Unidades").Width = 1305
GridEX1.Columns("Stock_Unidades").Caption = "Stock_Unidades"
GridEX1.Columns("Stock_Valorizado_Dolares").Width = 1950
GridEX1.Columns("Stock_Valorizado_Dolares").Caption = "Stock_Valorizado_Dolares"
GridEX1.Columns("Stock_Valorizado_Soles").Width = 1785
GridEX1.Columns("Stock_Valorizado_Soles").Caption = "Stock_Valorizado_Soles"
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"

End Sub

 
Private Sub Form_Load()
  Me.FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub
 
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo hand
 
Dim SsQL As String

Select Case ActionName
Case "INCORPORAR"
  CARGAMOD ("I")
Case "MODIFICAR"
  If GridEX1.RowCount = 0 Then Exit Sub
  CARGAMOD ("U")
Case "ELIMINAR"
  If GridEX1.RowCount > 0 Then
    If MsgBox("Esta seguro de Elimnar esta Ocurrencia ", vbYesNo, "ADVERTENCIA") = vbYes Then
      SsQL = "cc_man_ocurrencias_telas '" & "D" & "','" & txtCodTela & "','" & txtCodComb & "','" & GridEX1.Value(GridEX1.Columns("Fecha").Index) & "'"
      ExecuteCommandSQL cCONNECT, SsQL
      BUSCAR
    End If
  End If
Case "SALIR"
  Unload Me
End Select
 
Exit Sub
Resume
hand:
    ErrorHandler err, ActionName
End Sub
 
Sub CARGAMOD(Stipo As String)
    
  If DevuelveCampo("select cod_tela from tx_tela where cod_tela = '" & txtCodTela & "'", cCONNECT) = "" Then
    MsgBox "Ingrese una Tela", vbInformation, "ERROR"
    txtCodTela.SetFocus
    Exit Sub
  End If
  
  If DevuelveCampo("select cod_comb from tx_telacomb where cod_tela = '" & txtCodTela & "' and cod_comb = '" & txtCodComb & "'", cCONNECT) = "" Then
    txtCodComb = ""
    txtNomCom = ""
  End If
  
  Load frmModOcurrPro
  frmModOcurrPro.Caption = "Agrega una Ocurrencia"
  frmModOcurrPro.Stipo = Stipo
  frmModOcurrPro.txtCodTela = txtCodTela
  frmModOcurrPro.txtNomtela = txtNomtela
  frmModOcurrPro.txtCodComb = txtCodComb
  frmModOcurrPro.txtNomCom = txtNomCom
  If Stipo = "U" Then
    frmModOcurrPro.Caption = "Modifica una Ocurrencia"
    frmModOcurrPro.dtpFecha = GridEX1.Value(GridEX1.Columns("Fecha").Index)
    frmModOcurrPro.dtpFecha.Enabled = False
    frmModOcurrPro.txtProblemaGenerado = GridEX1.Value(GridEX1.Columns("Problema_Generado").Index)
    frmModOcurrPro.txtCausaFunda = GridEX1.Value(GridEX1.Columns("Causa").Index)
    frmModOcurrPro.txtAccionCorrectiva = GridEX1.Value(GridEX1.Columns("Accion_Correctiva").Index)
  End If
  frmModOcurrPro.Show 1
  BUSCAR
End Sub

Sub BUSCAR()
 
Dim strSQL As String
On Error GoTo hand
 
  VB.Screen.MousePointer = vbHourglass
  strSQL = "CC_MUESTRA_OCURRENCIAS_TELAS '" & txtCodTela & "','" & txtCodComb & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'  CONFIGURA_GRID
  VB.Screen.MousePointer = 0
Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub
 
Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
BUSCAR
End Sub


Private Sub GridEX1_DblClick()
If GridEX1.RowCount > 0 Then
  Load frmModOcurrPro
  frmModOcurrPro.Caption = "Visualiza una Ocurrencia"
  frmModOcurrPro.txtCodTela = txtCodTela
  frmModOcurrPro.txtNomtela = txtNomtela
  frmModOcurrPro.txtCodComb = txtCodComb
  frmModOcurrPro.txtNomCom = txtNomCom
  frmModOcurrPro.Caption = "Modifica una Ocurrencia"
  frmModOcurrPro.dtpFecha = GridEX1.Value(GridEX1.Columns("Fecha").Index)
  frmModOcurrPro.dtpFecha.Enabled = False
  frmModOcurrPro.txtProblemaGenerado = GridEX1.Value(GridEX1.Columns("Problema_Generado").Index)
  frmModOcurrPro.txtProblemaGenerado.Enabled = False
  frmModOcurrPro.txtCausaFunda = GridEX1.Value(GridEX1.Columns("Causa").Index)
  frmModOcurrPro.txtCausaFunda.Enabled = False
  frmModOcurrPro.txtAccionCorrectiva = GridEX1.Value(GridEX1.Columns("Accion_Correctiva").Index)
  frmModOcurrPro.txtAccionCorrectiva.Enabled = False
  frmModOcurrPro.FunctButt1.Visible = False
  frmModOcurrPro.FunctButt2.Visible = True
  frmModOcurrPro.Show 1
End If
End Sub

Private Sub txtCodComb_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then BUSCACOMBINACION 1
End Sub


Private Sub txtCodTela_KeyPress(KeyAscii As Integer)
Dim lvSql As String
  If KeyAscii = 13 Then
    txtCodTela = CompletaCodigo(Trim(txtCodTela.Text), 8, 2)
    lvSql = "select des_tela from tx_tela where cod_tela = '" & txtCodTela & "'"
    txtNomtela = DevuelveCampo(lvSql, cCONNECT)
    txtCodComb = ""
    txtNomCom = ""
    If txtNomtela <> "" Then SendKeys "{TAB}"
  End If
End Sub

Public Function CompletaCodigo(CodOrigen As String, longcodfinal As Integer, PosfinalCod As Integer) As String
' CodOrigen     = Es el codigo que sera pasado por parametro
' LongCodFinal  = Es el tamaño del Codigo a devolver
' PosFinalCod   = Es la posicion de la 1era parte del codigo
    Dim Contador As Integer
    CompletaCodigo = Mid(CodOrigen, 1, PosfinalCod)
    For Contador = 1 To longcodfinal - Len(CodOrigen)
        CompletaCodigo = CompletaCodigo & "0"
    Next
    CompletaCodigo = CompletaCodigo & Right(CodOrigen, Len(CodOrigen) - PosfinalCod)
End Function

Private Sub BUSCACOMBINACION(Opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset, strSQL As String
    strSQL = "select Cod_Comb,Des_Comb as Descripcion,Rapport_Number,Rapport_Comb from tx_telacomb where cod_tela='" & txtCodTela & "'"
    txtCodComb = Trim(txtCodComb)
    txtNomCom = Trim(txtNomCom)
    Select Case Opcion
    Case 1: strSQL = strSQL & " and cod_comb like '%" & txtCodComb & "%'"
    Case 2: strSQL = strSQL & " and Des_Comb like '%" & txtNomCom & "%'"
    End Select
    txtCodComb = ""
    txtNomCom = ""
    With frmBusqGeneral
        Set .oParent = Me
        .SQuery = strSQL
        .CARGAR_DATOS
        
        .DGridLista.Columns("Cod_Comb").Width = 945
        .DGridLista.Columns("Descripcion").Width = 2295
        
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            txtCodComb = Trim(rstAux!Cod_Comb)
            txtNomCom = Trim(rstAux!Descripcion)
            FunctButt2.SetFocus
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Resume
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Descuento (" & Opcion & ")"
End Sub

Private Sub txtNomCom_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then BUSCACOMBINACION 1
End Sub

Private Sub txtNomtela_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub
