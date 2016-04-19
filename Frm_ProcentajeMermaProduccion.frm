VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_PorcentajeMermaProduccion 
   Caption         =   "Mantenimiento de Mermas por Proceso"
   ClientHeight    =   5685
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7695
   LinkTopic       =   "Form1"
   ScaleHeight     =   5685
   ScaleWidth      =   7695
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   3015
      Left            =   120
      TabIndex        =   6
      Top             =   1800
      Width           =   7455
      Begin GridEX20.GridEX GridEX1 
         Height          =   2655
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   7215
         _ExtentX        =   12726
         _ExtentY        =   4683
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         ScrollToolTipColumn=   ""
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_ProcentajeMermaProduccion.frx":0000
         Column(2)       =   "Frm_ProcentajeMermaProduccion.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_ProcentajeMermaProduccion.frx":016C
         FormatStyle(2)  =   "Frm_ProcentajeMermaProduccion.frx":02A4
         FormatStyle(3)  =   "Frm_ProcentajeMermaProduccion.frx":0354
         FormatStyle(4)  =   "Frm_ProcentajeMermaProduccion.frx":0408
         FormatStyle(5)  =   "Frm_ProcentajeMermaProduccion.frx":04E0
         FormatStyle(6)  =   "Frm_ProcentajeMermaProduccion.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_ProcentajeMermaProduccion.frx":0678
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   7335
      Begin VB.CommandButton Command1 
         Caption         =   "Buscar"
         Height          =   375
         Left            =   5760
         TabIndex        =   2
         Top             =   720
         Width           =   1335
      End
      Begin VB.TextBox txtAnhioSem 
         Height          =   300
         Left            =   1920
         MaxLength       =   4
         TabIndex        =   0
         Top             =   720
         Width           =   816
      End
      Begin VB.TextBox txtmes 
         Height          =   300
         Left            =   3480
         MaxLength       =   2
         TabIndex        =   1
         Top             =   720
         Width           =   855
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   1320
         TabIndex        =   5
         Top             =   795
         Width           =   330
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Mes :"
         Height          =   195
         Left            =   3000
         TabIndex        =   4
         Top             =   795
         Width           =   390
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   720
      TabIndex        =   8
      Top             =   4920
      Width           =   6480
      _ExtentX        =   11430
      _ExtentY        =   900
      Custom          =   $"Frm_ProcentajeMermaProduccion.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   7080
      Top             =   5160
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_PorcentajeMermaProduccion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String, Descripcion As String
Public op As String
Public i As Integer


Sub CARGA_GRID()
If txtAnhioSem.Text = "" And txtmes.Text = "" Then
    op = "V"
Else
    op = "V2"
End If

On Error GoTo ErrCargaGrid
    strSQL = "HI_UP_MAN_PORCENTAJE_MERMA_PRODUCCION_PROCESO '" & op & "','" & txtAnhioSem.Text & "','" & txtmes.Text & "','',0,0,''"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    GridEX1.AllowEdit = False
    GridEX1.Columns("cod_proceso_hilado").Visible = False
Exit Sub
ErrCargaGrid:
ErrorHandler err, "Carga_Grid"
End Sub

Private Sub Command1_Click()
If txtAnhioSem.Text = "" And txtmes.Text = "" Then
    op = "V"
Else
    op = "V2"
End If


On Error GoTo ErrCargaGrid
    strSQL = "HI_UP_MAN_PORCENTAJE_MERMA_PRODUCCION_PROCESO '" & op & "','" & txtAnhioSem.Text & "','" & txtmes.Text & "','',0,0,''"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    GridEX1.AllowEdit = False
    GridEX1.Columns("cod_proceso_hilado").Visible = False
Exit Sub
ErrCargaGrid:
ErrorHandler err, "Carga_Grid"

End Sub

Private Sub Form_Load()
CARGA_GRID
End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
        
    With FrmAdicionarPorcenjateMermaProduccion
         .Opcion = "adicionar"
         .txtAnio.Enabled = True
         .txtmes.Enabled = True
         .txtCodHilado.Enabled = True
         .txtDesHilado.Enabled = True
    If txtAnhioSem.Text <> "" And txtmes.Text <> "" Then
         .Anio = txtAnhioSem.Text
         .Mes = txtmes.Text
    Else
         .Anio = ""
         .Mes = ""
    End If
        .cargarMes
    End With
    FrmAdicionarPorcenjateMermaProduccion.Show 1
    CARGA_GRID
    GridEX1.RowSelected(i) = True

Case "MODIFICAR"
    With FrmAdicionarPorcenjateMermaProduccion
         .Opcion = "modificar"
         .txtCodHilado = GridEX1.Value(GridEX1.Columns("cod_proceso_hilado").Index)
         .txtAnio.Text = GridEX1.Value(GridEX1.Columns("ano").Index)
         .txtmes.Text = GridEX1.Value(GridEX1.Columns("mes").Index)
         .txtDesHilado = DevuelveCampo("SELECT descripcion FROM hi_proceso_hilado WHERE Cod_Proceso_Hilado ='" & GridEX1.Value(GridEX1.Columns("cod_proceso_hilado").Index) & "'", cCONNECT)
         .txtPorInterno.Text = GridEX1.Value(GridEX1.Columns("porc_merma_interno").Index)
         .txtPorServicio.Text = GridEX1.Value(GridEX1.Columns("porc_merma_servicio").Index)
         .txtAnio.Enabled = False
         .txtmes.Enabled = False
         .txtCodHilado.Enabled = False
         .txtDesHilado.Enabled = False
    End With
    FrmAdicionarPorcenjateMermaProduccion.Show 1
    CARGA_GRID
    GridEX1.RowSelected(i) = True
Case "ELIMINAR"
Dim valor As String
valor = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
If valor = vbYes Then
   eliminar
   CARGA_GRID
  GridEX1.RowSelected(1) = True
End If

Case "MERMAS"
If Trim(txtAnhioSem.Text) = "" Or Trim(txtmes.Text) = "" Then Call MsgBox("Ingrese Año y Mes por Favor", vbCritical, "Mensaje"): Exit Sub
    With FrmMermasMesProv
        .Anio = Trim(txtAnhioSem.Text)
        .Mes = Trim(txtmes.Text)
        .CARGAR
        .Show 1
    End With
Case "SALIR"
    Unload Me
End Select
End Sub



Private Sub GridEX1_Click()
    i = GridEX1.Row
End Sub

Private Sub txtAnhioSem_GotFocus()
    SelectionText Me.txtAnhioSem
End Sub


Sub eliminar()
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim proc As String
    Screen.MousePointer = vbHourglass
    
     
    strSQL = "EXEC HI_UP_MAN_PORCENTAJE_MERMA_PRODUCCION_PROCESO 'D','" & GridEX1.Value(GridEX1.Columns("ano").Index) & "','" & GridEX1.Value(GridEX1.Columns("mes").Index) & "','" & GridEX1.Value(GridEX1.Columns("cod_proceso_hilado").Index) & "',0,0,''"
    ExecuteSQL cCONNECT, strSQL

    
    Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
  Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler err, "Salvar_Datos"
End Sub


Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
  SoloNumeros txtAnhioSem, KeyAscii
  txtmes.SetFocus
  End If
End Sub





Private Sub txtMes_GotFocus()
    SelectionText Me.txtmes
End Sub
Private Sub txtMes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
  Command1.SetFocus
  End If
End Sub


