VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Begin VB.Form frmManConceptos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mantenimiento de Conceptos"
   ClientHeight    =   5565
   ClientLeft      =   3075
   ClientTop       =   1800
   ClientWidth     =   4785
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   5565
   ScaleWidth      =   4785
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   3405
      Left            =   45
      TabIndex        =   7
      Top             =   45
      Width           =   4710
      Begin GridEX20.GridEX GridReg 
         Height          =   3165
         Left            =   60
         TabIndex        =   8
         Top             =   165
         Width           =   4575
         _ExtentX        =   8070
         _ExtentY        =   5583
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         TabKeyBehavior  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmManConceptos.frx":0000
         Column(2)       =   "frmManConceptos.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmManConceptos.frx":016C
         FormatStyle(2)  =   "frmManConceptos.frx":02A4
         FormatStyle(3)  =   "frmManConceptos.frx":0354
         FormatStyle(4)  =   "frmManConceptos.frx":0408
         FormatStyle(5)  =   "frmManConceptos.frx":04E0
         FormatStyle(6)  =   "frmManConceptos.frx":0598
         ImageCount      =   0
         PrinterProperties=   "frmManConceptos.frx":0678
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Detalle"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   1365
      Left            =   45
      TabIndex        =   1
      Top             =   3450
      Width           =   4695
      Begin VB.CheckBox ChkCostoDirecto 
         Caption         =   "Costo Indirecto"
         Height          =   255
         Left            =   1200
         TabIndex        =   3
         Top             =   960
         Width           =   1935
      End
      Begin VB.TextBox TxtCodigo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1200
         MaxLength       =   10
         TabIndex        =   4
         Top             =   195
         Width           =   1320
      End
      Begin VB.TextBox TxtDescripcion 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1200
         TabIndex        =   2
         Top             =   510
         Width           =   3300
      End
      Begin VB.Label Label1 
         Caption         =   "Codigo :"
         Height          =   225
         Left            =   150
         TabIndex        =   6
         Top             =   270
         Width           =   720
      End
      Begin VB.Label Label2 
         Caption         =   "Descripcion :"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   585
         Width           =   915
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   570
      TabIndex        =   0
      Top             =   4905
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmManConceptos.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmManConceptos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Dim strSQL As String
Dim sTipo As String

Private Sub Form_Unload(Cancel As Integer)
 If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub

Private Sub GridReg_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    TxtCodigo = GridReg.Value(GridReg.Columns("Cod_Concepto").Index)
    TxtDescripcion = GridReg.Value(GridReg.Columns("Descripcion").Index)
    If Trim(GridReg.Value(GridReg.Columns("Flg_Costo_Indirecto").Index)) = "S" Then
        ChkCostoDirecto.Value = Checked
    Else
        ChkCostoDirecto.Value = Unchecked
    End If
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            LIMPIA
            HABILITA_CAMPOS True
            TxtCodigo.Enabled = True
            TxtCodigo.SetFocus
        Case "MODIFICAR"
            If GridReg.Value(GridReg.Columns("Flg_No_Modificable").Index) = "N" Then GoTo drpNoModificable
            If GridReg.RowCount = 0 Then Exit Sub
            sTipo = "U"
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            HABILITA_CAMPOS True
            TxtDescripcion.SetFocus
        Case "ELIMINAR"
            If GridReg.Value(GridReg.Columns("Flg_No_Modificable").Index) = "N" Then GoTo drpNoModificable
            Dim vMessage As Variant
            If GridReg.RowCount = 0 Then Exit Sub
            vMessage = MsgBox("Esta seguro que desea Eliminar este concepto", vbYesNo, "Eliminar")
            If vMessage = vbYes Then
                sTipo = "D"
                SALVAR_DATOS
            End If
            CARGA_GRID
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
        Case "GRABAR"
            If VALIDA_DATOS Then
                Dim vCod_MaqFind
                vCod_MaqFind = TxtCodigo
                HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                HABILITA_CAMPOS False
                SALVAR_DATOS
                CARGA_GRID
                TxtCodigo.Enabled = False
                sTipo = ""
                Call GridReg.Find(GridReg.Columns("Cod_Concepto").Index, jgexEqual, vCod_MaqFind)
            End If
        Case "DESHACER"
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            HABILITA_CAMPOS False
            CARGA_GRID
            TxtCodigo.Enabled = False
        Case "SALIR"
            Unload Me
    End Select
Exit Sub
drpNoModificable:
  MsgBox "Este es un concepto Reservado" & vbCr & "Asi que no se puede modificar", vbInformation, "INFORMACION"
End Sub

Sub CARGA_GRID()
On Error GoTo ErrCargaGrid
    strSQL = "EXEC co_Registro_Costos_Conceptos 'C'"
    Set GridReg.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    CONFIGURARGRID
Exit Sub
ErrCargaGrid:
ErrorHandler err, "Carga_Grid"
End Sub

Sub CONFIGURARGRID()
    GridReg.Columns("Cod_Concepto").Caption = "Codigo"
    GridReg.Columns("Cod_Concepto").Width = 700
    GridReg.Columns("Descripcion").Width = 30000
    GridReg.Columns("flg_Costo_Indirecto").Width = 900
    GridReg.Columns("Flg_No_Modificable").Visible = False
    
    GridReg.Columns("flg_Costo_Indirecto").Caption = "Costo Indirecto"
End Sub

Sub LIMPIA()
    TxtCodigo.Text = ""
    TxtDescripcion.Text = ""
    ChkCostoDirecto.Value = Unchecked
End Sub

Sub HABILITA_CAMPOS(vBoolean As Boolean)
    TxtDescripcion.Enabled = vBoolean
    ChkCostoDirecto.Enabled = vBoolean
End Sub

Sub SALVAR_DATOS()
On Error GoTo ErrSalvarDatos
    
    strSQL = "EXEC co_Registro_Costos_Conceptos '" & sTipo & "','" & _
              TxtCodigo.Text & "','" & _
              TxtDescripcion.Text & "','" & IIf(ChkCostoDirecto, "S", "N") & "'"
    
    ExecuteCommandSQL cCONNECT, strSQL
    
Exit Sub
ErrSalvarDatos:
    ErrorHandler err, "SALVAR_DATOS"
End Sub

Private Sub Form_Load()
Dim sSeguridad As String
    
    'sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    'FunctButt1.FunctionsUser = sSeguridad
    
    CARGA_GRID
    HabilitaMant MantFunc1, "ADICIONAR/MODIFICAR/SALIR"
End Sub

Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}", True
End Sub

Private Sub TxtDescripcion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}", True
End Sub

Function VALIDA_DATOS() As Boolean
VALIDA_DATOS = True

If Trim(TxtCodigo.Text) = "" Then
    MsgBox "EL CODIGO NO PUEDE SER VACIO", vbCritical, Me.Caption
    VALIDA_DATOS = False
    TxtCodigo.SetFocus
    Exit Function
End If

If gfVerificar_ExisteRegistroTabla("Costos_Conceptos", "Cod_Concepto ='" & TxtCodigo & "'", cCONNECT) = eExiste And sTipo = "I" Then
    MsgBox "ESTE CODIGO YA ESTA REGSITRADO", vbCritical, Me.Caption
    VALIDA_DATOS = False
    TxtCodigo.SetFocus
    Exit Function
End If

If Trim(TxtDescripcion.Text) = "" Then
    MsgBox "INGRESE LA Descripcion", vbCritical, Me.Caption
    VALIDA_DATOS = False
    TxtDescripcion.SetFocus
    Exit Function
End If

End Function
