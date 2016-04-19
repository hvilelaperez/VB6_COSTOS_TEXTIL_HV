VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Begin VB.Form FrmManteCC_Area 
   Caption         =   "Mantenimiento Areas"
   ClientHeight    =   6870
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6840
   LinkTopic       =   "Form2"
   ScaleHeight     =   6870
   ScaleWidth      =   6840
   StartUpPosition =   2  'CenterScreen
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
      Height          =   1935
      Left            =   0
      TabIndex        =   2
      Top             =   4280
      Width           =   6855
      Begin VB.Frame FraRelacion 
         Caption         =   "Relacion Area"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   3120
         TabIndex        =   10
         Top             =   840
         Width           =   3495
         Begin VB.CheckBox ChkLavan 
            Caption         =   "Lavanderia"
            Height          =   255
            Left            =   2280
            TabIndex        =   16
            Top             =   600
            Width           =   1095
         End
         Begin VB.CheckBox ChkTejeduria 
            Caption         =   "Tejeduria"
            Height          =   255
            Left            =   2280
            TabIndex        =   15
            Top             =   240
            Width           =   975
         End
         Begin VB.CheckBox ChkTinto 
            Caption         =   "Tintoreria"
            Height          =   255
            Left            =   1200
            TabIndex        =   14
            Top             =   600
            Width           =   975
         End
         Begin VB.CheckBox ChkCost 
            Caption         =   "Costura"
            Height          =   255
            Left            =   120
            TabIndex        =   13
            Top             =   600
            Width           =   1095
         End
         Begin VB.CheckBox ChkCorte 
            Caption         =   "Corte"
            Height          =   255
            Left            =   1200
            TabIndex        =   12
            Top             =   240
            Width           =   735
         End
         Begin VB.CheckBox ChkAcab 
            Caption         =   "Acabados"
            Height          =   255
            Left            =   120
            TabIndex        =   11
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.TextBox TxtSecuencia 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1200
         TabIndex        =   5
         Top             =   920
         Width           =   540
      End
      Begin VB.TextBox TxtDescripcion 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1200
         TabIndex        =   4
         Top             =   560
         Width           =   5460
      End
      Begin VB.TextBox TxtCodigo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1200
         MaxLength       =   5
         TabIndex        =   3
         Top             =   195
         Width           =   960
      End
      Begin VB.Label Label2 
         Caption         =   "Secuencia :"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   1000
         Width           =   915
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion :"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   650
         Width           =   930
      End
      Begin VB.Label Label1 
         Caption         =   "Codigo :"
         Height          =   225
         Left            =   150
         TabIndex        =   7
         Top             =   270
         Width           =   720
      End
   End
   Begin VB.Frame Frame1 
      Height          =   4245
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6855
      Begin GridEX20.GridEX GridReg 
         Height          =   4005
         Left            =   60
         TabIndex        =   1
         Top             =   165
         Width           =   6735
         _ExtentX        =   11880
         _ExtentY        =   7064
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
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
         Column(1)       =   "FrmManteCC_Area.frx":0000
         Column(2)       =   "FrmManteCC_Area.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmManteCC_Area.frx":016C
         FormatStyle(2)  =   "FrmManteCC_Area.frx":02A4
         FormatStyle(3)  =   "FrmManteCC_Area.frx":0354
         FormatStyle(4)  =   "FrmManteCC_Area.frx":0408
         FormatStyle(5)  =   "FrmManteCC_Area.frx":04E0
         FormatStyle(6)  =   "FrmManteCC_Area.frx":0598
         ImageCount      =   0
         PrinterProperties=   "FrmManteCC_Area.frx":0678
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   1560
      TabIndex        =   6
      Top             =   6240
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"FrmManteCC_Area.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   5640
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmManteCC_Area"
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
    TxtCodigo = GridReg.Value(GridReg.Columns("codigo").Index)
    TxtSecuencia = GridReg.Value(GridReg.Columns("Secuencia").Index)
    TxtDescripcion = GridReg.Value(GridReg.Columns("Descripcion").Index)
    If GridReg.Value(GridReg.Columns("Acab").Index) = "*" Then
        ChkAcab.Value = Checked
    Else
        ChkAcab.Value = Unchecked
    End If
    If GridReg.Value(GridReg.Columns("Corte").Index) = "*" Then
        ChkCorte.Value = Checked
    Else
        ChkCorte.Value = Unchecked
    End If
    If GridReg.Value(GridReg.Columns("Costu").Index) = "*" Then
        ChkCost.Value = Checked
    Else
        ChkCost.Value = Unchecked
    End If
    If GridReg.Value(GridReg.Columns("Tinto").Index) = "*" Then
        ChkTinto.Value = Checked
    Else
        ChkTinto.Value = Unchecked
    End If
    If GridReg.Value(GridReg.Columns("Teje").Index) = "*" Then
        ChkTejeduria.Value = Checked
    Else
        ChkTejeduria.Value = Unchecked
    End If
    If GridReg.Value(GridReg.Columns("Lavan").Index) = "*" Then
        ChkLavan.Value = Checked
    Else
        ChkLavan.Value = Unchecked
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
            If GridReg.RowCount = 0 Then Exit Sub
            sTipo = "U"
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            HABILITA_CAMPOS True
            TxtDescripcion.SetFocus
        Case "ELIMINAR"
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
            If Valida_Datos Then
                Dim vCodigo
                vCodigo = TxtCodigo
                HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                HABILITA_CAMPOS False
                SALVAR_DATOS
                CARGA_GRID
                TxtCodigo.Enabled = False
                sTipo = ""
                Call GridReg.Find(GridReg.Columns("Codigo").Index, jgexEqual, vCodigo)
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
End Sub

Sub CARGA_GRID()
On Error GoTo ErrCargaGrid
    strSQL = "EXEC CC_Muestra_CC_Areas "
    Set GridReg.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    CONFIGURARGRID
Exit Sub
ErrCargaGrid:
ErrorHandler err, "Carga_Grid"
End Sub

Sub CONFIGURARGRID()
    GridReg.Columns("Codigo").Width = 900
    GridReg.Columns("Secuencia").Width = 850
    GridReg.Columns("Descripcion").Width = 2800
    
    GridReg.Columns("Acab").Width = 700
    GridReg.Columns("corte").Width = 700
    GridReg.Columns("costu").Width = 700
    GridReg.Columns("tinto").Width = 700
    GridReg.Columns("Teje").Width = 700
    GridReg.Columns("Lavan").Width = 700
    
End Sub

Sub LIMPIA()
    TxtCodigo.Text = ""
    TxtSecuencia.Text = ""
    TxtDescripcion.Text = ""
    ChkAcab.Value = Unchecked
    ChkCorte.Value = Unchecked
    ChkCost.Value = Unchecked
    ChkTinto.Value = Unchecked
    ChkTejeduria.Value = Unchecked
    ChkLavan.Value = Unchecked
End Sub

Sub HABILITA_CAMPOS(vBoolean As Boolean)
    TxtDescripcion.Enabled = vBoolean
    TxtSecuencia.Enabled = vBoolean
    FraRelacion.Enabled = vBoolean
End Sub

Sub SALVAR_DATOS()
On Error GoTo ErrSalvarDatos
    
    strSQL = "EXEC CC_Up_Man_CC_Areas '" & sTipo & "','" & UCase(TxtCodigo.Text) & "'," & Val(TxtSecuencia.Text) & ",'" & Trim(TxtDescripcion.Text) & "','" & IIf(ChkAcab, "*", "") & "','" & IIf(ChkCorte, "*", "") & "','" & IIf(ChkCost, "*", "") & "','" & IIf(ChkTinto, "*", "") & "','" & IIf(ChkTejeduria, "*", "") & "','" & IIf(ChkLavan, "*", "") & "'"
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

Function Valida_Datos() As Boolean
Valida_Datos = True

'If Trim(TxtCodigo.Text) = "" Then
'    MsgBox "EL CODIGO NO PUEDE SER VACIO", vbCritical, Me.Caption
'    Valida_Datos = False
'    TxtCodigo.SetFocus
'    Exit Function
'End If
'
If Trim(TxtDescripcion.Text) = "" Then
    MsgBox "Ingrese Descripcion", vbCritical, Me.Caption
    Valida_Datos = False
    TxtDescripcion.SetFocus
    Exit Function
End If
End Function

Private Sub TxtSecuencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}", True
End Sub
