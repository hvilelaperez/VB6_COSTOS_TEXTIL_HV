VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Begin VB.Form FrmManteCC_Motivos 
   Caption         =   "Mantenimiento Motivos"
   ClientHeight    =   8880
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9690
   LinkTopic       =   "Form1"
   ScaleHeight     =   8880
   ScaleWidth      =   9690
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   945
      Left            =   0
      TabIndex        =   20
      Top             =   0
      Width           =   9615
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   8040
         TabIndex        =   25
         Top             =   240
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
      Begin VB.OptionButton OptDescripcion 
         Caption         =   "Descripcion"
         Height          =   195
         Left            =   360
         TabIndex        =   24
         Top             =   540
         Width           =   1335
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   360
         TabIndex        =   23
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.TextBox TxtCodigo_Busqueda 
         Height          =   285
         Left            =   1800
         TabIndex        =   22
         Top             =   200
         Width           =   735
      End
      Begin VB.TextBox TxtDescripcion_Busqueda 
         Height          =   285
         Left            =   1800
         TabIndex        =   21
         Top             =   540
         Width           =   4695
      End
   End
   Begin VB.Frame Frame1 
      Height          =   4245
      Left            =   0
      TabIndex        =   11
      Top             =   920
      Width           =   9615
      Begin GridEX20.GridEX GridReg 
         Height          =   3960
         Left            =   120
         TabIndex        =   12
         Top             =   165
         Width           =   9375
         _ExtentX        =   16536
         _ExtentY        =   6985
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
         Column(1)       =   "FrmManteCC_Motivos.frx":0000
         Column(2)       =   "FrmManteCC_Motivos.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "FrmManteCC_Motivos.frx":016C
         FormatStyle(2)  =   "FrmManteCC_Motivos.frx":02A4
         FormatStyle(3)  =   "FrmManteCC_Motivos.frx":0354
         FormatStyle(4)  =   "FrmManteCC_Motivos.frx":0408
         FormatStyle(5)  =   "FrmManteCC_Motivos.frx":04E0
         FormatStyle(6)  =   "FrmManteCC_Motivos.frx":0598
         ImageCount      =   0
         PrinterProperties=   "FrmManteCC_Motivos.frx":0678
      End
   End
   Begin VB.Frame Frame2 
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
      Height          =   3060
      Left            =   30
      TabIndex        =   0
      Top             =   5145
      Width           =   9615
      Begin VB.TextBox txtsoles 
         Enabled         =   0   'False
         Height          =   285
         Left            =   6690
         MaxLength       =   4
         TabIndex        =   39
         Top             =   2640
         Width           =   960
      End
      Begin VB.TextBox txtdoles 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3630
         MaxLength       =   4
         TabIndex        =   38
         Top             =   2610
         Width           =   960
      End
      Begin VB.Frame Frame4 
         Caption         =   "Vigente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   7680
         TabIndex        =   33
         Top             =   120
         Width           =   1455
         Begin VB.OptionButton OptNo 
            Caption         =   "No"
            Height          =   195
            Left            =   720
            TabIndex        =   35
            Top             =   240
            Width           =   615
         End
         Begin VB.OptionButton OptSi 
            Caption         =   "Si"
            Height          =   195
            Left            =   120
            TabIndex        =   34
            Top             =   240
            Value           =   -1  'True
            Width           =   495
         End
      End
      Begin VB.TextBox txtCod_Calidad_Prendas 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         MaxLength       =   1
         TabIndex        =   32
         Top             =   2565
         Width           =   360
      End
      Begin VB.TextBox TxtDes_Tmb 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2880
         TabIndex        =   29
         Top             =   2235
         Width           =   6285
      End
      Begin VB.TextBox TxtCod_Tmb 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         TabIndex        =   28
         Top             =   2235
         Width           =   660
      End
      Begin VB.TextBox TxtAbreviatura 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         MaxLength       =   4
         TabIndex        =   26
         Top             =   1935
         Width           =   960
      End
      Begin VB.Frame FraFactor 
         BorderStyle     =   0  'None
         Caption         =   "Frame3"
         Height          =   375
         Left            =   4560
         TabIndex        =   17
         Top             =   1920
         Visible         =   0   'False
         Width           =   3495
         Begin VB.TextBox TxtFactor_Conversion 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            Height          =   285
            Left            =   2400
            TabIndex        =   18
            Text            =   "0"
            Top             =   0
            Width           =   1020
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Factor Conversion Metros:"
            Height          =   195
            Left            =   480
            TabIndex        =   19
            Top             =   120
            Width           =   1860
         End
      End
      Begin VB.TextBox TxtUniMed 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         TabIndex        =   6
         Top             =   1635
         Width           =   660
      End
      Begin VB.TextBox TxtDes_UniMed 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2820
         TabIndex        =   7
         Top             =   1635
         Width           =   6285
      End
      Begin VB.CommandButton CmdArea 
         Caption         =   "..."
         Height          =   270
         Left            =   2880
         TabIndex        =   15
         Top             =   1035
         Width           =   270
      End
      Begin VB.TextBox TxtDes_Area 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3210
         TabIndex        =   4
         Top             =   1035
         Width           =   5925
      End
      Begin VB.TextBox TxtSecuencia 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         TabIndex        =   5
         Top             =   1335
         Width           =   540
      End
      Begin VB.TextBox TxtCod_Area 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         TabIndex        =   3
         Top             =   1035
         Width           =   660
      End
      Begin VB.TextBox TxtCodigo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         MaxLength       =   6
         TabIndex        =   1
         Top             =   435
         Width           =   960
      End
      Begin VB.TextBox TxtDescripcion 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         TabIndex        =   2
         Top             =   735
         Width           =   6975
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Costo S./"
         Height          =   195
         Left            =   5685
         TabIndex        =   37
         Top             =   2670
         Width           =   675
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Costo $"
         Height          =   195
         Left            =   3045
         TabIndex        =   36
         Top             =   2655
         Width           =   540
      End
      Begin VB.Label Label9 
         Caption         =   "Cod. Calidad Pre."
         Height          =   255
         Left            =   840
         TabIndex        =   31
         Top             =   2640
         Width           =   1455
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Cod. Timberland:"
         Height          =   195
         Left            =   840
         TabIndex        =   30
         Top             =   2340
         Width           =   1200
      End
      Begin VB.Label Label7 
         Caption         =   "Abreviatura :"
         Height          =   225
         Left            =   870
         TabIndex        =   27
         Top             =   2040
         Width           =   840
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Unidad Medida:"
         Height          =   195
         Left            =   870
         TabIndex        =   16
         Top             =   1740
         Width           =   1125
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Secuencia:"
         Height          =   195
         Left            =   870
         TabIndex        =   14
         Top             =   1440
         Width           =   810
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Area:"
         Height          =   195
         Left            =   870
         TabIndex        =   13
         Top             =   1140
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "Codigo :"
         Height          =   225
         Left            =   870
         TabIndex        =   10
         Top             =   510
         Width           =   720
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion :"
         Height          =   195
         Left            =   870
         TabIndex        =   9
         Top             =   825
         Width           =   930
      End
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   3000
      TabIndex        =   8
      Top             =   8280
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"FrmManteCC_Motivos.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   5640
      Top             =   6240
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmManteCC_Motivos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public CODIGO As String
Public DESCRIPCION As String
Dim strSQL As String
Dim sTipo As String

Private Sub CmdArea_Click()
Call Busca_Area(1)
End Sub

Private Sub Form_Unload(Cancel As Integer)
 If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Call CARGA_GRID
End Sub

Private Sub GridReg_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    If Trim(GridReg.Value(GridReg.Columns("Vigente").Index)) = "S" Then
        OptSi.Value = True
    Else
        OptNo.Value = True
    End If
    
    TxtCodigo = GridReg.Value(GridReg.Columns("codigo").Index)
    TxtDescripcion = GridReg.Value(GridReg.Columns("Descripcion").Index)
    TxtCod_Area.Text = GridReg.Value(GridReg.Columns("Area").Index)
    TxtDes_Area.Text = GridReg.Value(GridReg.Columns("Nombre_Area").Index)
    TxtSecuencia = GridReg.Value(GridReg.Columns("Secuencia").Index)
    TxtUniMed.Text = GridReg.Value(GridReg.Columns("cod_unimed").Index)
    TxtDes_UniMed.Text = GridReg.Value(GridReg.Columns("des_unimed").Index)
    TxtFactor_Conversion.Text = GridReg.Value(GridReg.Columns("Factor_Conversion").Index)
    TxtAbreviatura.Text = GridReg.Value(GridReg.Columns("Abreviatura").Index)
    TxtCod_Tmb.Text = GridReg.Value(GridReg.Columns("cod_tmb").Index)
    TxtDes_Tmb.Text = GridReg.Value(GridReg.Columns("Des_Tmb").Index)
    txtCod_Calidad_Prendas = RTrim(GridReg.Value(GridReg.Columns("ccpre").Index))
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
            If VALIDA_DATOS Then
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
    strSQL = "EXEC CC_Muestra_CC_Confec_motivos '" & IIf(OptCodigo, "1", "2") & "','" & Trim(TxtCodigo_Busqueda.Text) & "','" & Trim(TxtDescripcion_Busqueda.Text) & "'"
    Set GridReg.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    CONFIGURARGRID
Exit Sub
ErrCargaGrid:
ErrorHandler err, "Carga_Grid"
End Sub

Sub CONFIGURARGRID()
    GridReg.Columns("Codigo").Width = 750
    GridReg.Columns("Descripcion").Width = 2350
    GridReg.Columns("Area").Width = 750
    GridReg.Columns("Nombre_Area").Width = 1650
    GridReg.Columns("Secuencia").Width = 850
    GridReg.Columns("cod_unimed").Width = 850
    GridReg.Columns("des_unimed").Width = 1500
    GridReg.Columns("Factor_Conversion").Width = 1200
    GridReg.Columns("Abreviatura").Width = 1000
    GridReg.Columns("cod_Tmb").Width = 650
    GridReg.Columns("Des_TMB").Width = 0
    GridReg.Columns("ccpre").Width = 0
End Sub

Sub LIMPIA()
    TxtCodigo.Text = ""
    TxtDescripcion.Text = ""
    TxtCod_Area.Text = ""
    TxtDes_Area.Text = ""
    TxtSecuencia.Text = ""
    TxtUniMed.Text = ""
    TxtDes_UniMed.Text = ""
    TxtFactor_Conversion.Text = ""
    TxtAbreviatura.Text = ""
    TxtCod_Tmb.Text = ""
    TxtDes_Tmb.Text = ""
    Me.txtCod_Calidad_Prendas = ""
End Sub

Sub HABILITA_CAMPOS(vBoolean As Boolean)
    TxtDescripcion.Enabled = vBoolean
    TxtCod_Area.Enabled = vBoolean
    TxtDes_Area.Enabled = vBoolean
    TxtSecuencia.Enabled = vBoolean
    TxtUniMed.Enabled = vBoolean
    TxtDes_UniMed.Enabled = vBoolean
    TxtFactor_Conversion.Enabled = vBoolean
    TxtAbreviatura.Enabled = vBoolean
    TxtCod_Tmb.Enabled = vBoolean
    TxtDes_Tmb.Enabled = vBoolean
    Me.txtCod_Calidad_Prendas.Enabled = vBoolean
End Sub

Sub SALVAR_DATOS()
On Error GoTo errSalvarDatos
    If Trim(TxtFactor_Conversion) = "" Then TxtFactor_Conversion.Text = "0"
    
        
    'strSQL = "EXEC CC_Up_Man_CC_Confec_Motivos '" & sTipo & "','" & UCase(TxtCodigo.Text) & "','" & Trim(TxtDescripcion.Text) & "','" & Trim(TxtCod_Area.Text) & "'," & Val(TxtSecuencia.Text) & ",'" & Trim(TxtUniMed.Text) & "'," & CDbl(TxtFactor_Conversion.Text) & ",'" & Trim(TxtAbreviatura.Text) & "','" & TxtCod_Tmb.Text & "','" & Me.txtCod_Calidad_Prendas & "','" & IIf(OptSi, "S", "N") & "'"
    
    strSQL = "EXEC CC_Up_Man_CC_Confec_Motivos '" & sTipo & "','" & UCase(TxtCodigo.Text) & "','" & Trim(TxtDescripcion.Text) & "','" & Trim(TxtCod_Area.Text) & "'," & Val(TxtSecuencia.Text) & ",'" & Trim(TxtUniMed.Text) & "'," & CDbl(TxtFactor_Conversion.Text) & ",'" & Trim(TxtAbreviatura.Text) & "','" & TxtCod_Tmb.Text & "','" & Me.txtCod_Calidad_Prendas & "','" & IIf(OptSi, "S", "N") & "', '" & Me.txtdoles & "', '" & Me.txtsoles & "'"
    
    ExecuteCommandSQL cCONNECT, strSQL
    
Exit Sub
errSalvarDatos:
    ErrorHandler err, "SALVAR_DATOS"
End Sub

Private Sub Form_Load()
Dim sSeguridad As String
    
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    MantFunc1.FunctionsUser = sSeguridad
    
    CARGA_GRID
    'HabilitaMant MantFunc1, "ADICIONAR/MODIFICAR/SALIR"
    Dim oFrm As New Frm_Toolbar
    oFrm.CambiarContenedor Me
    Set oFrm = Nothing
    
    
End Sub

Private Sub OptCodigo_Click()
TxtCodigo_Busqueda.SetFocus
End Sub

Private Sub OptDescripcion_Click()
TxtCodigo_Busqueda.SetFocus
End Sub

Private Sub TxtAbreviatura_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    SendKeys "{TAB}"
End If
End Sub

Private Sub txtCod_Area_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(TxtCod_Area.Text) <> "" Then
            TxtDes_Area.Text = DevuelveCampo("select descripcion from cc_areas where cod_area_cc ='" & Trim(TxtCod_Area.Text) & "'", cCONNECT)
            If TxtDes_Area.Text <> "" Then TxtSecuencia.SetFocus
        Else
            Call Busca_Area(1)
        End If
    End If
End Sub

Private Sub txtCod_Calidad_Prendas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    MantFunc1.SetFocus
End If
End Sub

Private Sub TxtCod_Tmb_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Defectos_Tmb(1)
End If
End Sub

Private Sub TxtCodigo_Busqueda_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    FunctButt1.SetFocus
End If
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}", True
    End If
End Sub

Private Sub TxtDes_Area_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_Area(2)
End If
End Sub

Private Sub TxtDes_Tmb_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Defectos_Tmb(2)
End If
End Sub

Private Sub TxtDes_UniMed_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_UniMed(2)
End If
End Sub

Private Sub TxtDescripcion_Busqueda_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    FunctButt1.SetFocus
End If
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}", True
End Sub

Function VALIDA_DATOS() As Boolean
VALIDA_DATOS = True

If Trim(TxtDescripcion.Text) = "" Then
    MsgBox "Ingrese Descripcion", vbCritical, Me.Caption
    VALIDA_DATOS = False
    TxtDescripcion.SetFocus
    Exit Function
End If
End Function

Private Sub TxtFactor_Conversion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
Else
Call SoloNumeros(TxtFactor_Conversion, KeyAscii, True, 2)
End If
End Sub

Private Sub txtSecuencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{TAB}", True
End Sub

Sub Busca_Area(Opcion As Integer)
Dim oTipo As New frmBusqGeneral
Dim Rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Opcion = 1 Then
    oTipo.SQuery = "CC_Muestra_CC_Areas"
Else
    oTipo.SQuery = "select Cod_Area_CC as Codigo, Descripcion , Secuencia from CC_Areas where Descripcion like '%" & TxtDes_Area.Text & "%'"
End If
oTipo.CARGAR_DATOS
oTipo.Show 1
If CODIGO <> "" Then
     TxtCod_Area.Text = Trim(CODIGO)
     TxtDes_Area.Text = Trim(DESCRIPCION)
     CODIGO = "": DESCRIPCION = ""
     TxtSecuencia.SetFocus
End If
Set oTipo = Nothing
Set Rs = Nothing
End Sub


Sub Busca_UniMed(Opcion As Integer)
Dim oTipo As New frmBusqGeneral
Dim Rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Opcion = 1 Then
    oTipo.SQuery = "select cod_unimed as Codigo, Des_UniMed from tg_unimed where cod_unimed like '%" & Trim(TxtUniMed.Text) & "%'"
Else
    oTipo.SQuery = "select cod_unimed as Codigo, Des_UniMed from tg_unimed where des_unimed like '%" & Trim(TxtDes_UniMed.Text) & "%'"
End If

oTipo.CARGAR_DATOS
oTipo.Show 1
If CODIGO <> "" Then
     TxtUniMed.Text = Trim(CODIGO)
     TxtDes_UniMed.Text = Trim(DESCRIPCION)
     CODIGO = "": DESCRIPCION = ""
     TxtCod_Tmb.SetFocus
End If
Set oTipo = Nothing
Set Rs = Nothing
End Sub

Private Sub TxtUniMed_Change()
If TxtUniMed.Text = "UN" Then
    FraFactor.Visible = True
Else
    TxtFactor_Conversion.Text = "0"
    FraFactor.Visible = False
End If
End Sub

Private Sub TxtUniMed_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_UniMed(1)
End If
End Sub

Sub Defectos_Tmb(Opcion As Integer)
Dim oTipo As New frmBusqGeneral
Dim Rs As New ADODB.Recordset

Set oTipo.oParent = Me

If Opcion = 1 Then
    oTipo.SQuery = "select Codigo, Descripcion from CC_Defectos_Timberland where codigo like '%" & Trim(TxtCod_Tmb.Text) & "%'"
Else
    oTipo.SQuery = "select Codigo, Descripcion from CC_Defectos_Timberland where descripcion like '%" & Trim(TxtDes_Tmb.Text) & "%'"
End If

oTipo.CARGAR_DATOS
oTipo.Show 1
If CODIGO <> "" Then
     TxtCod_Tmb.Text = Trim(CODIGO)
     TxtDes_Tmb.Text = Trim(DESCRIPCION)
     CODIGO = "": DESCRIPCION = ""
     Me.txtCod_Calidad_Prendas.SetFocus
End If
Set oTipo = Nothing
Set Rs = Nothing
End Sub
