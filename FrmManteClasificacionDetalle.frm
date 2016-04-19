VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmManteClasificacionDetalle 
   Caption         =   "Mantenimiento Clasificacion Detalle Masiva"
   ClientHeight    =   7995
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8010
   LinkTopic       =   "Form1"
   ScaleHeight     =   7995
   ScaleWidth      =   8010
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2760
      TabIndex        =   13
      Top             =   7440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmManteClasificacionDetalle.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   7935
      Begin VB.TextBox TxtTalla 
         Height          =   285
         Left            =   1560
         TabIndex        =   14
         Top             =   1320
         Width           =   855
      End
      Begin VB.CommandButton CmdPresent 
         Caption         =   "..."
         Height          =   300
         Left            =   2130
         TabIndex        =   6
         Top             =   960
         Width           =   330
      End
      Begin VB.CommandButton CmdFabrica 
         Caption         =   "..."
         Height          =   300
         Left            =   2130
         TabIndex        =   1
         Top             =   240
         Width           =   330
      End
      Begin VB.TextBox TxtDes_Present 
         Height          =   285
         Left            =   2520
         TabIndex        =   7
         Top             =   960
         Width           =   3975
      End
      Begin VB.TextBox Txtcod_Present 
         Height          =   285
         Left            =   1560
         TabIndex        =   5
         Top             =   960
         Width           =   495
      End
      Begin VB.TextBox TxtDescripcion 
         Height          =   285
         Left            =   2520
         TabIndex        =   4
         Top             =   600
         Width           =   3975
      End
      Begin VB.TextBox Txtcod_OrdPro 
         Height          =   285
         Left            =   1560
         TabIndex        =   3
         Top             =   600
         Width           =   855
      End
      Begin VB.TextBox TxtDes_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2520
         TabIndex        =   2
         Top             =   240
         Width           =   3975
      End
      Begin VB.TextBox TxtCod_Fabrica 
         Height          =   285
         Left            =   1560
         TabIndex        =   0
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Talla"
         Height          =   195
         Left            =   600
         TabIndex        =   15
         Top             =   1440
         Width           =   345
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Color"
         Height          =   195
         Left            =   600
         TabIndex        =   12
         Top             =   1080
         Width           =   360
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "OP"
         Height          =   195
         Left            =   600
         TabIndex        =   11
         Top             =   720
         Width           =   225
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   600
         TabIndex        =   10
         Top             =   360
         Width           =   525
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5505
      Left            =   0
      TabIndex        =   8
      Top             =   1800
      Width           =   7965
      _ExtentX        =   14049
      _ExtentY        =   9710
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmManteClasificacionDetalle.frx":0093
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmManteClasificacionDetalle.frx":03E5
      Column(2)       =   "FrmManteClasificacionDetalle.frx":04AD
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmManteClasificacionDetalle.frx":0551
      FormatStyle(2)  =   "FrmManteClasificacionDetalle.frx":0689
      FormatStyle(3)  =   "FrmManteClasificacionDetalle.frx":0739
      FormatStyle(4)  =   "FrmManteClasificacionDetalle.frx":07ED
      FormatStyle(5)  =   "FrmManteClasificacionDetalle.frx":08C5
      FormatStyle(6)  =   "FrmManteClasificacionDetalle.frx":097D
      FormatStyle(7)  =   "FrmManteClasificacionDetalle.frx":0A5D
      FormatStyle(8)  =   "FrmManteClasificacionDetalle.frx":0F15
      ImageCount      =   1
      ImagePicture(1) =   "FrmManteClasificacionDetalle.frx":1361
      PrinterProperties=   "FrmManteClasificacionDetalle.frx":16B3
   End
End
Attribute VB_Name = "FrmManteClasificacionDetalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo, Descripcion As String
Public sNum_Corre As Integer
Public fecClasificacion As String


Sub Busca_Fabrica()
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

oTipo.sQuery = "select Abr_Fabrica, Nom_Fabrica from Tg_fabrica"

oTipo.Cargar_Datos
oTipo.Show 1
If Codigo <> "" Then
     TxtCod_Fabrica.Text = Trim(Codigo)
     TxtDes_Fabrica.Text = Trim(Descripcion)
     TxtCod_Fabrica.Tag = DevuelveCampo("select cod_fabrica from tg_fabrica where abr_fabrica ='" & TxtCod_Fabrica.Text & "'", cCONNECT)
     Codigo = "": Descripcion = ""
     Txtcod_OrdPro.SetFocus
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub

Sub CARGA_GRID()
strSQL = "CC_Muestra_Detalles_por_Añadir " & sNum_Corre
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
End Sub

Private Sub CmdFabrica_Click()
Call Busca_Fabrica
End Sub

Private Sub CmdPresent_Click()
Call Busca_Color
End Sub

Private Sub Form_Load()
'CARGA_GRID
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
    Call Grabar
Case "CANCELAR"
    Unload Me
End Select
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
If GridEX1.Columns("Num_Prendas").Index = ColIndex Then
    Cancel = False
Else
    Cancel = True
End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
Call Busca_Fabrica
End Sub

Sub Busca_Color()
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
oTipo.sQuery = "SM_BUSCA_PRESENTACIONES_OP '" & TxtCod_Fabrica.Tag & "','" & Trim(Txtcod_OrdPro.Text) & "'"

oTipo.Cargar_Datos
oTipo.Show 1
If Codigo <> "" Then
     Txtcod_Present.Text = Trim(Codigo)
     TxtDes_Present.Text = Trim(Descripcion)
     Codigo = "": Descripcion = ""
     GridEX1.SetFocus
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub

Private Sub Txtcod_OrdPro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(Txtcod_OrdPro.Text) <> "" Then
        Txtcod_OrdPro.Text = Right("00000" & Txtcod_OrdPro.Text, 5)
        TxtDescripcion.Text = DevuelveCampo("select dbo.cf_Devuelve_Des_EstPro('" & TxtCod_Fabrica.Tag & "','" & Txtcod_OrdPro.Text & "')", cCONNECT)
        Txtcod_Present.SetFocus
    End If
End If
End Sub

Private Sub Txtcod_Present_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(TxtCod_Fabrica.Text) = "" Then
        MsgBox "Debe ingresar Fabrica", vbCritical
        TxtCod_Fabrica.SetFocus
        Exit Sub
    End If
    If Trim(Txtcod_OrdPro.Text) = "" Then
        MsgBox "Debe ingresar NP", vbCritical
        Txtcod_OrdPro.SetFocus
        Exit Sub
    End If
    Call Busca_Color
End If
End Sub

Sub Grabar()
Dim i As Long
Dim sAccion As String
On Error GoTo errGrabar
sAccion = "I"

For i = 1 To GridEX1.RowCount
    GridEX1.Row = i
    If Val(GridEX1.Value(GridEX1.Columns("num_prendas").Index)) <> 0 Then
       strSQL = "CC_Up_Man_CC_Conf_Detalle_Clasificacion '" & sAccion & "'," & sNum_Corre & ",0,'" & _
                                                TxtCod_Fabrica.Tag & "','" & Txtcod_OrdPro.Text & "','" & Txtcod_Present.Text & "','" & _
                                                GridEX1.Value(GridEX1.Columns("cod_motivo").Index) & "'," & Val(GridEX1.Value(GridEX1.Columns("num_prendas").Index)) & ",'" & GridEX1.Value(GridEX1.Columns("cod_motivo").Index) & "','" & fecClasificacion & "'"
                                                
       
        ExecuteCommandSQL cCONNECT, strSQL
    End If
Next
Unload Me
Exit Sub
errGrabar:
    ErrorHandler err, "Grabar"
End Sub

Private Sub TxtTalla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_Tallas
End If
End Sub

Sub Busca_Tallas()
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
oTipo.sQuery = "SM_BUSCA_TALLAS_PRESENTACIONES_OP '" & TxtCod_Fabrica.Tag & "','" & Trim(Txtcod_OrdPro.Text) & "'," & Val(Txtcod_Present.Text)

oTipo.Cargar_Datos
oTipo.Show 1
If Codigo <> "" Then
     TxtTalla.Text = Trim(Codigo)
     Codigo = "": Descripcion = ""
     GridEX1.SetFocus
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub
