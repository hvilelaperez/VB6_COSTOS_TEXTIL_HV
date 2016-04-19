VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmBusqGeneralOpcion 
   Caption         =   "Busqueda"
   ClientHeight    =   5055
   ClientLeft      =   2850
   ClientTop       =   2295
   ClientWidth     =   6900
   Icon            =   "frmBusqGeneralOpcion.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5055
   ScaleWidth      =   6900
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Busqueda"
      Height          =   735
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   6735
      Begin VB.TextBox txtBus 
         Height          =   375
         Left            =   2400
         TabIndex        =   0
         Top             =   250
         Width           =   4095
      End
      Begin VB.OptionButton optDes 
         Caption         =   "&Descripcion"
         Height          =   255
         Left            =   1080
         TabIndex        =   5
         Top             =   310
         Width           =   1215
      End
      Begin VB.OptionButton optCod 
         Caption         =   "C&odigo"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   310
         Value           =   -1  'True
         Width           =   855
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   240
      Top             =   4800
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   4200
      TabIndex        =   2
      Tag             =   "&OK"
      Top             =   4440
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   5520
      TabIndex        =   3
      Tag             =   "&Cancel"
      Top             =   4440
      Width           =   1215
   End
   Begin GridEX20.GridEX DGridLista 
      Height          =   3300
      Left            =   120
      TabIndex        =   1
      Top             =   960
      Width           =   6660
      _ExtentX        =   11748
      _ExtentY        =   5821
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmBusqGeneralOpcion.frx":01CA
      FormatStyle(2)  =   "frmBusqGeneralOpcion.frx":0302
      FormatStyle(3)  =   "frmBusqGeneralOpcion.frx":03B2
      FormatStyle(4)  =   "frmBusqGeneralOpcion.frx":0466
      FormatStyle(5)  =   "frmBusqGeneralOpcion.frx":053E
      FormatStyle(6)  =   "frmBusqGeneralOpcion.frx":05F6
      FormatStyle(7)  =   "frmBusqGeneralOpcion.frx":06D6
      ImageCount      =   0
      PrinterProperties=   "frmBusqGeneralOpcion.frx":06F6
   End
End
Attribute VB_Name = "frmBusqGeneralOpcion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public oParent As Object
Public sQuery As String
Dim Rs_Carga As New ADODB.Recordset
Public Codigo As String, Descripcion As String, TipoAdd As String

Sub CARGAR_DATOS()
On Error GoTo Cargar_DatosErr
Set DGridLista.ADORecordset = CargarRecordSetDesconectado(sQuery, cCONNECT)

If DGridLista.Columns.Count = 2 Then
    DGridLista.Columns(2).Width = 4000
End If
With oParent
    .Codigo = ""
    .Descripcion = ""
    
    If DGridLista.Columns.Count = 3 Then
        .TipoAdd = ""
    End If
    
End With
Exit Sub
Cargar_DatosErr:
    Set Rs_Carga = Nothing
    ErrorHandler err, "Cargar_Datos"
End Sub

Private Sub DGridlista_DblClick()
    With oParent
        If DGridLista.RowCount > 0 Then DGridLista.ADORecordset.AbsolutePosition = DGridLista.RowIndex(DGridLista.Row)
        'DGridLista.ADORecordset.AbsolutePosition = DGridLista.RowIndex(DGridLista.Row)
    
        .Codigo = DGridLista.Value(DGridLista.Columns(1).Index)
        
        If DGridLista.Columns.Count > 1 Then
            If IsNull(DGridLista.Value(DGridLista.Columns(2).Index)) Then
                .Descripcion = ""
            Else
                .Descripcion = DGridLista.Value(DGridLista.Columns(2).Index)
            End If
        End If
        
        If DGridLista.Columns.Count = 3 Then
            .TipoAdd = DGridLista.Value(DGridLista.Columns(3).Index)
        End If
        
    End With
Unload Me
End Sub

Private Sub DGridLista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        DGridlista_DblClick
    End If
End Sub

Private Sub DGridLista_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        DGridlista_DblClick
    Else
        If DGridLista.RowCount > 0 Then
            Dim rs As New ADODB.Recordset
            Set rs = DGridLista.ADORecordset
            rs.MoveFirst
            Call BuscaCampo(rs, rs(0).Name, UCase(Chr(KeyAscii)))
            DGridLista.MoveToBookmark rs.Bookmark
    '        Call DGridLista.Find(1, jgexContains, UCase(Chr(KeyAscii)))
            Set rs = Nothing
        End If
    End If
End Sub

Private Sub Form_Activate()
    DGridLista.SetFocus
End Sub

Private Sub Form_Load()
Call FormSet(Me)
   SetGeneralGridEX DGridLista, 0, 1
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Set Rs_Carga = Nothing
End Sub
Private Sub CmdAceptar_Click()
    DGridlista_DblClick
End Sub
Private Sub cmdCancelar_Click()
oParent.Codigo = ""
Unload Me
End Sub

Private Sub optCod_Click()
txtBus = ""
txtBus.SetFocus
End Sub

Private Sub optDes_Click()
txtBus = ""
txtBus.SetFocus
End Sub

Private Sub txtBus_Change()
Dim Columm As Integer
  If optCod Then
    Call DGridLista.Find(1, jgexGreaterThan, txtBus)
  Else
    Call DGridLista.Find(2, jgexContains, txtBus)
  End If
End Sub

Private Sub txtBus_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = 40 Then DGridLista.SetFocus
End Sub
