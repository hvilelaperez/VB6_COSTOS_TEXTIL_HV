VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Begin VB.Form FrmBuscaMotivo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Busca Motivo"
   ClientHeight    =   3780
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5310
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3780
   ScaleWidth      =   5310
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraBuscar 
      Caption         =   "Buscar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   690
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   5280
      Begin VB.TextBox txtCod_Motivo 
         Height          =   315
         Left            =   1005
         TabIndex        =   0
         Top             =   240
         Width           =   2325
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Motivo"
         Height          =   195
         Left            =   300
         TabIndex        =   5
         Top             =   300
         Width           =   480
      End
   End
   Begin VB.Frame fraDatos 
      Caption         =   "Datos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2430
      Left            =   0
      TabIndex        =   3
      Top             =   705
      Width           =   5265
      Begin GridEX20.GridEX DGridLista 
         Height          =   2100
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   3704
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "FrmBuscaMotivo.frx":0000
         FormatStyle(2)  =   "FrmBuscaMotivo.frx":0138
         FormatStyle(3)  =   "FrmBuscaMotivo.frx":01E8
         FormatStyle(4)  =   "FrmBuscaMotivo.frx":029C
         FormatStyle(5)  =   "FrmBuscaMotivo.frx":0374
         FormatStyle(6)  =   "FrmBuscaMotivo.frx":042C
         FormatStyle(7)  =   "FrmBuscaMotivo.frx":050C
         ImageCount      =   0
         PrinterProperties=   "FrmBuscaMotivo.frx":052C
      End
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      Height          =   510
      Left            =   2175
      TabIndex        =   2
      Top             =   3240
      Width           =   1395
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   510
      Left            =   3765
      TabIndex        =   1
      Top             =   3240
      Width           =   1395
   End
End
Attribute VB_Name = "FrmBuscaMotivo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Dim Rs_Lista As ADODB.Recordset
Public oParent As Object
Public varTipo As String

Sub CARGA_GRID()
'    Set Rs_Lista = New ADODB.Recordset
'    Rs_Lista.ActiveConnection = cCONNECT
'    Rs_Lista.CursorType = adOpenStatic
'    Rs_Lista.CursorLocation = adUseClient
'    Rs_Lista.LockType = adLockReadOnly
    
    Select Case varTipo
        Case "1"
            strSQL = "select Cod_Motivo, Descripcion as Des_Motivo from cc_confec_motivos WHERE Cod_Motivo LIKE '" & Trim(Me.txtCod_Motivo.Text) & "%'"
        Case "2"
            strSQL = "select Cod_Motivo, Descripcion as Des_Motivo from cc_confec_motivos WHERE descripcion LIKE '" & Trim(Me.txtCod_Motivo.Text) & "%'"
    End Select
    
    Set DGridLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    DGridLista.Columns("Cod_Motivo").Width = "1200"
    DGridLista.Columns("Des_Motivo").Width = "3400"
    
    'Rs_Lista.Open strSQL
    'If Rs_Lista.RecordCount Then Set DGridLista.DataSource = Rs_Lista

    Me.txtCod_Motivo.SelStart = Len(Me.txtCod_Motivo.Text)

End Sub

Private Sub CmdAceptar_Click()
If DGridLista.RowCount > 0 Then
    oParent.Codigo = DGridLista.Value(DGridLista.Columns("Cod_Motivo").Index) 'Rs_Lista("Cod_Motivo").Value
    oParent.Descripcion = DGridLista.Value(DGridLista.Columns("Des_Motivo").Index)
Else
    oParent.Codigo = ""
    oParent.Descripcion = ""
End If
Unload Me
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub DGridlista_DblClick()
    Call CmdAceptar_Click
End Sub

Private Sub DGridLista_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then CmdAceptar_Click
End Sub

Private Sub Form_Load()
    'Call FormateaGrid(DGridLista)
End Sub

Private Sub txtCod_Motivo_Change()
    Call CARGA_GRID
End Sub

Private Sub txtCod_Motivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call CmdAceptar_Click
    End If
End Sub
