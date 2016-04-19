VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmBusqGeneral4 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Busqueda"
   ClientHeight    =   4170
   ClientLeft      =   1965
   ClientTop       =   2100
   ClientWidth     =   6885
   Icon            =   "frmBusqGeneral4.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4170
   ScaleWidth      =   6885
   StartUpPosition =   2  'CenterScreen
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
      Left            =   4335
      TabIndex        =   1
      Tag             =   "&OK"
      Top             =   3600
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
      Left            =   5580
      TabIndex        =   0
      Tag             =   "&Cancel"
      Top             =   3600
      Width           =   1215
   End
   Begin GridEX20.GridEX DGridLista 
      Height          =   3450
      Left            =   60
      TabIndex        =   2
      Top             =   45
      Width           =   6735
      _ExtentX        =   11880
      _ExtentY        =   6085
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      TabKeyBehavior  =   1
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmBusqGeneral4.frx":000C
      FormatStyle(2)  =   "frmBusqGeneral4.frx":0144
      FormatStyle(3)  =   "frmBusqGeneral4.frx":01F4
      FormatStyle(4)  =   "frmBusqGeneral4.frx":02A8
      FormatStyle(5)  =   "frmBusqGeneral4.frx":0380
      FormatStyle(6)  =   "frmBusqGeneral4.frx":0438
      FormatStyle(7)  =   "frmBusqGeneral4.frx":0518
      ImageCount      =   0
      PrinterProperties=   "frmBusqGeneral4.frx":0538
   End
End
Attribute VB_Name = "frmBusqGeneral4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public oParent As Object
Public sQuery As String, Campo As Integer, lvSW As Boolean
Dim Rs_Carga As New ADODB.Recordset

Sub Cargar_Datos()
On Error GoTo Cargar_DatosErr

Set DGridLista.ADORecordset = CargarRecordSetDesconectado(sQuery, cCONNECT)

'If DGridLista.Columns.Count = 2 Then
'    DGridLista.Columns(2).Width = 4000
'End If

With oParent
    .codigo = ""
    .Descripcion = ""
    
End With
Exit Sub
Resume
Cargar_DatosErr:
    Set Rs_Carga = Nothing
    ErrorHandler err, "Cargar_Datos"
End Sub

Private Sub DGridlista_DblClick()
    With oParent
        If DGridLista.RowCount > 0 Then DGridLista.ADORecordset.AbsolutePosition = DGridLista.RowIndex(DGridLista.Row)
        .codigo = DGridLista.Value(DGridLista.Columns(1).Index)
        
        If DGridLista.Columns.Count > 1 Then
            If IsNull(DGridLista.Value(DGridLista.Columns(2).Index)) Then
                .Descripcion = ""
            Else
                .Descripcion = DGridLista.Value(DGridLista.Columns(2).Index)
            End If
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
            Dim Rs As New ADODB.Recordset
            Set Rs = DGridLista.ADORecordset
            Rs.MoveFirst
            Call BuscaCampo(Rs, Rs(Campo).Name, UCase(Chr(KeyAscii)))
            DGridLista.MoveToBookmark Rs.Bookmark
    '        Call DGridLista.Find(1, jgexContains, UCase(Chr(KeyAscii)))
            Set Rs = Nothing
        End If
    End If
End Sub

Private Sub Form_Activate()
    DGridLista.SetFocus
End Sub

Private Sub Form_Load()
Call FormSet(Me)
   SetGeneralGridEX DGridLista, 0, 1
   Campo = 0
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Set Rs_Carga = Nothing
End Sub
Private Sub CmdAceptar_Click()
    DGridlista_DblClick
End Sub
Private Sub CmdCancelar_Click()
oParent.codigo = ""
Unload Me
End Sub

