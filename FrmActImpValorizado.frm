VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmActImpValorizado 
   Caption         =   "Actualización Importe Valorizado Hilados Tejeduria"
   ClientHeight    =   4170
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6420
   LinkTopic       =   "Form1"
   ScaleHeight     =   4170
   ScaleWidth      =   6420
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1920
      TabIndex        =   2
      Top             =   3600
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmActImpValorizado.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   3495
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   6375
      Begin VB.TextBox TxtColor 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   17
         Top             =   1970
         Width           =   4095
      End
      Begin VB.TextBox Txthilado 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   1600
         Width           =   1455
      End
      Begin VB.TextBox TxtProveedor 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   13
         Top             =   1230
         Width           =   4815
      End
      Begin VB.TextBox TxtImpValorizadoDol 
         Height          =   285
         Left            =   3360
         TabIndex        =   1
         Top             =   3000
         Width           =   1095
      End
      Begin VB.TextBox TxtImpValorizado 
         Height          =   285
         Left            =   3360
         TabIndex        =   0
         Top             =   2600
         Width           =   1095
      End
      Begin VB.TextBox TxtSecuencia 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4320
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   600
         Width           =   855
      End
      Begin VB.TextBox TxtNUm_MovStk 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox Txtnom_Almacen 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2280
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   240
         Width           =   3855
      End
      Begin VB.TextBox TxtCod_Almacen 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Color"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   18
         Top             =   2030
         Width           =   450
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Hilado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   16
         Top             =   1660
         Width           =   555
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Proveedor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   14
         Top             =   1275
         Width           =   885
      End
      Begin VB.Line Line2 
         X1              =   0
         X2              =   6360
         Y1              =   2400
         Y2              =   2400
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Imp. Valorizado Dolares"
         Height          =   195
         Left            =   1440
         TabIndex        =   12
         Top             =   3075
         Width           =   1665
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Imp. Valorizado Soles"
         Height          =   195
         Left            =   1440
         TabIndex        =   11
         Top             =   2685
         Width           =   1515
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   6360
         Y1              =   1080
         Y2              =   1080
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Secuencia"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3240
         TabIndex        =   10
         Top             =   660
         Width           =   915
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Movimiento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   660
         Width           =   975
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacén"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   300
         Width           =   735
      End
   End
End
Attribute VB_Name = "FrmActImpValorizado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_Almacen  As String
Public sNom_Almacen  As String
Public sNum_movStk As String
Public sNum_Secuencia As String

Public strSQL As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    If Valida_Datos = False Then Exit Sub
    Call Actualizar
Case "CANCELAR"
    Unload Me
End Select
End Sub

Private Sub TxtImpValorizado_GotFocus()
SelectionText TxtImpValorizado
End Sub

Private Sub TxtImpValorizado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
Else
    Call SoloNumeros(TxtImpValorizado, KeyAscii, True, 2)
End If
End Sub

Sub Actualizar()
On Error GoTo eRRActualizar

strSQL = "costos_actualiza_importe_valorizado_hilados_tejeduria_on_line '" & sCod_Almacen & "','" & sNum_movStk & "','" & sNum_Secuencia & "'," & Val(TxtImpValorizado.Text) & "," & Val(TxtImpValorizadoDol.Text)
ExecuteCommandSQL cCONNECT, strSQL

Unload Me
Exit Sub
eRRActualizar:
    ErrorHandler Err, "Actualizar"
End Sub
 
Private Sub TxtImpValorizadoDol_GotFocus()
SelectionText TxtImpValorizadoDol
End Sub

Private Sub TxtImpValorizadoDol_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
Else
    Call SoloNumeros(TxtImpValorizadoDol, KeyAscii, True, 2)
End If
End Sub


Function Valida_Datos() As Boolean
If Trim(Me.TxtImpValorizado.Text) = "" Then
    MsgBox "Ingrese importe valorizados Soles", vbCritical
    TxtImpValorizado.SetFocus
    Valida_Datos = False
    Exit Function
End If

If Trim(TxtImpValorizadoDol.Text) = "" Then
    MsgBox "Ingrese importe valorizados Dolares", vbCritical
    TxtImpValorizadoDol.SetFocus
    Valida_Datos = False
    Exit Function
End If
Valida_Datos = True
End Function
