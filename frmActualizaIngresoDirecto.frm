VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmActualizaIngresoDirecto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Modifica Importes"
   ClientHeight    =   2190
   ClientLeft      =   3660
   ClientTop       =   2100
   ClientWidth     =   2565
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2190
   ScaleWidth      =   2565
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtImpDolares 
      Alignment       =   1  'Right Justify
      Height          =   320
      Left            =   1320
      MaxLength       =   55
      TabIndex        =   1
      Text            =   "0"
      Top             =   600
      Width           =   855
   End
   Begin VB.TextBox txtImpSoles 
      Alignment       =   1  'Right Justify
      Height          =   320
      Left            =   1320
      MaxLength       =   55
      TabIndex        =   0
      Text            =   "0"
      Top             =   120
      Width           =   855
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   0
      TabIndex        =   2
      Top             =   1320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmActualizaIngresoDirecto.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Imp Dolares :"
      Height          =   195
      Left            =   240
      TabIndex        =   4
      Top             =   660
      Width           =   930
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Imp Soles :"
      Height          =   195
      Left            =   240
      TabIndex        =   3
      Top             =   180
      Width           =   780
   End
End
Attribute VB_Name = "frmActualizaIngresoDirecto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public lvSW As Boolean
Public lvCod_Almacen As String
Public lvNum_Mov As String
Public lvNum_Sec As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim lvSql As String
Select Case ActionName
Case Is = "ACEPTAR"
  lvSql = "costos_ingreso_directo_costo_tinto_interno '" & lvCod_Almacen & "','" & lvNum_Mov & "','" & lvNum_Sec & "'," & IIf(txtImpSoles = "", 0, txtImpSoles) & "," & IIf(txtImpDolares = "", 0, txtImpDolares)
  ExecuteCommandSQL cCONNECT, lvSql
  lvSW = True
Case Is = "CANCELAR"
  lvSW = False
End Select
Unload Me
End Sub


Private Sub txtImpSoles_GotFocus()
  SendKeys "{home}+{end}"
End Sub

Private Sub txtImpSoles_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  Call SoloNumeros(txtImpSoles, KeyAscii, False, 2, 9)
End Sub

Private Sub txtImpdolares_GotFocus()
  SendKeys "{home}+{end}"
End Sub

Private Sub txtImpdolares_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  Call SoloNumeros(txtImpDolares, KeyAscii, False, 2, 9)
End Sub

