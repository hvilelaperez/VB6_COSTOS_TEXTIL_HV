VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmActualizaMinutosRollos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Modifica Tiempos"
   ClientHeight    =   1410
   ClientLeft      =   825
   ClientTop       =   2715
   ClientWidth     =   2565
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1410
   ScaleWidth      =   2565
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtMinutos 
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
      TabIndex        =   1
      Top             =   720
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmActualizaMinutosRollos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   " Minutos :"
      Height          =   195
      Left            =   480
      TabIndex        =   2
      Top             =   180
      Width           =   690
   End
End
Attribute VB_Name = "frmActualizaMinutosRollos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public lvSW As Boolean
Public lvCod_Ordtra As String
Public lvNum_Secuencia As Integer
Public lvNum_Rollo As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim lvSql As String
Select Case ActionName
Case Is = "ACEPTAR"
  lvSql = "tjo_actualiza_minutos_produccion '" & lvCod_Ordtra & "'," & lvNum_Secuencia & ",'" & lvNum_Rollo & "'," & IIf(txtMinutos = "", 0, txtMinutos)
  ExecuteCommandSQL cCONNECT, lvSql
  lvSW = True
Case Is = "CANCELAR"
  lvSW = False
End Select
Unload Me
End Sub

Private Sub txtMinutos_GotFocus()
  SendKeys "{home}+{end}"
End Sub

Private Sub txtMinutos_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  Call SoloNumeros(txtMinutos, KeyAscii, False, 2, 9)
End Sub

