VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmCostosFijoTinto 
   Caption         =   "Ver Costos Fijo Tintoreria"
   ClientHeight    =   3165
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6720
   LinkTopic       =   "Form1"
   ScaleHeight     =   3165
   ScaleWidth      =   6720
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2415
      Left            =   120
      TabIndex        =   7
      Top             =   0
      Width           =   6495
      Begin VB.TextBox txt5 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   4
         Text            =   "0"
         Top             =   1800
         Width           =   975
      End
      Begin VB.TextBox txt6 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   4800
         TabIndex        =   5
         Text            =   "0"
         Top             =   1800
         Width           =   975
      End
      Begin VB.TextBox txt2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   4800
         TabIndex        =   1
         Text            =   "0"
         Top             =   360
         Width           =   975
      End
      Begin VB.TextBox txt4 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   4800
         TabIndex        =   3
         Text            =   "0"
         Top             =   1080
         Width           =   975
      End
      Begin VB.TextBox txt1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   0
         Text            =   "0"
         Top             =   360
         Width           =   975
      End
      Begin VB.TextBox txt3 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   2
         Text            =   "0"
         Top             =   1080
         Width           =   975
      End
      Begin VB.Label Label6 
         Caption         =   "Depreciacion x Kg  :"
         Height          =   435
         Left            =   240
         TabIndex        =   13
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label Label5 
         Caption         =   "Otros Indirectos x Kg :"
         Height          =   435
         Left            =   3240
         TabIndex        =   12
         Top             =   1680
         Width           =   1200
      End
      Begin VB.Label Label4 
         Caption         =   "Costo lth2o  :"
         Height          =   195
         Left            =   3240
         TabIndex        =   11
         Top             =   280
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "Costo Personal x kg Tela  :"
         Height          =   435
         Left            =   3240
         TabIndex        =   10
         Top             =   960
         Width           =   1080
      End
      Begin VB.Label Label1 
         Caption         =   "Costo kg Vapor x kg Tela  :"
         Height          =   435
         Left            =   240
         TabIndex        =   9
         Top             =   280
         Width           =   1125
      End
      Begin VB.Label Label2 
         Caption         =   "Costo Energia x kg Tela :"
         Height          =   435
         Left            =   240
         TabIndex        =   8
         Top             =   960
         Width           =   1065
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2130
      TabIndex        =   6
      Top             =   2520
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmCostosFijoTinto.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "FrmCostosFijoTinto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public lvCodAreaCostos As String, lvAno As String, lvMes As String, lvNew As Boolean
Public CODIGO As String, strSql As String
Public DESCRIPCION As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case Is = "ACEPTAR"
    If txt1.Text < 0 Or txt2.Text < 0 Or txt3.Text < 0 Or txt4.Text < 0 Or txt5.Text < 0 Or txt6.Text < 0 Then
        MsgBox "No debe ingresar números negativos, verificar..."
        Exit Sub
    
    End If
    Grabar
    Unload Me
    
Case Is = "CANCELAR"
    Unload Me
End Select
End Sub

Sub Grabar()
On Error GoTo err
strSql = "COSTOS_Man_Fijos_Tintoreria_Telas_Ano_Mes '" & lvAno & "','" & lvMes & "'," & txt1.Text & "," & txt2.Text & "," & txt3.Text & "," & txt4.Text & "," & txt5.Text & "," & txt6.Text & ""
        
ExecuteCommandSQL cCONNECT, strSql
MsgBox "Operación realizada con éxito", vbInformation
Unload Me
Exit Sub
err:
    ErrorHandler err, "Grabar"
End Sub

Private Sub txt1_GotFocus()
  SelectionText txt1
End Sub

Private Sub txt1_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    txt2.SetFocus
  End If
End Sub

Private Sub txt2_GotFocus()
  SelectionText txt2
End Sub

Private Sub txt2_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    txt3.SetFocus
  End If
End Sub

Private Sub txt3_GotFocus()
  SelectionText txt3
End Sub

Private Sub txt3_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    txt4.SetFocus
  End If
End Sub

Private Sub txt4_GotFocus()
  SelectionText txt4
End Sub

Private Sub txt4_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    txt5.SetFocus
  End If
End Sub

Private Sub txt5_GotFocus()
  SelectionText txt5
End Sub

Private Sub txt5_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    txt6.SetFocus
  End If
End Sub

Private Sub txt6_GotFocus()
  SelectionText txt6
End Sub

Private Sub txt6_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    FunctButt1.SetFocus
  End If
End Sub
