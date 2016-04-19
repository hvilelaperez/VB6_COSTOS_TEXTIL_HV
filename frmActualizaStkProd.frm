VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmActualizaStkProd 
   Caption         =   "Actualiza Stock en Produccion"
   ClientHeight    =   2070
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4500
   LinkTopic       =   "Form1"
   ScaleHeight     =   2070
   ScaleWidth      =   4500
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   480
      TabIndex        =   1
      Top             =   240
      Width           =   3735
      Begin VB.TextBox TxtMes 
         Height          =   330
         Left            =   1080
         TabIndex        =   0
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Kilos:"
         Height          =   165
         Left            =   600
         TabIndex        =   2
         Top             =   480
         Width           =   435
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1080
      TabIndex        =   3
      Top             =   1440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmActualizaStkProd.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmActualizaStkProd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public strSQL As String
Public sMes As String
Public sANo As String
Public skilos As String
Public sTipo As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        Grabar
    Case "SALIR"
        Unload Me
End Select
End Sub


Sub Grabar()
On Error GoTo errGrabar
Dim sMensaje As String

If sTipo = "S" Then
sMensaje = "Esta seguro que desea actualizar en Soles?"
Else
sMensaje = "Esta seguro que desea actualizar en Kilos?"
End If

strSQL = " EXEC hi_actualiza_stocks_en_produccion_proceso '" & sANo & "','" & sMes & "','" & TxtMes.Text & "','" & sTipo & "'"

If (MsgBox(sMensaje, vbYesNo, "Consulta")) = vbYes Then

ExecuteCommandSQL cCONNECT, strSQL
'MsgBox ("se registro correctamente")
Unload Me

End If

Exit Sub
errGrabar:
    MsgBox err.Description, vbCritical, "Grabar"
End Sub


Private Sub TxtMes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
   FunctButt1.SetFocus
  Else
  Call SoloNumeros(TxtMes, KeyAscii, True, 2)
 End If
End Sub
