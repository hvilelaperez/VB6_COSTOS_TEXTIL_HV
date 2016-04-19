VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmPrecioListaHiladoADD 
   Caption         =   "Form1"
   ClientHeight    =   2070
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4650
   LinkTopic       =   "Form1"
   ScaleHeight     =   2070
   ScaleWidth      =   4650
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraDatos 
      Height          =   1815
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4395
      Begin VB.TextBox txtproduccion 
         Height          =   300
         Left            =   1950
         TabIndex        =   2
         Top             =   675
         Width           =   1350
      End
      Begin VB.TextBox txtmercado 
         Height          =   285
         Left            =   1950
         TabIndex        =   1
         Top             =   195
         Width           =   1410
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   960
         TabIndex        =   5
         Top             =   1200
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmPrecioListaHiladoADD.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Produccion:"
         Height          =   195
         Left            =   945
         TabIndex        =   4
         Top             =   750
         Width           =   855
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Mercado:"
         Height          =   195
         Left            =   945
         TabIndex        =   3
         Top             =   255
         Width           =   675
      End
   End
End
Attribute VB_Name = "frmPrecioListaHiladoADD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Public strSQL As String
Public sMercado As String
Public sProduccion As String
Public sCodigo As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo hand
 
Select Case ActionName
Case "GRABAR"
 Grabar

Case "SALIR"
  Unload Me
End Select
 
Exit Sub
Resume
hand:
    ErrorHandler err, ActionName
End Sub

Private Sub txtmercado_GotFocus()
SelectionText txtmercado
End Sub

Private Sub txtmercado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtproduccion.SetFocus
Else
SoloNumeros txtmercado, KeyAscii, True, 2
End If

End Sub

Private Sub txtproduccion_GotFocus()
SelectionText txtproduccion
End Sub

Private Sub txtproduccion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
FunctButt1.SetFocus
Else
SoloNumeros txtproduccion, KeyAscii, True, 2
End If

End Sub

Sub Grabar()
On Error GoTo errGrabar
strSQL = " EXEC costos_actualiza_Precios_Mcdo_Prod_Hilados '" & Trim(sCodigo) & "','" & Trim(txtmercado.Text) & "','" & Trim(txtproduccion.Text) & "','" & vusu & "'"
ExecuteCommandSQL cCONNECT, strSQL
Unload Me
Exit Sub
errGrabar:
    MsgBox err.Description, vbCritical, "Grabar"
End Sub


