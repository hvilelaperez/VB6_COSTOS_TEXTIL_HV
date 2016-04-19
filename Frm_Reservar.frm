VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_Reservar 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   1785
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3675
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1785
   ScaleWidth      =   3675
   StartUpPosition =   2  'CenterScreen
   Begin VB.OptionButton optReservado 
      Caption         =   "Reservado"
      Height          =   255
      Left            =   930
      TabIndex        =   3
      Top             =   660
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      Height          =   1785
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   3675
      Begin VB.OptionButton optNoReservado 
         Caption         =   "No reservado"
         Height          =   255
         Left            =   930
         TabIndex        =   2
         Top             =   300
         Value           =   -1  'True
         Width           =   1815
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   480
         TabIndex        =   0
         Top             =   1050
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"Frm_Reservar.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
End
Attribute VB_Name = "Frm_Reservar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strsalcartc As String
Public strresev As Integer
Public opcResev As Integer

Sub GRABAR()

Dim strSQL As String
On Error GoTo errores

  strSQL = "Hilado_2004..HIL_RESERVAR_STOCK_HILADO '" & strsalcartc & "', '" & IIf(optReservado.Value = True, opcResev, "0") & "'"
  ExecuteSQL cCONNECT, strSQL
  Unload Me

Exit Sub

errores:
    errores err.Number
End Sub

Private Sub Form_Unload(Cancel As Integer)
    strresev = "0"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "ACEPTAR"
        If optReservado.Value = True And strresev = 0 Then
            GRABAR
            strresev = opcResev
        ElseIf optNoReservado.Value = True And strresev = opcResev Then
            GRABAR
            strresev = opcResev
        End If
    Case "CANCELAR"
        strresev = 0
        Unload Me
    End Select
End Sub

Private Sub optNoReservado_Click()
    optReservado.Value = False
End Sub

Private Sub optReservado_Click()
    optNoReservado.Value = False
End Sub

