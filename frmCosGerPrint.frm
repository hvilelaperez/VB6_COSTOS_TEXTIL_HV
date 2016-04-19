VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmCosGerPrint 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Tipo Resumen Costos"
   ClientHeight    =   2700
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3990
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2700
   ScaleWidth      =   3990
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1710
      Left            =   75
      TabIndex        =   3
      Top             =   45
      Width           =   3825
      Begin VB.Frame Frame2 
         Height          =   615
         Left            =   360
         TabIndex        =   4
         Top             =   960
         Visible         =   0   'False
         Width           =   3015
         Begin VB.OptionButton OPTSOLES 
            Caption         =   "Soles"
            Height          =   195
            Left            =   600
            TabIndex        =   6
            Top             =   240
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.OptionButton optdolares 
            Caption         =   "Dólares"
            Height          =   195
            Left            =   1680
            TabIndex        =   5
            Top             =   240
            Width           =   975
         End
      End
      Begin VB.OptionButton optComp 
         Caption         =   "Comprado VS Consumo"
         Height          =   285
         Left            =   525
         TabIndex        =   1
         Top             =   690
         Width           =   2955
      End
      Begin VB.OptionButton optProg 
         Caption         =   "Programado VS Consumo"
         Height          =   285
         Left            =   525
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   2955
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   735
      TabIndex        =   2
      Top             =   1920
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmCosGerPrint.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmCosGerPrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public bCancel As Boolean

Private Sub Form_Load()
    bCancel = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Me.Visible Then
        Cancel = 200
        Me.Hide
    End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    If ActionName = "IMPRIMIR" Then bCancel = False
    Unload Me
End Sub

Private Sub optComp_Click()
        Frame2.Visible = True
End Sub

Private Sub optComp_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"

    End If
End Sub

Private Sub optProg_Click()
        Frame2.Visible = False
End Sub

Private Sub optProg_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"

    End If
End Sub
