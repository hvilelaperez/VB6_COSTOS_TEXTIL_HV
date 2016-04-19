VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmModOcurrPro 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8025
   ClientLeft      =   4065
   ClientTop       =   2265
   ClientWidth     =   5505
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8025
   ScaleWidth      =   5505
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   5295
      Begin VB.TextBox txtNomCom 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   1770
         TabIndex        =   14
         Top             =   600
         Width           =   2550
      End
      Begin VB.TextBox txtCodComb 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   1200
         TabIndex        =   13
         Top             =   600
         Width           =   540
      End
      Begin VB.TextBox txtNomtela 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   1650
         TabIndex        =   11
         Top             =   240
         Width           =   3390
      End
      Begin VB.TextBox txtCodTela 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   600
         TabIndex        =   10
         Top             =   240
         Width           =   900
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Combinacion"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   15
         Top             =   645
         Width           =   915
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tela"
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   12
         Top             =   285
         Width           =   315
      End
   End
   Begin VB.TextBox txtAccionCorrectiva 
      Height          =   1485
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   3
      Top             =   5760
      Width           =   5070
   End
   Begin VB.TextBox txtCausaFunda 
      Height          =   1485
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   2
      Top             =   3960
      Width           =   5070
   End
   Begin VB.TextBox txtProblemaGenerado 
      Height          =   1485
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   1
      Top             =   2160
      Width           =   5070
   End
   Begin MSComCtl2.DTPicker dtpFecha 
      Height          =   285
      Left            =   720
      TabIndex        =   0
      Top             =   1515
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   503
      _Version        =   393216
      Format          =   62980097
      CurrentDate     =   38258
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1440
      TabIndex        =   4
      Top             =   7440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmModOcurrPro.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   2160
      TabIndex        =   16
      Top             =   7440
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~1~~0~Falso~Falso~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Fecha 
      AutoSize        =   -1  'True
      Caption         =   "Accion Correctiva :"
      Height          =   195
      Index           =   3
      Left            =   120
      TabIndex        =   8
      Top             =   5520
      Width           =   1350
   End
   Begin VB.Label Fecha 
      AutoSize        =   -1  'True
      Caption         =   "Causa Fundamental / Raiz :"
      Height          =   195
      Index           =   2
      Left            =   120
      TabIndex        =   7
      Top             =   3720
      Width           =   1980
   End
   Begin VB.Label Fecha 
      AutoSize        =   -1  'True
      Caption         =   "Problema Generado :"
      Height          =   195
      Index           =   0
      Left            =   120
      TabIndex        =   6
      Top             =   1920
      Width           =   1500
   End
   Begin VB.Label Fecha 
      AutoSize        =   -1  'True
      Caption         =   "Fecha"
      Height          =   195
      Index           =   1
      Left            =   120
      TabIndex        =   5
      Top             =   1560
      Width           =   450
   End
End
Attribute VB_Name = "frmModOcurrPro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Stipo As String

Private Sub Form_Activate()
If Stipo = "I" Then dtpFecha = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim lvString As String

On Error GoTo DprDepurar

Select Case ActionName
Case Is = "GRABAR"
  lvString = "cc_man_ocurrencias_telas '" & Stipo & "','" & txtCodTela & "','" & txtCodComb & "','" & dtpFecha & "','" & txtProblemaGenerado & "','" & txtCausaFunda & "','" & txtAccionCorrectiva & "','" & vusu & "'"
  ExecuteCommandSQL cCONNECT, lvString
  Unload Me
Case Is = "CANCELAR"
  Unload Me
End Select
Exit Sub

DprDepurar:
ErrorHandler err, ActionName
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Unload Me
End Sub
