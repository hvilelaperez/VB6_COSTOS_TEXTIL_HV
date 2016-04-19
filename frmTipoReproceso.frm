VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmTipoReproceso 
   Caption         =   "Tipos de Reproceso"
   ClientHeight    =   1920
   ClientLeft      =   3690
   ClientTop       =   2640
   ClientWidth     =   2775
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   1920
   ScaleWidth      =   2775
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   240
      TabIndex        =   3
      Top             =   0
      Width           =   2295
      Begin VB.OptionButton optKilos 
         Caption         =   "&Kilos"
         Enabled         =   0   'False
         Height          =   195
         Left            =   720
         TabIndex        =   0
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton optTiempo 
         Caption         =   "&Tiempo"
         Height          =   195
         Left            =   720
         TabIndex        =   1
         Top             =   720
         Value           =   -1  'True
         Width           =   855
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   120
      TabIndex        =   2
      Top             =   1320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmTipoReproceso.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmTipoReproceso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public lvAno As String
Public lvMes As String
Public StrOption As String


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim lvSql As String

On Error GoTo hand

StrOption = ""

Select Case ActionName
Case "ACEPTAR"
  StrOption = IIf(optKilos, "K", "T")
  Unload Me
Case "CANCELAR"
  Unload Me
End Select

Exit Sub
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub
