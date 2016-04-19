VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FrmModHoraProduccion 
   Caption         =   "Modificación Horas de Producción"
   ClientHeight    =   1905
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5985
   LinkTopic       =   "Form1"
   ScaleHeight     =   1905
   ScaleWidth      =   5985
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1680
      TabIndex        =   2
      Top             =   1320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmModHoraProduccion.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Caption         =   "Fecha - Hora Producción  (Formato : dd/mm/yyyy hh:mm)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   5895
      Begin MSMask.MaskEdBox MskInicio 
         Height          =   270
         Left            =   2640
         TabIndex        =   0
         Top             =   360
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   476
         _Version        =   393216
         MaxLength       =   16
         Format          =   "dd/mm/yyyy hh:mm"
         Mask            =   "##/##/#### ##:##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MskFin 
         Height          =   270
         Left            =   2640
         TabIndex        =   1
         Top             =   720
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   476
         _Version        =   393216
         MaxLength       =   16
         Format          =   "dd/mm/yyyy hh:mm"
         Mask            =   "##/##/#### ##:##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Fin Producción:"
         Height          =   195
         Left            =   960
         TabIndex        =   5
         Top             =   795
         Width           =   1110
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Inicio Producción:"
         Height          =   195
         Left            =   960
         TabIndex        =   4
         Top             =   420
         Width           =   1275
      End
   End
End
Attribute VB_Name = "FrmModHoraProduccion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Public scod_OrdTra, sNum_Rollo As String
Public sNum_Secuencia  As Integer
Public vOk As Boolean

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Call Grabar
Case "CANCELAR"
    vOk = False
    Unload Me
End Select
End Sub

Sub Grabar()
On Error GoTo errGrabar
vOk = False

If InStr(MskInicio.Text, "_") Then
    MsgBox "Debe completar Fecha - Hora Inicio", vbCritical
    MskInicio.SetFocus
    Exit Sub
End If
If InStr(MskFin.Text, "_") Then
    MsgBox "Debe completar Fecha - Hora Fin", vbCritical
    MskFin.SetFocus
    Exit Sub
End If

strSQL = "Tjo_Actualiza_Fecha_InicioFin_Tejido '" & scod_OrdTra & "'," & sNum_Secuencia & ",'" & sNum_Rollo & "','" & _
            MskInicio.Text & "','" & Me.MskFin.Text & "'"
ExecuteCommandSQL cCONNECT, strSQL

vOk = True
MsgBox "Cambios realizados con éxito", vbInformation
Unload Me
Exit Sub
errGrabar:
    
    ErrorHandler err, "Grabar"
End Sub

Private Sub MskFin_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    SendKeys "{TAB}"
End If
End Sub

Private Sub MskInicio_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    SendKeys "{TAB}"
End If
End Sub

