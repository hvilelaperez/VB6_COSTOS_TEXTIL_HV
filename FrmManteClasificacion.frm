VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmManteClasificacion 
   Caption         =   "Mantenimiento Clasificacion"
   ClientHeight    =   2385
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7275
   LinkTopic       =   "Form1"
   ScaleHeight     =   2385
   ScaleWidth      =   7275
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2280
      TabIndex        =   7
      Top             =   1800
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmManteClasificacion.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame FraDatos 
      Caption         =   "Datos Cabecera"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   7215
      Begin MSComCtl2.DTPicker DTClasificacion 
         Height          =   280
         Left            =   2160
         TabIndex        =   2
         Top             =   1080
         Width           =   1720
         _ExtentX        =   3043
         _ExtentY        =   503
         _Version        =   393216
         Enabled         =   0   'False
         Format          =   23986177
         CurrentDate     =   38258
      End
      Begin VB.TextBox TxtDescripcion 
         Height          =   285
         Left            =   2160
         TabIndex        =   1
         Top             =   720
         Width           =   4695
      End
      Begin VB.TextBox TxtCorrelativo 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2160
         TabIndex        =   0
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Clasificacion"
         Height          =   195
         Left            =   480
         TabIndex        =   6
         Top             =   1200
         Width           =   1380
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion"
         Height          =   195
         Left            =   480
         TabIndex        =   5
         Top             =   800
         Width           =   840
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Correlativo"
         Height          =   195
         Left            =   480
         TabIndex        =   4
         Top             =   450
         Width           =   750
      End
   End
End
Attribute VB_Name = "FrmManteClasificacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public sAccion As String
Public vOK As Boolean
Public oParent As Object

Private Sub Form_Load()
DTClasificacion.Value = DevuelveCampo("SELECT Fec_Dia_Abierto FROM TG_CONTROL", cCONNECT)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Call Grabar
Case "CANCELAR"
    vOK = False
    Unload Me
End Select
End Sub

Sub Grabar()
On Error GoTo errGrabar
vOK = False
strSQL = "CC_Up_Man_CC_Conf_Cabecera_Clasificacion '" & sAccion & "'," & Val(TxtCorrelativo.Text) & ",'" & TxtDescripcion.Text & "','" & _
                                            DTClasificacion & "'"
ExecuteCommandSQL cCONNECT, strSQL
vOK = True
If sAccion = "I" Then
    oParent.DTFecha.Value = Me.DTClasificacion.Value
End If
Unload Me

Exit Sub
errGrabar:
    vOK = False
    ErrorHandler err, "Grabar"
End Sub
