VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEnvioSegundasaPreSaldos 
   Caption         =   "Envio de Segundas a Pre Saldos"
   ClientHeight    =   2025
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4800
   LinkTopic       =   "Form1"
   ScaleHeight     =   2025
   ScaleWidth      =   4800
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1080
      TabIndex        =   3
      Top             =   1440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmEnvioSegundasaPreSaldos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4455
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   2520
         TabIndex        =   1
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Format          =   23855105
         CurrentDate     =   38211
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Mov. Stock"
         Height          =   195
         Left            =   480
         TabIndex        =   2
         Top             =   435
         Width           =   1320
      End
   End
End
Attribute VB_Name = "frmEnvioSegundasaPreSaldos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public correlativo As String


Private Sub Form_Load()
DTPicker1 = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        If MsgBox("Esta Seguro de Procesar", vbYesNo + vbInformation, "IMPORTANTE") = vbYes Then
            EnvioSegundasaPreSaldos
        End If
    Case "CANCELAR"
            Unload Me
End Select
End Sub


Private Sub EnvioSegundasaPreSaldos()
On Error GoTo errx:
Dim sSQL As String
Dim mRS As ADODB.Recordset

sSQL = "EXEC CC_Envio_Segundas_a_Pre_Saldos '$', '$', '$', '$'"

sSQL = VBsprintf(sSQL, correlativo, DTPicker1.Value, vusu, ComputerName())
  
ExecuteCommandSQL cCONNECT, sSQL

MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"

Unload Me

Exit Sub
errx:
    MsgBox err.Description, vbCritical
End Sub
