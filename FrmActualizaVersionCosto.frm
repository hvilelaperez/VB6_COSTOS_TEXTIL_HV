VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmActualizaVersionCosto 
   Caption         =   "Actualiza Versión de Costeo en PO's"
   ClientHeight    =   1380
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   1380
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   593
      TabIndex        =   0
      Top             =   83
      Width           =   3495
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   480
         TabIndex        =   1
         Top             =   360
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmActualizaVersionCosto.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   4320
      Top             =   480
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmActualizaVersionCosto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public CODIGO As String
Public DESCRIPCION As String
Public tipoAdd As String
Dim strSQL As String, lvCod_Area As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo hand
 
Select Case ActionName

Case "ACEPTAR"
   
      strSQL = "costos_actualiza_masivamente_versiones_costeo"
      VB.Screen.MousePointer = vbHourglass
      ExecuteCommandSQL cCONNECT, strSQL
      VB.Screen.MousePointer = vbDefault
      MsgBox "El Porceso concluyo Satisfactoriamente", vbInformation, "AVISO"

Case "SALIR"
Unload Me
End Select
 
Exit Sub
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub
