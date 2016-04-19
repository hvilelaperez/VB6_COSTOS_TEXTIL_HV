VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmModificar_Plantilla_Conceptos_Manufactura 
   Caption         =   "Modificar Plantilla Conceptos Manufactura"
   ClientHeight    =   3240
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5430
   LinkTopic       =   "Form1"
   ScaleHeight     =   3240
   ScaleWidth      =   5430
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1440
      TabIndex        =   3
      Top             =   2400
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmModificar_Plantilla_Conceptos_Manufactura.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos"
      Height          =   1815
      Left            =   1320
      TabIndex        =   0
      Top             =   360
      Width           =   2775
      Begin VB.CheckBox Check2 
         Alignment       =   1  'Right Justify
         Caption         =   "Bonificacion Gratif. Afp"
         Height          =   495
         Left            =   360
         TabIndex        =   2
         Top             =   1080
         Width           =   1935
      End
      Begin VB.CheckBox Check1 
         Alignment       =   1  'Right Justify
         Caption         =   "Considerado Para Costeo MO"
         Height          =   495
         Left            =   360
         TabIndex        =   1
         Top             =   360
         Width           =   1935
      End
   End
End
Attribute VB_Name = "frmModificar_Plantilla_Conceptos_Manufactura"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public oParent As Object
Public strSql As String
Public sTIP_PLANILLA As String
Public sTIP_CONCEPTO As String
Public sCOD_CONCEPTO As String
Public sFLG_CONSIDERADO_PARA_COSTEO_MO_OP As String
Public sFlg_Bonif_Gratificaciones_AFP As String


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    
        Case "ACEPTAR"
            
            Modificar
        
        Case "CANCELAR"
        
            Unload Me
    
    End Select
End Sub

Public Sub Modificar()
On Error GoTo err

If Check1.Value = 1 Then
    sFLG_CONSIDERADO_PARA_COSTEO_MO_OP = "S"
ElseIf Check1.Value = 0 Then
    sFLG_CONSIDERADO_PARA_COSTEO_MO_OP = "N"
End If

If Check2.Value = 1 Then
    sFlg_Bonif_Gratificaciones_AFP = "S"
ElseIf Check2.Value = 0 Then
    sFlg_Bonif_Gratificaciones_AFP = "N"
End If

strSql = "costos_update_plantilla_conceptos_manufactura '" & sTIP_PLANILLA & "','" & _
        sTIP_CONCEPTO & "','" & sCOD_CONCEPTO & "','" & Trim(sFLG_CONSIDERADO_PARA_COSTEO_MO_OP) & "','" & Trim(sFlg_Bonif_Gratificaciones_AFP) & "'"
        
ExecuteCommandSQL cCONNECT, strSql

MsgBox "Operación Se Realizo Con Exito", vbInformation

oParent.Buscar

Unload Me

Exit Sub
err:
    ErrorHandler err, "Modificar"
End Sub

