VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_Cuadre_Dev_Hil_Tej_Hil 
   Caption         =   "Cuadre Devolución Hilados Tejeduría a Hilandería"
   ClientHeight    =   1665
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6120
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   1665
   ScaleWidth      =   6120
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6135
      Begin VB.TextBox txtMes 
         Height          =   300
         Left            =   3960
         MaxLength       =   2
         TabIndex        =   2
         Top             =   360
         Width           =   855
      End
      Begin VB.TextBox txtAno 
         Height          =   300
         Left            =   1920
         MaxLength       =   4
         TabIndex        =   1
         Top             =   360
         Width           =   816
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   1920
         TabIndex        =   3
         Top             =   840
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"Frm_Cuadre_Dev_Hil_Tej_Hil.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Mes :"
         Height          =   195
         Left            =   3480
         TabIndex        =   5
         Top             =   435
         Width           =   390
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   1320
         TabIndex        =   4
         Top             =   435
         Width           =   330
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   1680
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Cuadre_Dev_Hil_Tej_Hil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Call Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub

Sub Reporte()
On Error GoTo Fin
Dim uu As Object
Dim strSQL1 As String
Dim sRuta_Logo As String
Dim oRs As New Recordset

    If Trim(txtAno.Text) = "" Then
        MsgBox "Debe ingresar el año", vbInformation
        Exit Sub
    End If
    If Trim(txtMes.Text) = "" Then
        MsgBox "Debe ingresar el mes", vbInformation
        Exit Sub
    End If
    
    strSQL1 = "SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sRuta_Logo = DevuelveCampo(strSQL1, cCONNECT)

    strSQL = "COSTOS_CUADRA_DEVOLUCIONES_HILO_TEJEDURIA_A_HILANDERIA '" & Trim(txtAno.Text) & "', '" & Trim(txtMes.Text) & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
Set uu = CreateObject("excel.application")
    uu.Workbooks.Open App.Path & "\RptCuadreDevHilTejHil.xlt"
    uu.Visible = True
    uu.DisplayAlerts = False
    uu.Run "Reporte", sRuta_Logo, oRs, Trim(txtAno.Text), Trim(txtMes.Text)
    Set uu = Nothing
    Exit Sub
    
Fin:
    Set uu = Nothing
    MsgBox err.Description
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
 Select Case KeyAscii
    Case 13
        txtMes.SetFocus
    Case 8, 48 To 57
        ' El 8 es la tecla Backspace (borrar hacia atrás)
    Case Else
        KeyAscii = 0
        Beep
    End Select
End Sub

Private Sub txtMes_KeyPress(KeyAscii As Integer)
 Select Case KeyAscii
    Case 13
        FunctButt1.SetFocus
    Case 8, 48 To 57
        ' El 8 es la tecla Backspace (borrar hacia atrás)
    Case Else
        KeyAscii = 0
        Beep
    End Select
End Sub
