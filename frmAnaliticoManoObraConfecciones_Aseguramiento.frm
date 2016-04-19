VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmAnaliticoManoObraConfecciones_Aseguramiento 
   Caption         =   "Analitico MO Confecciones Aseguramiento"
   ClientHeight    =   1716
   ClientLeft      =   48
   ClientTop       =   336
   ClientWidth     =   3744
   LinkTopic       =   "Form1"
   ScaleHeight     =   1716
   ScaleWidth      =   3744
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   972
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   3492
      Begin VB.TextBox txtmes 
         Height          =   300
         Left            =   2520
         TabIndex        =   2
         Top             =   360
         Width           =   495
      End
      Begin VB.TextBox txtAnhioSem 
         Height          =   300
         Left            =   840
         TabIndex        =   1
         Top             =   360
         Width           =   816
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Mes :"
         Height          =   192
         Left            =   1920
         TabIndex        =   4
         Top             =   432
         Width           =   396
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   192
         Left            =   240
         TabIndex        =   3
         Top             =   432
         Width           =   336
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   516
      Left            =   600
      TabIndex        =   5
      Top             =   1080
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   910
      Custom          =   $"frmAnaliticoManoObraConfecciones_Aseguramiento.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   1200
      _cx             =   677
      _cy             =   677
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmAnaliticoManoObraConfecciones_Aseguramiento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Me.txtAnhioSem = Year(Date)
    Me.txtmes = Format(Month(Date), "00")
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
   Reporte
Case "CANCELAR"
    Unload Me
End Select
End Sub

Private Sub txtAnhioSem_GotFocus()
    SelectionText Me.txtAnhioSem
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    SendKeys "{TAB}"
  End If
End Sub

Private Sub txtmes_GotFocus()
    SelectionText Me.txtmes
End Sub

Private Sub txtmes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    txtmes = Format(Me.txtmes, "00")
    SendKeys "{TAB}"
  End If
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
 

    Set oo = CreateObject("excel.application")

    oo.Workbooks.Open vRuta & "\RptAnalManoObraConfeccAseguramiento.xlt"

    oo.Visible = True
    oo.DisplayAlerts = False
    
           oo.Run "reporte", Me.txtAnhioSem, Me.txtmes, vemp, cCONNECT
    
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub


