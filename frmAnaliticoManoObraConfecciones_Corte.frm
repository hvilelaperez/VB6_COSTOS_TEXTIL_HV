VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmAnaliticoManoObraConfecciones_Corte 
   Caption         =   "Analitico Mano de Obra Confecciones "
   ClientHeight    =   1920
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4500
   LinkTopic       =   "Form1"
   ScaleHeight     =   1920
   ScaleWidth      =   4500
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   972
      Left            =   480
      TabIndex        =   0
      Top             =   120
      Width           =   3492
      Begin VB.TextBox txtmes 
         Height          =   300
         Left            =   2316
         TabIndex        =   2
         Top             =   360
         Width           =   495
      End
      Begin VB.TextBox txtAnhioSem 
         Height          =   300
         Left            =   720
         TabIndex        =   1
         Top             =   360
         Width           =   816
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Mes :"
         Height          =   192
         Left            =   1788
         TabIndex        =   5
         Top             =   432
         Width           =   396
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   192
         Left            =   240
         TabIndex        =   4
         Top             =   432
         Width           =   336
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   50
      TabIndex        =   3
      Top             =   1200
      Width           =   4350
      _ExtentX        =   7673
      _ExtentY        =   900
      Custom          =   $"frmAnaliticoManoObraConfecciones_Corte.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   490
      ControlSeparator=   50
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   1680
      _cx             =   677
      _cy             =   677
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmAnaliticoManoObraConfecciones_Corte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Me.txtAnhioSem = Year(Date)
    Me.TxtMes = Format(Month(Date), "00")
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
   Reporte
Case "IMPRETI"
   Reporte2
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
    SelectionText Me.TxtMes
End Sub

Private Sub txtmes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    TxtMes = Format(Me.TxtMes, "00")
    SendKeys "{TAB}"
  End If
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
 

    Set oo = CreateObject("excel.application")

    oo.Workbooks.Open vRuta & "\RptAnalManoObraConfeccCorte.XLT"

    oo.Visible = True
    oo.displayalerts = False
    
           oo.Run "reporte", Me.txtAnhioSem, Me.TxtMes, vemp, cCONNECT
    
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Sub Reporte2()
On Error GoTo ErrorImpresion
Dim oo As Object
 
    Set oo = CreateObject("excel.application")

    oo.Workbooks.Open vRuta & "\RptAnalManoObraConfeccCorte_RevisionTiempos.XLT"

    oo.Visible = True
    oo.displayalerts = False
    
           oo.Run "reporte", Me.txtAnhioSem, Me.TxtMes, vemp, cCONNECT
    
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub
