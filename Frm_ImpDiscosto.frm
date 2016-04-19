VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_ImpDiscosto 
   Caption         =   "Imprimir"
   ClientHeight    =   1980
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   3690
   LinkTopic       =   "Form1"
   ScaleHeight     =   1980
   ScaleWidth      =   3690
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1965
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   3675
      Begin VB.OptionButton optReservado 
         Caption         =   "Reservados"
         Height          =   255
         Left            =   1200
         TabIndex        =   3
         Top             =   600
         Width           =   1245
      End
      Begin VB.OptionButton optDisponibles 
         Caption         =   "Disponibles"
         Height          =   255
         Left            =   1200
         TabIndex        =   2
         Top             =   930
         Width           =   1425
      End
      Begin VB.OptionButton optTodos 
         Caption         =   "Todos"
         Height          =   255
         Left            =   1200
         TabIndex        =   1
         Top             =   300
         Value           =   -1  'True
         Width           =   1215
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   450
         TabIndex        =   4
         Top             =   1335
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"Frm_ImpDiscosto.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
End
Attribute VB_Name = "Frm_ImpDiscosto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strCodFib As String
Public strFechaIni As String
Public strFechaFin As String
Dim strOpcion As String

Sub IMPRIMIR()
On Error GoTo ErrorImpresion
Dim oo As Object, Rs As Recordset, lvRuta As String, strSQL As String, strValOpc As String

Set Rs = New ADODB.Recordset

strSQL = "HILADO_2004..stockdiarioshilados 'X','" & vusu & "','" & strCodFib & "'," & strFechaIni & "," & strFechaFin & ", '" & strOpcion & "'"

Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

    If Rs.RecordCount = 0 Then Exit Sub
    
    Select Case strOpcion
        Case "0"
            strValOpc = "Todos"
        Case "1"
            strValOpc = "Reservado"
        Case "2"
            strValOpc = "Disponible"
    End Select

    VB.Screen.MousePointer = vbHourglass
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Stock_Hilado.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Rs, lvRuta, strValOpc
    Set oo = Nothing
    VB.Screen.MousePointer = 0
      
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Stock de Hilados " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub Form_Load()
    optTodos.Value = True
    strOpcion = 0
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "ACEPTAR"
        IMPRIMIR
    Case "CANCELAR"
        Unload Me
    End Select
End Sub

Private Sub optDisponibles_Click()
    strOpcion = 2
    optTodos.Value = False
    optReservado.Value = False
End Sub

Private Sub optDisponibless_Click()

End Sub

Private Sub optReservado_Click()
    strOpcion = 1
    optTodos.Value = False
    optDisponibles.Value = False
End Sub

Private Sub opttodos_Click()
    strOpcion = 0
    optReservado.Value = False
    optDisponibles.Value = False
End Sub

