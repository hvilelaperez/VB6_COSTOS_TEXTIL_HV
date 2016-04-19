VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmModValorizacionMatPrimaTelCru 
   Caption         =   "Valorizar Mat. Prima Tela Cruda - Confecciones"
   ClientHeight    =   4305
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7995
   LinkTopic       =   "Form1"
   ScaleHeight     =   4305
   ScaleWidth      =   7995
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2760
      TabIndex        =   11
      Top             =   3720
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmModValorizacionMatPrimaTelCru.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame2 
      Height          =   615
      Left            =   1800
      TabIndex        =   18
      Top             =   3000
      Width           =   4335
      Begin VB.TextBox TxtImporte 
         Height          =   285
         Left            =   2880
         TabIndex        =   10
         Top             =   210
         Width           =   1095
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Imp. Mat. Prima Dolares"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   19
         Top             =   240
         Width           =   2040
      End
   End
   Begin VB.Frame Frame1 
      Enabled         =   0   'False
      Height          =   2940
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   7935
      Begin VB.TextBox TxtProveedor 
         Height          =   285
         Left            =   1560
         TabIndex        =   4
         Top             =   1320
         Width           =   4575
      End
      Begin VB.TextBox TxtOrd_Comp 
         Height          =   285
         Left            =   1560
         TabIndex        =   3
         Top             =   960
         Width           =   1695
      End
      Begin VB.TextBox TxtSecuencia 
         Height          =   285
         Left            =   4800
         TabIndex        =   2
         Top             =   600
         Width           =   855
      End
      Begin VB.TextBox TxtNum_movStk 
         Height          =   285
         Left            =   1560
         TabIndex        =   1
         Top             =   600
         Width           =   1215
      End
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   4095
      End
      Begin VB.TextBox TxtTalla 
         Height          =   285
         Left            =   1560
         TabIndex        =   9
         Top             =   2400
         Width           =   1095
      End
      Begin VB.TextBox TxtDes_Comb 
         Height          =   285
         Left            =   3000
         TabIndex        =   8
         Top             =   2040
         Width           =   4575
      End
      Begin VB.TextBox TxtComb 
         Height          =   285
         Left            =   1560
         TabIndex        =   7
         Top             =   2040
         Width           =   1335
      End
      Begin VB.TextBox TxtDes_Tela 
         Height          =   285
         Left            =   3000
         TabIndex        =   6
         Top             =   1680
         Width           =   4575
      End
      Begin VB.TextBox TxtTela 
         Height          =   285
         Left            =   1560
         TabIndex        =   5
         Top             =   1680
         Width           =   1335
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Proveedor"
         Height          =   195
         Left            =   360
         TabIndex        =   22
         Top             =   1440
         Width           =   735
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Orden Compra"
         Height          =   195
         Left            =   360
         TabIndex        =   21
         Top             =   1000
         Width           =   1020
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Num. Secuencia"
         Height          =   195
         Left            =   3240
         TabIndex        =   20
         Top             =   680
         Width           =   1185
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Num. Mov."
         Height          =   195
         Left            =   360
         TabIndex        =   17
         Top             =   680
         Width           =   780
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Talla"
         Height          =   195
         Left            =   360
         TabIndex        =   16
         Top             =   2520
         Width           =   345
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Combinacion"
         Height          =   195
         Left            =   360
         TabIndex        =   15
         Top             =   2160
         Width           =   915
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Tela"
         Height          =   195
         Left            =   360
         TabIndex        =   14
         Top             =   1800
         Width           =   315
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
         Height          =   195
         Left            =   360
         TabIndex        =   13
         Top             =   360
         Width           =   615
      End
   End
End
Attribute VB_Name = "FrmModValorizacionMatPrimaTelCru"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Call Modificar
Case "CANCELAR"
    Unload Me
End Select
End Sub

Private Sub TxtImporte_GotFocus()
SelectionText TxtImporte
End Sub

Private Sub TxtImporte_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
Else
    Call SoloNumeros(TxtImporte, KeyAscii, True, 2)
End If
End Sub

Sub Modificar()
On Error GoTo err
strSQL = "costos_valoriza_mat_prima_cruda_confecciones '" & Mid(cboAlmacen.Text, 1, 2) & "','" & _
        TxtNUm_MovStk.Text & "','" & TxtSecuencia.Text & "'," & Val(TxtImporte.Text)
        
ExecuteCommandSQL cCONNECT, strSQL
MsgBox "Operación realizada con éxito", vbInformation
Unload Me
Exit Sub
err:
    ErrorHandler err, "Modificar"
End Sub

Sub FillAlmacen()
Dim rstAux As ADODB.Recordset, strSQL As String
    
    strSQL = "LG_MUESTRA_ALMACENES_TELA_CRUDA "
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    cboAlmacen.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            cboAlmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
            .MoveNext
        Loop
        .Close
    End With
    If cboAlmacen.ListCount > 0 Then cboAlmacen.ListIndex = 0
    Set rstAux = Nothing
End Sub

