VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmManteRepuestos_CC 
   Caption         =   "Mantenimiento de Repuestos por Centro Costo Ano-Mes"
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
      TabIndex        =   5
      Top             =   1800
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmManteRepuestos_CC.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame FraDatos 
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
      TabIndex        =   2
      Top             =   0
      Width           =   7215
      Begin VB.TextBox txtdolares 
         Height          =   285
         Left            =   2160
         TabIndex        =   7
         Top             =   1080
         Width           =   2295
      End
      Begin VB.TextBox TxtDes_cc 
         Height          =   315
         Left            =   2760
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   360
         Width           =   3495
      End
      Begin VB.TextBox TxtCod_cc 
         Height          =   315
         Left            =   2160
         TabIndex        =   0
         Top             =   360
         Width           =   615
      End
      Begin VB.TextBox txtsoles 
         Height          =   285
         Left            =   2160
         TabIndex        =   1
         Top             =   720
         Width           =   2295
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Dolares"
         Height          =   195
         Left            =   480
         TabIndex        =   8
         Top             =   1155
         Width           =   540
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Soles"
         Height          =   195
         Left            =   480
         TabIndex        =   4
         Top             =   795
         Width           =   390
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Centro Costos"
         Height          =   195
         Left            =   480
         TabIndex        =   3
         Top             =   450
         Width           =   990
      End
   End
End
Attribute VB_Name = "FrmManteRepuestos_CC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public sAccion As String, sano As String
Public vOK As Boolean, smes As String
Public oParent As Object
Public Codigo As String, Descripcion As String, TipoAdd As String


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
strSQL = "costos_hilanderia_actualiza_REPUESTOS_CENTRO_COSTOS '" & sAccion & "','" & sano & "','" & smes & "','" & Trim(TxtCod_cc.Text) & "','" & txtsoles.Text & "','" & txtdolares.Text & "'"
ExecuteCommandSQL cCONNECT, strSQL
vOK = True
Unload Me

Exit Sub
errGrabar:
    vOK = False
    ErrorHandler err, "Grabar"
End Sub

Private Sub TxtCod_cc_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCAXCC(1)
    
End If
End Sub


Private Sub BUSCAXCC(Opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset
    strSQL = "select  Cod_CenCosto AS Codigo,    Des_CenCosto  AS Descripcion    from cn_centrocostos where ano='" & sano & "'"
    
    Select Case Opcion
    Case 1: strSQL = strSQL & " and Cod_CenCosto like '%" & Trim(TxtCod_cc) & "%'"
    Case 2: strSQL = strSQL & " and Des_CenCosto like '%" & Trim(Me.TxtDes_cc) & "%'"
    End Select
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        .DGridLista.Columns("Codigo").Width = 1000
        .DGridLista.Columns("Descripcion").Width = 5000
        
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount = 1 Then
            Codigo = rstAux!Codigo
            Descripcion = rstAux!Descripcion
        ElseIf rstAux.RecordCount > 1 Then
            .Show vbModal
        End If
        
        If Codigo <> "" Then
            TxtCod_cc = Trim(rstAux!Codigo)
            TxtDes_cc = Trim(rstAux!Descripcion)
        End If
        txtsoles.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Proceso Hilado"
End Sub

Private Sub txtdolares_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   FunctButt1.SetFocus
    
End If
End Sub

Private Sub txtsoles_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   txtdolares.SetFocus
    
End If
End Sub
