VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmMantRegCostoTelADD 
   ClientHeight    =   2220
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6705
   LinkTopic       =   "Form1"
   ScaleHeight     =   2220
   ScaleWidth      =   6705
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   6495
      Begin VB.TextBox txtImporte 
         Height          =   285
         Left            =   1920
         TabIndex        =   2
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox TxtCod_Linea 
         Height          =   315
         Left            =   1920
         TabIndex        =   0
         Top             =   360
         Width           =   615
      End
      Begin VB.TextBox TxtDes_Linea 
         Height          =   315
         Left            =   2520
         TabIndex        =   1
         Top             =   360
         Width           =   3495
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Linea Telefonica:"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   450
         Width           =   1230
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Importe:"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   795
         Width           =   570
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2040
      TabIndex        =   3
      Top             =   1560
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmMantRegCostoTelADD.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmMantRegCostoTelADD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
Public Codigo As String
Public Descripcion As String
Public sAno As String
Public sMes As String
Public sAccion As String
Private Sub BUSCA_LINEA_TELEFONICA(opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset
    strSQL = "select  cod_linea_telefonica AS Codigo, Numero_Linea_Telefonica as Numero,Descripcion from linea_telefonica where "
    
    Select Case opcion
    Case 1: strSQL = strSQL & " cod_linea_telefonica like '%" & Trim(TxtCod_Linea) & "%'"
    Case 2: strSQL = strSQL & "  Descripcion like '%" & Trim(Me.TxtDes_Linea) & "%'"
    End Select
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .DGridLista.Columns("Codigo").Width = 1000
        .DGridLista.Columns("Numero").Width = 2000
        .DGridLista.Columns("Descripcion").Width = 4000
        
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount = 1 Then
            Codigo = rstAux!Codigo
            Descripcion = rstAux!Descripcion
        ElseIf rstAux.RecordCount > 1 Then
            .Show vbModal
        End If
        
        If Codigo <> "" Then
            TxtCod_Linea = Trim(rstAux!Codigo)
            TxtDes_Linea = Trim(rstAux!Descripcion)
            TxtImporte.SetFocus
        End If
        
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
    "Búsqueda de Linea Telefonica"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
 Grabar
Case "CANCELAR"
    Unload Me
End Select
End Sub

Private Sub TxtCod_Linea_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCA_LINEA_TELEFONICA(1)
End If
End Sub

Private Sub TxtDes_Linea_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCA_LINEA_TELEFONICA(2)
End If
End Sub


Private Sub txtImporte_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    FunctButt1.SetFocus
    
Else
   
   Call SoloNumeros(TxtImporte, KeyAscii, True, 2)
End If
End Sub


Sub Grabar()
On Error GoTo errGrabar

strSQL = "exec up_man_registro_costo_telefonia '" & sAccion & "','" & sAno & "','" & sMes & "','" & TxtCod_Linea.Text & "','" & TxtImporte.Text & "'"
ExecuteSQL cCONNECT, strSQL
MsgBox ("se registro correctamente")
Unload Me
Exit Sub
errGrabar:
        MsgBox err.Description, vbCritical, "Grabar"
End Sub
