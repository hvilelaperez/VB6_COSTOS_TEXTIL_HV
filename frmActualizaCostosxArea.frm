VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmActualizaCostosxArea 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   2400
   ClientLeft      =   3495
   ClientTop       =   2385
   ClientWidth     =   3300
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2400
   ScaleWidth      =   3300
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtDes 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1680
      TabIndex        =   1
      Top             =   120
      Width           =   1335
   End
   Begin VB.TextBox txtCod 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1080
      MaxLength       =   3
      TabIndex        =   0
      Top             =   120
      Width           =   510
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   360
      TabIndex        =   4
      Top             =   1560
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmActualizaCostosxArea.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.TextBox txtDolares 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1680
      TabIndex        =   3
      Text            =   "0"
      Top             =   840
      Width           =   975
   End
   Begin VB.TextBox txtSoles 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1680
      TabIndex        =   2
      Text            =   "0"
      Top             =   480
      Width           =   975
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Concepto  :"
      Height          =   195
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   825
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Importe Dolares :"
      Height          =   195
      Left            =   120
      TabIndex        =   6
      Top             =   840
      Width           =   1200
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Importe Soles  :"
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   480
      Width           =   1095
   End
End
Attribute VB_Name = "frmActualizaCostosxArea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public lvCodAreaCostos As String, lvAno As String, lvMes As String, lvNew As Boolean
Public Codigo As String
Public Descripcion As String



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case Is = "ACEPTAR"
    
    If txtCod = "" Then
      MsgBox "INGRESE UN CONCEPTO", vbInformation, "AVISO"
      txtCod = ""
      txtDes = ""
      txtCod.SetFocus
      Exit Sub
    End If
    
    If gfVerificar_ExisteRegistroTabla("Costos_Conceptos", "cod_concepto='" & txtCod & "'", cCONNECT) = eNoExiste Then
      MsgBox "ESTA AREA NO EXISTE", vbInformation, "AVISO"
      txtCod = ""
      txtDes = ""
      txtCod.SetFocus
      Exit Sub
    End If
    
    ACTUALIZAPRIORIDAD
    lvNew = True
    Unload Me
    
Case Is = "CANCELAR"
    lvNew = False
    Unload Me
End Select
End Sub

Private Sub txtSoles_GotFocus()
  SendKeys "{home}+{end}"
End Sub

Private Sub txtSoles_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then txtDolares.SetFocus
  Call SoloNumeros(txtSoles, KeyAscii, True, 2, 9)
End Sub

Private Sub txtDolares_GotFocus()
SendKeys "{home}+{end}"
End Sub

Private Sub txtDolares_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then FunctButt1.SetFocus
  Call SoloNumeros(txtDolares, KeyAscii, True, 2, 9)
End Sub

Private Sub ACTUALIZAPRIORIDAD()
  Dim lvSql As String
  If lvNew Then
    lvSql = "co_registro_costos_x_area '" & "I" & "','" & lvCodAreaCostos & "','" & lvAno & "','" & lvMes & "','" & txtCod & "'," & IIf(txtSoles = "", 0, txtSoles) & "," & IIf(txtDolares = "", 0, txtDolares)
  Else
    lvSql = "co_registro_costos_x_area '" & "U" & "','" & lvCodAreaCostos & "','" & lvAno & "','" & lvMes & "','" & txtCod & "'," & IIf(txtSoles = "", 0, txtSoles) & "," & IIf(txtDolares = "", 0, txtDolares)
  End If
  ExecuteCommandSQL cCONNECT, lvSql
End Sub

Private Sub txtCod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
      If Trim(txtCod.Text) <> "" Then
          BUSCACONCEPTO (1)
      Else
          BUSCACONCEPTO (2)
      End If
  End If
End Sub

Private Sub txtDes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then BUSCACONCEPTO (2)
End Sub

Public Sub BUSCACONCEPTO(tipo As Integer)
Dim strSQL As String
    Select Case tipo
        Case 1:
                    strSQL = "SELECT Descripcion FROM Costos_Conceptos where cod_concepto ='" & Trim(txtCod.Text) & "'"
                    txtDes.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    oTipo.SQuery = "co_Registro_Costos_Conceptos 'C'"
                    oTipo.CARGAR_DATOS
                    oTipo.DGridLista.Columns("cod_concepto").Width = 700
                    oTipo.DGridLista.Columns("Descripcion").Width = 4170
                    oTipo.DGridLista.Columns("flg_no_modificable").Visible = False
                    oTipo.lvSW = False
                    oTipo.Show 1
                    If Codigo <> "" Then
                         txtCod.Text = Trim(Codigo)
                         txtDes.Text = Trim(Descripcion)
                         Codigo = "": Descripcion = ""
                         txtSoles.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    
End Sub

