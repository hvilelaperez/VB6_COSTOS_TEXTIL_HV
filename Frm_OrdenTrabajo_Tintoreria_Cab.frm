VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_OrdenTrabajo_Tintoreria_Cab 
   ClientHeight    =   1905
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6450
   LinkTopic       =   "Form1"
   ScaleHeight     =   1905
   ScaleWidth      =   6450
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Txt_NroOT 
      Height          =   375
      Left            =   1080
      TabIndex        =   4
      Top             =   120
      Width           =   1935
   End
   Begin VB.TextBox txtCod_Color 
      Height          =   285
      Left            =   1080
      TabIndex        =   3
      Top             =   960
      Width           =   1125
   End
   Begin VB.TextBox txtDes_Color 
      Height          =   285
      Left            =   2280
      TabIndex        =   2
      Top             =   960
      Width           =   4035
   End
   Begin VB.TextBox txt_desmaquina 
      BackColor       =   &H80000004&
      Height          =   315
      Left            =   2280
      TabIndex        =   1
      Top             =   600
      Width           =   4065
   End
   Begin VB.TextBox txt_codmaquina 
      Height          =   315
      Left            =   1080
      TabIndex        =   0
      Top             =   600
      Width           =   1125
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1920
      TabIndex        =   5
      Top             =   1320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_OrdenTrabajo_Tintoreria_Cab.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label1 
      Caption         =   "Nro OT"
      Height          =   375
      Left            =   0
      TabIndex        =   8
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "Color"
      Height          =   375
      Left            =   0
      TabIndex        =   7
      Top             =   960
      Width           =   855
   End
   Begin VB.Label Label8 
      Caption         =   "Maquina"
      Height          =   375
      Left            =   0
      TabIndex        =   6
      Top             =   600
      Width           =   1215
   End
End
Attribute VB_Name = "Frm_OrdenTrabajo_Tintoreria_Cab"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public lvPlanta As String, lvNew As Boolean
Public Codigo As String
Public Descripcion As String
Private strSQL As String
Dim rstAux As ADODB.Recordset
Dim sErr As String, sTit As String

Private Sub BUSCAMAQUINA(sOpcion As Integer)
On Error GoTo hand
        
    Set frmBusqGeneral.oParent = Me
    strSQL = "Exec Sp_MuestraMaquinaTinto '" & sOpcion & "','" & Trim(txt_codmaquina.Text) & "','" & Trim(txt_desmaquina.Text) & "'"

    
    frmBusqGeneral.SQuery = strSQL
    frmBusqGeneral.CARGAR_DATOS
    frmBusqGeneral.Show 1
    txt_codmaquina.Text = Codigo
    txt_desmaquina.Text = Descripcion
    
    Descripcion = ""
    Codigo = ""
    
Exit Sub
hand:
    ErrorHandler err, "CmdStatus_Click"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case Is = "ACEPTAR"
    
    ACTUALIZAPRIORIDAD
    lvNew = True
    Unload Me
    
Case Is = "CANCELAR"
    lvNew = False
    Unload Me
End Select
End Sub
Private Sub ACTUALIZAPRIORIDAD()
On Error GoTo ErrOtCab

  Dim lvSql As String
  sTit = "Guardar Datos OT Tintorería"
    
  If lvNew Then
    lvSql = "Sp_Graba_CabOtTinto '" & "U" & "','" & Txt_NroOT.Text & "','" & txt_codmaquina.Text & "','" & txtCod_Color.Text & "','" & vusu & "'"
  Else
    lvSql = "Sp_Graba_CabOtTinto '" & "I" & "','" & Txt_NroOT.Text & "','" & txt_codmaquina.Text & "','" & txtCod_Color.Text & "','" & vusu & "'"
  End If
  ExecuteCommandSQL cCONNECT, lvSql
  
Exit Sub
ErrOtCab:
    sErr = err.Description
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub
Private Sub txt_codmaquina_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        'If Me.txt_codmaquina.Text <> "" Then
            BUSCAMAQUINA (1)
        'End If
    End If
End Sub

Private Sub txtCod_Color_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaColor 1
        SendKeys "{TAB}"
    End If
End Sub
Private Sub txtDes_Color_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaColor 2
        SendKeys "{TAB}"
    End If
End Sub

Public Sub BuscaColor(Opcion As Integer)
On Error GoTo Fin
Dim iCol As Long
    
'    Flg_ClientePropio = False
'    txtCod_FamGrupo.TabIndex = 19
'    txtDes_FamGrupo.TabIndex = 20
'    txtCod_Tela_tejeduria.TabIndex = 21
'    txtCod_Tela_tejeduria.Enabled = False
    
    txtCod_Color = Trim(txtCod_Color)
    txtDes_Color = Trim(txtDes_Color)
    strSQL = "SELECT Cod_Color, Des_Color FROM LB_COLOR WHERE "
    
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Color like '%" & txtCod_Color & "%'"
    Case 2: strSQL = strSQL & "Des_Color like '%" & txtDes_Color & "%'"
    End Select
    strSQL = strSQL & " ORDER BY Des_Color"
    
    txtCod_Color = ""
    txtDes_Color = ""
    
    With frmBusGeneral6
        Set .oParent = Me
        .SQuery = strSQL
        .CARGAR_DATOS
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Cod_Color").Caption = "Codigo"
        .DGridLista.Columns("Cod_Color").Width = 900
        .DGridLista.Columns("Des_Color").Caption = "Color"
        .DGridLista.Columns("Des_Color").Width = 4000
        
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            txtCod_Color = Trim(rstAux!Cod_color)
            txtDes_Color = Trim(rstAux!Des_color)
        End If
    End With
    Unload frmBusGeneral6
    Set frmBusGeneral6 = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusGeneral6
    Set frmBusGeneral6 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Color (" & Opcion & ")"
End Sub




