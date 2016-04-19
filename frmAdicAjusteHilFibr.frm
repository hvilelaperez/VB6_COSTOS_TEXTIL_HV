VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmAdicAjusteHilFibr 
   Caption         =   "Adicionar - Modificar"
   ClientHeight    =   3810
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8520
   LinkTopic       =   "Form1"
   ScaleHeight     =   3810
   ScaleWidth      =   8520
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   2040
      TabIndex        =   15
      Top             =   2880
      Width           =   4215
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   960
         TabIndex        =   7
         Top             =   240
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmAdicAjusteHilFibr.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame Frame3 
      Height          =   2775
      Left            =   120
      TabIndex        =   8
      Top             =   0
      Width           =   8295
      Begin VB.TextBox txtDolares 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2040
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   6
         Top             =   2280
         Width           =   1005
      End
      Begin VB.TextBox txtMes 
         Enabled         =   0   'False
         Height          =   285
         Left            =   4080
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   720
         Width           =   645
      End
      Begin VB.TextBox txtCodHilado 
         Height          =   285
         Left            =   2040
         TabIndex        =   2
         Top             =   1200
         Width           =   1245
      End
      Begin VB.TextBox txtDesHilado 
         Height          =   285
         Left            =   3360
         TabIndex        =   3
         Top             =   1200
         Width           =   4350
      End
      Begin VB.TextBox txtAno 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2040
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   0
         Top             =   720
         Width           =   1035
      End
      Begin VB.TextBox txtKilos 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2040
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   4
         Top             =   1560
         Width           =   1005
      End
      Begin VB.TextBox txtSoles 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2040
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         Top             =   1920
         Width           =   1005
      End
      Begin VB.Label Label2 
         Caption         =   "Dolares :"
         Height          =   255
         Left            =   720
         TabIndex        =   14
         Top             =   2280
         Width           =   855
      End
      Begin VB.Label Label4 
         Caption         =   "Mes :"
         Height          =   225
         Left            =   3360
         TabIndex        =   13
         Top             =   720
         Width           =   720
      End
      Begin VB.Label Label3 
         Caption         =   "Hilado :"
         Height          =   255
         Left            =   720
         TabIndex        =   12
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Año :"
         Height          =   225
         Left            =   720
         TabIndex        =   11
         Top             =   720
         Width           =   720
      End
      Begin VB.Label Label5 
         Caption         =   "Kilos :"
         Height          =   255
         Left            =   720
         TabIndex        =   10
         Top             =   1560
         Width           =   855
      End
      Begin VB.Label Label6 
         Caption         =   "Soles :"
         Height          =   255
         Left            =   720
         TabIndex        =   9
         Top             =   1920
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmAdicAjusteHilFibr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSQL As String
Public opcion As String
Public codigo As String

Public descripcion As String
Public i As Integer
Dim valor As String


Sub cargarDatos()
If opcion = "adicionar" Then
    txtAno.Enabled = True
    txtMes.Enabled = True
    txtCodHilado.Enabled = True
    txtDesHilado.Enabled = True
    txtKilos.Enabled = True
    txtSoles.Enabled = True
    txtDolares.Enabled = True
    
ElseIf opcion = "modificar" Then

    txtAno.Enabled = False
    txtMes.Enabled = False
    txtCodHilado.Enabled = False
    txtDesHilado.Enabled = False
    txtKilos.Enabled = True
    txtSoles.Enabled = True
    txtDolares.Enabled = True
    txtDesHilado.Text = DevuelveCampo("SELECT descripcion FROM hi_hilados WHERE Cod_Hilado='" & txtCodHilado.Text & "'", cCONNECT)
End If
End Sub





Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
    
If opcion = "adicionar" Then

If txtAno.Text = "" Then
MsgBox "Ingrese el Año ", vbExclamation, "mensaje"
txtAno.SetFocus
Exit Sub
End If

If txtMes.Text = "" Then
MsgBox "Ingrese el Mes ", vbExclamation, "mensaje"
txtMes.SetFocus
Exit Sub
End If

If txtCodHilado.Text = "" Then
MsgBox "Ingrese el Hilado ", vbExclamation, "mensaje"
txtCodHilado.SetFocus
Exit Sub
End If

If txtKilos.Text = "" Then
MsgBox "Ingrese los Kilos ", vbExclamation, "mensaje"
txtKilos.SetFocus
Exit Sub
End If

If txtSoles.Text = "" Then
MsgBox "Ingrese los Soles ", vbExclamation, "mensaje"
txtSoles.SetFocus
Exit Sub
End If

If txtDolares.Text = "" Then
MsgBox "Ingrese los Dolares ", vbExclamation, "mensaje"
txtDolares.SetFocus
Exit Sub
End If

End If


If opcion = "modificar" Then

If txtKilos.Text = "" Then
MsgBox "Ingrese los Kilos ", vbExclamation, "mensaje"
txtKilos.SetFocus
Exit Sub
End If

If txtSoles.Text = "" Then
MsgBox "Ingrese los Soles ", vbExclamation, "mensaje"
txtSoles.SetFocus
Exit Sub
End If

If txtDolares.Text = "" Then
MsgBox "Ingrese los Dolares ", vbExclamation, "mensaje"
txtDolares.SetFocus
Exit Sub
End If


End If

    valor = MsgBox("¿Esta usted seguro de realizar la transaccion?", vbInformation + vbYesNo, "Mensaje")
     If valor = vbYes Then
        grabar
        Unload Me
     End If
     
Case "SALIR"
    Unload Me
End Select
End Sub



Sub limpiar()

End Sub


Sub grabar()
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim valor As String
    Screen.MousePointer = vbHourglass
    
    
    If opcion = "adicionar" Then
   
        strSQL = "EXEC HI_MAN_COSTOS_AJUSTE_HILANDERIA_FIBRA_TENIDO_CABECERA 'I','" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "','" & Trim(txtCodHilado.Text) & "'," & CDbl(txtKilos.Text) & "," & CDbl(txtSoles.Text) & "," & CDbl(txtDolares.Text) & ""


    ElseIf opcion = "modificar" Then
    
   
        strSQL = "EXEC HI_MAN_COSTOS_AJUSTE_HILANDERIA_FIBRA_TENIDO_CABECERA 'U','" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "','" & Trim(txtCodHilado.Text) & "'," & CDbl(txtKilos.Text) & "," & CDbl(txtSoles.Text) & "," & CDbl(txtDolares.Text) & ""

   End If
    
    ExecuteSQL cCONNECT, strSQL

    
    Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
  Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler err, "Salvar_Datos"
End Sub




Private Sub txtAno_GotFocus()
SelectionText txtAno
End Sub


Private Sub txtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtMes.SetFocus
End If
End Sub

Private Sub txtCodHilado_GotFocus()
SelectionText txtCodHilado
End Sub

Private Sub txtCodHilado_KeyPress(KeyAscii As Integer)
 If KeyAscii = vbKeyReturn And txtCodHilado = "" Then
        If RTrim(txtCodHilado.Text) = "" Then
            BUSCA_HILADO 4
        Else
            BUSCA_HILADO 1
        End If
        txtKilos.SetFocus
    End If

End Sub



Private Sub BUSCA_HILADO(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT cod_hilado as codigo, descripcion as descripcion FROM HI_HILADOS " & _
                 "WHERE cod_hilado  like '" & Trim(txtCodHilado.Text) & "%' ORDER BY cod_hilado "
                
    Case 2, 3:
            strSQL = "SELECT cod_hilado AS codigo, " & _
            " Descripcion as descripcion " & _
            "FROM HI_HILADOS  " & _
            "WHERE Descripcion LIKE '%" & Trim(Me.txtDesHilado.Text) _
            & "%' ORDER BY Descripcion"
            
    Case 4:
             strSQL = "SELECT cod_hilado as codigo, descripcion as descripcion FROM dbo.HI_HILADOS ORDER BY 1"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Aspecto"
        .sQuery = strSQL
        .Cargar_Datos
        Set .oParent = Me
        
        .DGridLista.Columns("codigo").Caption = "Código"
        .DGridLista.Columns("descripcion").Caption = "Descripcion"
        
        .DGridLista.Columns("descripcion").Width = 4800
                
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        Else
            codigo = .DGridLista.Value(.DGridLista.Columns("Codigo").Index)
            descripcion = .DGridLista.Value(.DGridLista.Columns("Descripcion").Index)
        End If
            
        
        If .DGridLista.RowCount > 0 And Not .bCancel Then
            txtCodHilado = codigo
            txtDesHilado = descripcion
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub



Private Sub txtDesHilado_GotFocus()
SelectionText txtDesHilado
End Sub

Private Sub txtDesHilado_KeyPress(KeyAscii As Integer)
 If KeyAscii = vbKeyReturn And txtDesHilado <> "" Then
        BUSCA_HILADO 3
        txtKilos.SetFocus
 End If
End Sub


Private Sub txtDolares_GotFocus()
SelectionText txtDolares
End Sub

Private Sub txtDolares_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
FunctButt2.SetFocus
End If
SoloNumeros txtDolares, KeyAscii, True, 2
End Sub

Private Sub txtKilos_GotFocus()
SelectionText txtKilos
End Sub

Private Sub txtKilos_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtSoles.SetFocus
End If
SoloNumeros txtKilos, KeyAscii, True, 2
End Sub

Private Sub txtMes_GotFocus()
SelectionText txtMes
End Sub


Private Sub txtMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtCodHilado.SetFocus
End If
End Sub

Private Sub txtSoles_GotFocus()
SelectionText txtSoles
End Sub

Private Sub txtSoles_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtDolares.SetFocus
End If
SoloNumeros txtSoles, KeyAscii, True, 2
End Sub
