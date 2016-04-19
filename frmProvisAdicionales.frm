VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmProvisAdicionales 
   Caption         =   "Provisiones Adicionales"
   ClientHeight    =   4395
   ClientLeft      =   120
   ClientTop       =   420
   ClientWidth     =   7470
   LinkTopic       =   "Form1"
   ScaleHeight     =   4395
   ScaleWidth      =   7470
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtGlosa 
      Height          =   285
      Left            =   1560
      TabIndex        =   6
      Top             =   3000
      Width           =   5670
   End
   Begin VB.TextBox txtSoles 
      Alignment       =   1  'Right Justify
      Height          =   300
      Left            =   1560
      TabIndex        =   4
      Text            =   "0"
      Top             =   2040
      Width           =   1230
   End
   Begin VB.TextBox txtDolares 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   1560
      TabIndex        =   5
      Text            =   "0"
      Top             =   2490
      Width           =   1230
   End
   Begin VB.TextBox txtDes_Cuenta 
      Height          =   300
      Left            =   2850
      TabIndex        =   14
      Top             =   1560
      Width           =   4365
   End
   Begin VB.TextBox txtCuenta 
      Height          =   285
      Left            =   1560
      TabIndex        =   3
      Top             =   1560
      Width           =   1170
   End
   Begin VB.TextBox Txt_Tipo 
      Height          =   285
      Left            =   1560
      TabIndex        =   2
      Top             =   1080
      Width           =   975
   End
   Begin VB.TextBox Txt_Planilla 
      Height          =   285
      Left            =   2850
      TabIndex        =   11
      Top             =   1080
      Width           =   4455
   End
   Begin VB.TextBox TxtNom_Fabrica 
      Height          =   285
      Left            =   2850
      TabIndex        =   10
      Top             =   120
      Width           =   4425
   End
   Begin VB.TextBox Txtcod_Fabrica 
      Height          =   285
      Left            =   1560
      MaxLength       =   3
      TabIndex        =   0
      Top             =   120
      Width           =   945
   End
   Begin VB.TextBox Txt_Descosto 
      Height          =   285
      Left            =   2850
      TabIndex        =   8
      Top             =   600
      Width           =   4455
   End
   Begin VB.TextBox Txt_Centro 
      Height          =   285
      Left            =   1560
      MaxLength       =   5
      TabIndex        =   1
      Top             =   600
      Width           =   975
   End
   Begin FunctionsButtons.FunctButt acbOkCancel 
      Height          =   525
      Left            =   2520
      TabIndex        =   7
      Top             =   3720
      Width           =   2325
      _ExtentX        =   4101
      _ExtentY        =   926
      Custom          =   "7~0~ACEPTAR~True~True~&Aceptar~0~0~4~~0~True~False~&Aceptar~~1~0~CANCELAR~True~True~Cancelar~0~0~3~~0~False~True~Cancelar~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   500
      ControlSeparator=   80
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      Caption         =   "Glosa"
      Height          =   195
      Left            =   240
      TabIndex        =   18
      Top             =   3060
      Width           =   405
   End
   Begin VB.Label Label6 
      Caption         =   "Importe Dólares"
      Height          =   300
      Left            =   240
      TabIndex        =   17
      Top             =   2535
      Width           =   1125
   End
   Begin VB.Label Label4 
      Caption         =   "Importe Soles"
      Height          =   255
      Left            =   240
      TabIndex        =   16
      Top             =   2085
      Width           =   1065
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Cuenta"
      Height          =   195
      Left            =   240
      TabIndex        =   15
      Top             =   1605
      Width           =   510
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Tipo Planilla"
      Height          =   195
      Left            =   240
      TabIndex        =   13
      Top             =   1080
      Width           =   855
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Fabrica:"
      Height          =   195
      Left            =   240
      TabIndex        =   12
      Top             =   120
      Width           =   570
   End
   Begin VB.Label Label2 
      Caption         =   "Centro De Costo"
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   600
      Width           =   1215
   End
End
Attribute VB_Name = "frmProvisAdicionales"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public bFlg_ConversionMoneda As Boolean
Public codigo As String
Public descripcion As String
Public TipoAdd As String
Public oParent As Object
Public sACCION As String
Public sAno As String
Public speriodo As String
Public sTipo_Provision As String
Dim strSQL  As String
Dim rstAux  As ADODB.Recordset

Private Sub acbOkCancel_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            grabar
        Case "CANCELAR"
            Unload Me
    End Select
End Sub



Private Sub grabar()
On Error GoTo errx
Dim sSQL As String
Dim sFlg_DebeHaber As String
Dim dImporte_Soles As Double
Dim dImporte_dolares As Double
Dim dImporte_Otros As Double

If sACCION <> "D" Then
    If Val(txtSoles.Text) + Val(txtDolares.Text) <= 0 Then
        Aviso "Es obligatorio ingresar Importes en Soles /Dólares", 1
        Exit Sub
    End If
End If

sSQL = "exec COSTOS_MAN_Provisiones_ADICIONALES '$', '$' , '$','$','$','$' ,'$','$','$','$','$','$','$'"

sSQL = VBsprintf(sSQL, sACCION, sAno, speriodo, _
    sTipo_Provision, Txt_Tipo, Txtcod_Fabrica, Txt_Centro, txtCuenta, txtSoles, txtDolares, txtGlosa, vusu, ComputerName())

ExecuteCommandSQL cCONNECT, sSQL


oParent.Buscar
Unload Me

Exit Sub
errx:
    errores err.Number
End Sub




Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    Txt_Centro.SetFocus
End If

End Sub


Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
        If Trim(Me.Txt_Tipo.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        txtCuenta.SetFocus

    End If

End Sub

Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim RS As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.Txt_Tipo = Trim(codigo)
                        Me.Txt_Planilla = Trim(descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set RS = Nothing
                    txtCuenta.SetFocus
    End Select
    codigo = ""
    descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA TIPO PLANILLA"
End Sub




Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Des_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ".."
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = rstAux!cod_fabrica
            TxtNom_Fabrica = rstAux!Nom_Fabrica
            If iRows = 1 And Opcion = 1 And _
            sField = "" Then
                Txtcod_Fabrica.Enabled = False
                TxtNom_Fabrica.Enabled = False
            End If
            'SendKeys "{TAB}"
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub



Private Sub Txt_Centro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 1
    Txt_Tipo.SetFocus
End If
End Sub


Public Sub BuscaCosto(Opcion As String)
On Error GoTo Fin
Dim iCol As Long
    
    Txt_Centro = Trim(Txt_Centro)
    Txt_Descosto = Trim(Txt_Descosto)
    
    'strSQL = "Rh_Muestra_CentroCosto '" & Opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "'"
      strSQL = "Rh_Muestra_CentroCosto '" & Opcion & "','" & Txt_Centro & "','" & Txt_Descosto & "','" & Txtcod_Fabrica & "'"

    Txt_Centro = ""
    Txt_Centro.Tag = ""
    Txt_Descosto = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        .DGridLista.Columns("cod_Cencost").Caption = "Codigo"
        .DGridLista.Columns("cod_Cencost").Width = 1000
        .DGridLista.Columns("descripcion").Caption = "Centro Costo"
        .DGridLista.Columns("descripcion").Width = 5000
          
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txt_Centro = Trim(rstAux!COD_CENCOST)
            Txt_Centro.Tag = Trim(rstAux!COD_CENCOST)
            Txt_Descosto = Trim(rstAux!descripcion)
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
    "Búsqueda de Centro De costo (" & Opcion & ")"
End Sub




Private Sub txtCuenta_GotFocus()
    SelectionText txtCuenta
End Sub

Private Sub txtCuenta_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 40 Then
        txtDes_Cuenta.SetFocus
End If

End Sub

Private Sub txtCuenta_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCuenta.Text) = "" Then
            BUSCA_CUENTACONTABLE 3
        Else
            BUSCA_CUENTACONTABLE 1
        End If
    End If
End Sub


Private Sub BUSCA_CUENTACONTABLE(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT cod_ctacont as 'Código', des_ctacont as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ANO = '" & sAno & "' AND COD_CTACONT like '" & Trim(txtCuenta.Text) & "%' ORDER BY COD_CTACONT "
                
    Case 2, 3:
            strSQL = "SELECT cod_ctacont AS 'Código', " & _
            " des_ctacont as 'Descripción' " & _
            "FROM CN_PLANCONTABLE " & _
            "WHERE ANO = '" & sAno & "' AND des_ctacont  LIKE '%" & Trim(Me.txtDes_Cuenta.Text) _
            & "%' AND TIP_ORDEN = 'D' ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSQL
        .Cargar_Datos
        Set .oParent = Me
        
        .DGridLista.Columns("Código").Caption = "Código"
        .DGridLista.Columns("Descripción").Caption = "Desc. Cuenta"
        
        .DGridLista.Columns("Descripción").Width = 4800
                
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        Else
            codigo = .DGridLista.Value(.DGridLista.Columns("Código").Index)
            descripcion = .DGridLista.Value(.DGridLista.Columns("Descripción").Index)
        End If
            
        
        If .DGridLista.RowCount > 0 And Not .bCancel Then
            txtCuenta = codigo
            txtDes_Cuenta = descripcion
            
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    txtSoles.SetFocus
    Exit Sub
    
errx:
    errores err.Number
End Sub





Private Sub txtDolares_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtGlosa.SetFocus
    End If

End Sub

Private Sub txtGlosa_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        acbOkCancel.SetFocus
    End If

End Sub

Private Sub txtSoles_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtDolares.SetFocus
    End If
End Sub


Private Sub Txt_Planilla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Planilla.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
    End If
    txtCuenta.SetFocus
End Sub


Private Sub Txt_Descosto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BuscaCosto 2
    Txt_Tipo.SetFocus
End If
End Sub


Private Sub txtDes_Cuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_CUENTACONTABLE 3
    End If
End Sub

