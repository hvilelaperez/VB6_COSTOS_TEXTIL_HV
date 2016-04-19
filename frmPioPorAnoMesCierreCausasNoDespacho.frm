VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form frmPioPorAnoMesCierreCausasNoDespacho 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Causas de no despacho"
   ClientHeight    =   4635
   ClientLeft      =   -15
   ClientTop       =   270
   ClientWidth     =   9450
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4635
   ScaleWidth      =   9450
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtCodCliente 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   990
      TabIndex        =   16
      Top             =   30
      Width           =   855
   End
   Begin VB.CommandButton cmdVerMotivo 
      Caption         =   "Ver motivo"
      Height          =   285
      Left            =   6240
      TabIndex        =   14
      Top             =   3390
      Width           =   1185
   End
   Begin VB.TextBox txtDesMotivo 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2400
      TabIndex        =   13
      Top             =   3390
      Width           =   3735
   End
   Begin VB.TextBox txtCodMotivo 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1500
      TabIndex        =   10
      Top             =   3390
      Width           =   855
   End
   Begin VB.TextBox txtCantPrendas 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1500
      TabIndex        =   9
      Top             =   3690
      Width           =   885
   End
   Begin GridEX20.GridEX GEXMotivo 
      Height          =   2205
      Left            =   60
      TabIndex        =   8
      Top             =   1050
      Width           =   9255
      _ExtentX        =   16325
      _ExtentY        =   3889
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmPioPorAnoMesCierreCausasNoDespacho.frx":0000
      Column(2)       =   "frmPioPorAnoMesCierreCausasNoDespacho.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmPioPorAnoMesCierreCausasNoDespacho.frx":016C
      FormatStyle(2)  =   "frmPioPorAnoMesCierreCausasNoDespacho.frx":02A4
      FormatStyle(3)  =   "frmPioPorAnoMesCierreCausasNoDespacho.frx":0354
      FormatStyle(4)  =   "frmPioPorAnoMesCierreCausasNoDespacho.frx":0408
      FormatStyle(5)  =   "frmPioPorAnoMesCierreCausasNoDespacho.frx":04E0
      FormatStyle(6)  =   "frmPioPorAnoMesCierreCausasNoDespacho.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmPioPorAnoMesCierreCausasNoDespacho.frx":0678
   End
   Begin VB.TextBox txtLote 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6090
      TabIndex        =   7
      Top             =   630
      Width           =   3225
   End
   Begin VB.TextBox txtEstilo 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   990
      TabIndex        =   5
      Top             =   630
      Width           =   4635
   End
   Begin VB.TextBox txtPO 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   990
      TabIndex        =   4
      Top             =   330
      Width           =   4635
   End
   Begin VB.TextBox txtCliente 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1890
      TabIndex        =   3
      Top             =   30
      Width           =   4635
   End
   Begin Mantenimientos.MantFunc MantFunctCausasDeNoDespacho 
      Height          =   540
      Left            =   5670
      TabIndex        =   15
      Top             =   3960
      Width           =   3630
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmPioPorAnoMesCierreCausasNoDespacho.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin VB.Label Label6 
      Caption         =   "Motivo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   12
      Top             =   3420
      Width           =   915
   End
   Begin VB.Label Label5 
      Caption         =   "Cant. de prendas"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   11
      Top             =   3690
      Width           =   1275
   End
   Begin VB.Label Label4 
      Caption         =   "Lote"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   5730
      TabIndex        =   6
      Top             =   690
      Width           =   345
   End
   Begin VB.Label Label3 
      Caption         =   "Estilo Cliente"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   60
      TabIndex        =   2
      Top             =   660
      Width           =   915
   End
   Begin VB.Label Label2 
      Caption         =   "P.O."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   60
      TabIndex        =   1
      Top             =   360
      Width           =   915
   End
   Begin VB.Label Label1 
      Caption         =   "Cliente"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   915
   End
End
Attribute VB_Name = "frmPioPorAnoMesCierreCausasNoDespacho"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Componente     : frmPioPorAnoMesCierreCausasNoDespacho
'Proyecto       : Costos
'
'Descripcion    : Mantenimiento de las causas del no despacho
'Usuario        : JMIRANDA            Equipo     :   WFLORES3
'Modificacion   : 10/10/2014 12:00 p.m.
Dim sTipo As String
Private Sub cmdVerMotivo_Click()
Call Mostrar_Mante_Motivos(True)
End Sub



Private Sub GEXMotivo_Click()
CARGA_DATOS
End Sub

Private Sub MantFunctCausasDeNoDespacho_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS(True)
            HabilitaMant Me.MantFunctCausasDeNoDespacho, "GRABAR/DESHACER"
        Case "MODIFICAR"
            If GEXMotivo.RowCount = 0 Then Exit Sub
            sTipo = "U"
            Call HABILITA_DATOS(True)
            HabilitaMant Me.MantFunctCausasDeNoDespacho, "GRABAR/DESHACER"
        Case "ELIMINAR"
             If GEXMotivo.RowCount = 0 Then Exit Sub
            Eliminar = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Eliminar")
            If Eliminar = vbYes Then
                sTipo = "D"
                Call SALVAR_DATOS
                sTipo = "V"
                LIMPIA_DATOS
                CARGA_GRID
                CARGA_DATOS
                MsgBox "Registro eliminado", vbOKOnly + vbInformation, "Eliminar"
            End If
        Case "GRABAR"
        If Not (ERROR_DATOS) Then
         Guardar = MsgBox("¿Está usted seguro de guardar registro?", vbInformation + vbYesNo, "Guardar")
            If Guardar = vbYes Then
            Call SALVAR_DATOS
            Call HABILITA_DATOS(False)
            HabilitaMant Me.MantFunctCausasDeNoDespacho, "ADICIONAR/MODIFICAR/ELIMINAR"
            sTipo = "V"
                LIMPIA_DATOS
                CARGA_GRID
                CARGA_DATOS
              MsgBox "Registro guardado", vbOKOnly + vbInformation, "Guardar"
            End If
          End If
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call HABILITA_DATOS(False)
            HabilitaMant Me.MantFunctCausasDeNoDespacho, "ADICIONAR/MODIFICAR/ELIMINAR"
            sTipo = "V"
         Case "SALIR"
            Unload Me
      End Select
End Sub

Private Sub txtCantPrendas_KeyPress(KeyAscii As Integer)
 Select Case KeyAscii
 Case Asc("0") To Asc("9"), vbKeyDelete, vbKeyBack
Case Else: KeyAscii = 0
 End Select
End Sub

Private Sub txtCodMotivo_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Call Mostrar_Mante_Motivos(False)
    txtCodMotivo.SetFocus
End If
End Sub
Private Sub txtDesMotivo_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Call Mostrar_Mante_Motivos(False)
    txtDesMotivo.SetFocus
End If
End Sub
Private Sub Form_Load()
sTipo = "V"
Call HABILITA_DATOS(False)
Call CARGA_DATOS
HabilitaMant Me.MantFunctCausasDeNoDespacho, "ADICIONAR/MODIFICAR/ELIMINAR"
End Sub

Private Sub Mostrar_Mante_Motivos(mantenimiento As Boolean)
With frmPioPorAnoMesCierreCausasNoDespachoMotivo
If Not (mantenimiento) Then
.lblCodigo.Visible = False
.lblDescripcion.Visible = False
.txtCodigo.Visible = False
.txtDescripcion.Visible = False
.MantFunctMotivoCierre.Visible = False
.Height = 2715
.Cod_Motivo = Me.txtCodMotivo.Text
.Des_Motivo = Me.txtDesMotivo.Text
End If
.Show 1
End With
End Sub
Sub CARGA_GRID()
On Error GoTo Err_Buscar

strSQL = "EXEC TG_MAN_LOTEST_MOTIVOS_NO_DESPACHOS_PRENDAS '" & sTipo & "','" & _
                                                               txtCodCliente & "','" & _
                                                               txtPO & "','" & _
                                                               txtLote & "','" & _
                                                               txtEstilo & "','" & _
                                                               "','',''"
 '  MsgBox (strSql)
Set GEXMotivo.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'GEXMotivo.FrozenColumns = 8
'GEXMotivo.ColumnHeaderHeight = 500
'[Cod_Cliente]
'[Cod_PurOrd]
'[Cod_LotPurOrd]
'[Cod_EstCli]
'[Cod_Motivo]
'[Num_Prendas]
'[Fec_Registro]
'[Fec_Actualizacion]
'[Cod_Usuario_Registro]
'[Cod_Usuario_Modificacion]

'OCULTANDO
GEXMotivo.Columns("Cod_Cliente").Visible = False
GEXMotivo.Columns("Cod_PurOrd").Visible = False
GEXMotivo.Columns("Cod_LotPurOrd").Visible = False
GEXMotivo.Columns("Cod_EstCli").Visible = False
GEXMotivo.Columns("Cod_Motivo").Visible = False
'MOTIVO
GEXMotivo.Columns("Des_Motivo").Caption = "Motivo"
GEXMotivo.Columns("Des_Motivo").Width = 1500
GEXMotivo.Columns("Des_Motivo").EditType = jgexEditNone
GEXMotivo.Columns("Des_Motivo").ColPosition = 1
'CANTIDAD DE PRENDAS
GEXMotivo.Columns("Num_Prendas").Caption = "N° Prendas"
GEXMotivo.Columns("Num_Prendas").Width = 1000
GEXMotivo.Columns("Num_Prendas").EditType = jgexEditNone
GEXMotivo.Columns("Num_Prendas").ColPosition = 2
'REGISTRO DE USUARIO
GEXMotivo.Columns("Cod_Usuario_Registro").Caption = "Reg. Usuario"
GEXMotivo.Columns("Cod_Usuario_Registro").Width = 1500
GEXMotivo.Columns("Cod_Usuario_Registro").EditType = jgexEditNone
GEXMotivo.Columns("Cod_Usuario_Registro").ColPosition = 3
'FECHA DE REGISTRO
GEXMotivo.Columns("Fec_Registro").Caption = "Fecha Reg."
GEXMotivo.Columns("Fec_Registro").Width = 2000
GEXMotivo.Columns("Fec_Registro").EditType = jgexEditNone
GEXMotivo.Columns("Fec_Registro").ColPosition = 4
'USUARIO MODIFICADOR
GEXMotivo.Columns("Cod_Usuario_Modificacion").Caption = "Act. Usuario"
GEXMotivo.Columns("Cod_Usuario_Modificacion").Width = 1500
GEXMotivo.Columns("Cod_Usuario_Modificacion").EditType = jgexEditNone
GEXMotivo.Columns("Cod_Usuario_Modificacion").ColPosition = 5
'FECHA DE MODIFICACION
GEXMotivo.Columns("Fec_Actualizacion").Caption = "Fecha Act."
GEXMotivo.Columns("Fec_Actualizacion").Width = 2000
GEXMotivo.Columns("Fec_Actualizacion").EditType = jgexEditNone
GEXMotivo.Columns("Fec_Actualizacion").ColPosition = 6
Exit Sub
Err_Buscar:
  MsgBox err.Description, vbCritical + vbOKOnly, "Cargar Lista"
End Sub

Private Sub HABILITA_DATOS(b As Boolean)
Me.txtCodMotivo.Enabled = b
Me.txtDesMotivo.Enabled = b
Me.txtCantPrendas.Enabled = b
Me.cmdVerMotivo.Enabled = b
If (b) Then txtCodMotivo.SetFocus
End Sub
Private Sub LIMPIA_DATOS()
Me.txtCantPrendas.Text = ""
Me.txtCodMotivo.Text = ""
Me.txtDesMotivo.Text = ""
End Sub
Private Sub SALVAR_DATOS()
Dim strSQL As String
On Error GoTo Salvar_DatosErr
strSQL = "EXEC TG_MAN_LOTEST_MOTIVOS_NO_DESPACHOS_PRENDAS '" & sTipo & "','" & _
                                                                Trim(txtCodCliente.Text) & "','" & _
                                                                Trim(txtPO.Text) & "','" & _
                                                                Trim(txtLote.Text) & "','" & _
                                                                Trim(txtEstilo.Text) & "','" & _
                                                                Trim(txtCodMotivo.Text) & "'," & _
                                                                Trim(txtCantPrendas) & ",'" & _
                                                                vusu & "'"
                                                               ' MsgBox (strSql)
 '  vusu = "sistemas"
'vper = "0001"
'vemp = "01"
ExecuteCommandSQL cCONNECT, strSQL
Exit Sub
Salvar_DatosErr:
ErrorHandler err, "Salvar_Datos"
End Sub
Sub CARGA_DATOS()
    If Me.GEXMotivo.RowCount > 0 Then
        Me.txtCodMotivo.Text = GEXMotivo.Value(GEXMotivo.Columns("Cod_Motivo").Index)
        Me.txtDesMotivo.Text = GEXMotivo.Value(GEXMotivo.Columns("Des_Motivo").Index)
        Me.txtCantPrendas.Text = GEXMotivo.Value(GEXMotivo.Columns("Num_Prendas").Index)
    End If
End Sub
Private Function ERROR_DATOS()
Dim b As Boolean
b = False
If (Len(Trim(txtCodMotivo.Text)) = 0) Then
 MsgBox "Debe ingresar información en el campo motivo", vbOKOnly + vbInformation, "motivo"
b = True
txtCodMotivo.SetFocus
ElseIf (Len(Trim(txtCantPrendas.Text)) = 0) Then
 MsgBox "Debe ingresar información en el campo Cant. de prendas", vbOKOnly + vbInformation, "Cant. de prendas"
b = True
txtCantPrendas.SetFocus
End If
ERROR_DATOS = b
End Function
