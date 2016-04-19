VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form frmPioPorAnoMesCierreCausasNoDespachoMotivo 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Motivo de cierre"
   ClientHeight    =   3540
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   5715
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3540
   ScaleWidth      =   5715
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtCodigo 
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
      Left            =   930
      TabIndex        =   2
      Top             =   2280
      Width           =   1155
   End
   Begin VB.TextBox txtDescripcion 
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
      Left            =   930
      TabIndex        =   1
      Top             =   2580
      Width           =   4635
   End
   Begin GridEX20.GridEX GEXMotivoCierre 
      Height          =   2205
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   5595
      _ExtentX        =   9869
      _ExtentY        =   3889
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmPioPorAnoMesCierreCausasNoDespachoMotivo.frx":0000
      Column(2)       =   "frmPioPorAnoMesCierreCausasNoDespachoMotivo.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmPioPorAnoMesCierreCausasNoDespachoMotivo.frx":016C
      FormatStyle(2)  =   "frmPioPorAnoMesCierreCausasNoDespachoMotivo.frx":02A4
      FormatStyle(3)  =   "frmPioPorAnoMesCierreCausasNoDespachoMotivo.frx":0354
      FormatStyle(4)  =   "frmPioPorAnoMesCierreCausasNoDespachoMotivo.frx":0408
      FormatStyle(5)  =   "frmPioPorAnoMesCierreCausasNoDespachoMotivo.frx":04E0
      FormatStyle(6)  =   "frmPioPorAnoMesCierreCausasNoDespachoMotivo.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmPioPorAnoMesCierreCausasNoDespachoMotivo.frx":0678
   End
   Begin Mantenimientos.MantFunc MantFunctMotivoCierre 
      Height          =   540
      Left            =   750
      TabIndex        =   5
      Top             =   2970
      Width           =   3630
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmPioPorAnoMesCierreCausasNoDespachoMotivo.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin VB.Label lblCodigo 
      Caption         =   "Código"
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
      Left            =   0
      TabIndex        =   4
      Top             =   2310
      Width           =   915
   End
   Begin VB.Label lblDescripcion 
      Caption         =   "Descripción"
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
      Left            =   0
      TabIndex        =   3
      Top             =   2610
      Width           =   915
   End
End
Attribute VB_Name = "frmPioPorAnoMesCierreCausasNoDespachoMotivo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Cod_Motivo As String
Public Des_Motivo As String
Dim sTipo As String

Private Sub Form_Load()
sTipo = "V"
Call CARGA_GRID
Call HABILITA_DATOS(False)
Call CARGA_DATOS
HabilitaMant Me.MantFunctMotivoCierre, "ADICIONAR/MODIFICAR/ELIMINAR"
End Sub

Private Sub GEXMotivoCierre_Click()
Call CARGA_DATOS
End Sub

Private Sub GEXMotivoCierre_DblClick()
 If GEXMotivoCierre.RowCount = 0 Then Exit Sub
 With frmPioPorAnoMesCierreCausasNoDespacho
 .txtCodMotivo.Text = Me.txtCodigo
 .txtDesMotivo.Text = Me.txtDescripcion
 Unload Me
 End With
End Sub

Private Sub CARGA_GRID()
On Error GoTo Err_Buscar
strSQL = "EXEC TG_MAN_MOTIVOS_NO_DESPACHOS_PRENDAS '" & sTipo & "','" & Cod_Motivo & "','" & Des_Motivo & "'"
Set GEXMotivoCierre.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'GEXMotivo.FrozenColumns = 1
'GEXMotivo.ColumnHeaderHeight = 500
'[Cod_Motivo]
GEXMotivoCierre.Columns("Cod_Motivo").Caption = "Código"
GEXMotivoCierre.Columns("Cod_Motivo").Width = 1500
GEXMotivoCierre.Columns("Cod_Motivo").EditType = jgexEditNone
'[Des_Motivo]
GEXMotivoCierre.Columns("Des_Motivo").Caption = "Motivo"
GEXMotivoCierre.Columns("Des_Motivo").Width = 3760
GEXMotivoCierre.Columns("Des_Motivo").EditType = jgexEditNone
Exit Sub
Err_Buscar:
  MsgBox err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub

Private Sub MantFunctMotivoCierre_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS(True)
            HabilitaMant Me.MantFunctMotivoCierre, "GRABAR/DESHACER"
        Case "MODIFICAR"
            If GEXMotivoCierre.RowCount = 0 Then Exit Sub
            sTipo = "U"
            Call HABILITA_DATOS(True)
            HabilitaMant Me.MantFunctMotivoCierre, "GRABAR/DESHACER"
        Case "ELIMINAR"
         If GEXMotivoCierre.RowCount = 0 Then Exit Sub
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
                    HabilitaMant Me.MantFunctMotivoCierre, "ADICIONAR/MODIFICAR/ELIMINAR"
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
            HabilitaMant Me.MantFunctMotivoCierre, "ADICIONAR/MODIFICAR/ELIMINAR"
            sTipo = "V"
         Case "SALIR"
            Unload Me
      End Select
End Sub
Private Sub HABILITA_DATOS(b As Boolean)
Me.txtDescripcion.Enabled = b
If (b) Then txtDescripcion.SetFocus
End Sub
Private Sub LIMPIA_DATOS()
Me.txtCodigo.Text = ""
Me.txtDescripcion.Text = ""
End Sub
Private Sub SALVAR_DATOS()
 Dim strSQL As String
   On Error GoTo Salvar_DatosErr
    strSQL = "EXEC TG_MAN_MOTIVOS_NO_DESPACHOS_PRENDAS '" & sTipo & "','" & Trim(txtCodigo.Text) & "','" & Trim(txtDescripcion.Text) & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    Exit Sub
Salvar_DatosErr:
    ErrorHandler err, "Salvar_Datos"
End Sub
Public Sub CARGA_DATOS()
    If Me.GEXMotivoCierre.RowCount > 0 Then
        Me.txtCodigo.Text = GEXMotivoCierre.Value(GEXMotivoCierre.Columns("Cod_Motivo").Index)
        Me.txtDescripcion.Text = GEXMotivoCierre.Value(GEXMotivoCierre.Columns("Des_Motivo").Index)
    End If
End Sub
Private Function ERROR_DATOS()
Dim b As Boolean
b = False
If (Len(Trim(txtDescripcion.Text)) = 0) Then
 MsgBox "Debe ingresar información en el campo descripción", vbOKOnly + vbInformation, "Descripción"
b = True
txtDescripcion.SetFocus
End If
ERROR_DATOS = b
End Function
