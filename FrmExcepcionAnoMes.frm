VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form FrmExcepcionAnoMes 
   Caption         =   "Excepciones por Año Mes"
   ClientHeight    =   6045
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9195
   LinkTopic       =   "Form1"
   ScaleHeight     =   6045
   ScaleWidth      =   9195
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame famDatos 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1065
      Left            =   120
      TabIndex        =   7
      Top             =   4320
      Width           =   8895
      Begin VB.TextBox txtDesMP 
         Height          =   315
         Left            =   2040
         MaxLength       =   50
         TabIndex        =   10
         Top             =   270
         Width           =   6735
      End
      Begin VB.TextBox txtCodMP 
         Height          =   315
         Left            =   1290
         MaxLength       =   4
         TabIndex        =   9
         Top             =   270
         Width           =   705
      End
      Begin VB.TextBox txtPOrcentaje 
         Height          =   315
         Left            =   1290
         MaxLength       =   3
         TabIndex        =   8
         Top             =   600
         Width           =   705
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Porcentaje [%]"
         Height          =   210
         Left            =   180
         TabIndex        =   12
         Top             =   652
         Width           =   1050
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
         Height          =   210
         Left            =   180
         TabIndex        =   11
         Top             =   322
         Width           =   495
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2895
      Left            =   120
      TabIndex        =   0
      Top             =   1320
      Width           =   8895
      _ExtentX        =   15690
      _ExtentY        =   5106
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ScrollToolTipColumn=   ""
      AllowEdit       =   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmExcepcionAnoMes.frx":0000
      Column(2)       =   "FrmExcepcionAnoMes.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmExcepcionAnoMes.frx":016C
      FormatStyle(2)  =   "FrmExcepcionAnoMes.frx":02A4
      FormatStyle(3)  =   "FrmExcepcionAnoMes.frx":0354
      FormatStyle(4)  =   "FrmExcepcionAnoMes.frx":0408
      FormatStyle(5)  =   "FrmExcepcionAnoMes.frx":04E0
      FormatStyle(6)  =   "FrmExcepcionAnoMes.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmExcepcionAnoMes.frx":0678
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   5400
      TabIndex        =   1
      Top             =   5400
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"FrmExcepcionAnoMes.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin VB.Label LblHilado 
      BackColor       =   &H8000000B&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4920
      TabIndex        =   6
      Top             =   840
      Width           =   4095
   End
   Begin VB.Label Label3 
      Caption         =   "Hilado :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4080
      TabIndex        =   5
      Top             =   840
      Width           =   855
   End
   Begin VB.Label LblCodHilado 
      BackColor       =   &H8000000B&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1800
      TabIndex        =   4
      Top             =   840
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Código de Hilado :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   840
      Width           =   1815
   End
   Begin VB.Label LblTitulo 
      Alignment       =   2  'Center
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2160
      TabIndex        =   2
      Top             =   240
      Width           =   5175
   End
End
Attribute VB_Name = "FrmExcepcionAnoMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Scod_Hilado As String
Public SHilado As String
Public Sano As String
Public SMes As String
Public codigo As String, descripcion As String
Private iPos As Integer
Private sTipo As String


Public Sub Cargar()
Dim strSQL As String
'''strSQL = "HI_SM_HILADOS_MAT_PRIMA_COSTOS_ANO_MES '" & Scod_Hilado & "'"

strSQL = "HI_SM_HILADOS_MAT_PRIMA_COSTOS_ANO_MES '" & Scod_Hilado & "','" & Sano & "','" & Format(SMes, "00") & "'"



Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("COD_HILADO").Caption = "Codigo Hilado"
GridEX1.Columns("Cod_Mat_Prima").Caption = "Codigo Materia Prima"
GridEX1.Columns("Descripcion").Caption = "Materia Prima"
GridEX1.Columns("Porc_Ponderacion").Caption = "Porcentaje"

GridEX1.Columns("ANO").Width = 600
GridEX1.Columns("MES").Width = 600
GridEX1.Columns("Descripcion").Width = 3000

End Sub

Private Sub Form_Load()
LblTitulo.Caption = "Excepciones por Año Mes "
LblCodHilado.Caption = Scod_Hilado
LblHilado.Caption = SHilado
End Sub



Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    txtCodMP = GridEX1.Value(GridEX1.Columns("COD_MAT_PRIMA").Index)
    txtDesMP = GridEX1.Value(GridEX1.Columns("DESCRIPCION").Index)
    txtPOrcentaje = GridEX1.Value(GridEX1.Columns("POrC_PONDERACION").Index)
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)



Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            limpiar
            famDatos.Enabled = True
            txtCodMP.SetFocus
        Case "MODIFICAR"
        
            If GridEX1.RowCount = 0 Then Exit Sub
            sTipo = "U"
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            famDatos.Enabled = True
            txtCodMP.Enabled = False
            txtDesMP.Enabled = False
            txtPOrcentaje.Enabled = True
            txtPOrcentaje.SetFocus
            'GrabarDatos
            'Cargar
        Case "ELIMINAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            If MsgBox("Desea eliminar el registro indicado......", vbQuestion + vbYesNo) = vbNo Then Exit Sub
            sTipo = "D"
            GrabarDatos
            '''''cmdBuscar_Click
            Cargar
            HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR/MODIFICAR"
        Case "GRABAR"
                HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR/MODIFICAR"
                famDatos.Enabled = False
                GrabarDatos
                ''''cmdBuscar_Click
                Cargar
                sTipo = ""
                
                ''Call GridEX1.Find(GridEX1.Columns("COD_MP").Index, jgexEqual, txtCodMP)
                Call GridEX1.Find(GridEX1.Columns("COD_MAT_PRIMA").Index, jgexEqual, txtCodMP)
                If iPos = 1 Then
                   HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR/MODIFICAR"
                   
                   txtCodMP = GridEX1.Value(GridEX1.Columns("COD_MAT_PRIMA").Index)
                   txtDesMP = GridEX1.Value(GridEX1.Columns("DESCRIPCION").Index)
                   txtPOrcentaje = GridEX1.Value(GridEX1.Columns("POrC_PONDERACION").Index)
                   sTipo = "E"
                   iPos = 0
                End If
        Case "DESHACER"
            HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR/MODIFICAR"
            famDatos.Enabled = False
            '''cmdBuscar_Click
            Cargar
        Case "SALIR"
            Unload Me
    End Select

End Sub

Private Sub limpiar()
    txtCodMP = Empty: txtDesMP = Empty: txtPOrcentaje = Empty
End Sub


Private Sub txtCodMP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call BuscaMP(1)
End Sub



Private Sub txtDesMP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call BuscaMP(2)
End Sub

Private Sub BuscaMP(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    Select Case Opcion
        Case 1: strSQL = "SELECT Cod_Mat_Prima, descripcion FROM HI_MATERIA_PRIMA where Cod_Mat_Prima like '%" & txtCodMP & "%'"
    End Select
    
    txtCodMP = "": txtDesMP = ""
    With frmBusqGeneral3
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar Materia Prima"
        .Cargar_Datos
        codigo = "": descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("Cod_Mat_Prima").Index)
            descripcion = .DGridLista.Value(.DGridLista.Columns("descripcion").Index)
        End If
        
        If codigo <> "" Then
            txtCodMP = RTrim(codigo)
            txtDesMP = RTrim(descripcion)
        End If
    End With
    txtPOrcentaje.SetFocus
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Private Sub txtPOrcentaje_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call MantFunc1.SetFocus
    Call SoloNumeros(txtPOrcentaje, KeyAscii, False, 0, 3)
End Sub


Private Sub GrabarDatos()
    On Error GoTo SALTO_ERROR
    
    If Len(Trim(txtCodMP.Text)) = 0 Then
        MsgBox "Debe indicar la materia prima.....", vbExclamation
        Exit Sub
    End If
    
    strSQL = "EXEC HI_ACTUALIZA_HILADOS_MAT_PRIMA_COSTOS_ANO_MES '" & sTipo & "','" & Sano & "','" & SMes & "', '" & Scod_Hilado & "', '" & txtCodMP.Text & "', " & CStr(Val(txtPOrcentaje.Text))
    ExecuteCommandSQL cCONNECT, strSQL
    Exit Sub
    
SALTO_ERROR:
    ErrorHandler err, "GrabarDatos"
End Sub
