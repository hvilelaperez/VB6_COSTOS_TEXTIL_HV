VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form frmManMPporCodHilado 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mantenimiento de Materia Prima por Hilado"
   ClientHeight    =   6750
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7935
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6750
   ScaleWidth      =   7935
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Excepciones por Año Mes Proveedor"
      Height          =   375
      Left            =   240
      TabIndex        =   14
      Top             =   6240
      Width           =   3015
   End
   Begin VB.CommandButton BtnExcepcion 
      Caption         =   "Excepciones por Año Mes"
      Height          =   375
      Left            =   240
      TabIndex        =   13
      Top             =   5800
      Width           =   3015
   End
   Begin VB.CommandButton cmdBuscar 
      Caption         =   "&Buscar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6690
      TabIndex        =   10
      Top             =   90
      Width           =   1095
   End
   Begin VB.TextBox txtCodHILADO 
      Height          =   315
      Left            =   1560
      TabIndex        =   8
      Top             =   90
      Width           =   1605
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   4200
      TabIndex        =   6
      Top             =   6000
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmManMPporCodHilado.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin GridEX20.GridEX GridReg 
      Height          =   3525
      Left            =   0
      TabIndex        =   7
      Top             =   600
      Width           =   7785
      _ExtentX        =   13732
      _ExtentY        =   6218
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      TabKeyBehavior  =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmManMPporCodHilado.frx":01A6
      Column(2)       =   "frmManMPporCodHilado.frx":026E
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmManMPporCodHilado.frx":0312
      FormatStyle(2)  =   "frmManMPporCodHilado.frx":044A
      FormatStyle(3)  =   "frmManMPporCodHilado.frx":04FA
      FormatStyle(4)  =   "frmManMPporCodHilado.frx":05AE
      FormatStyle(5)  =   "frmManMPporCodHilado.frx":0686
      FormatStyle(6)  =   "frmManMPporCodHilado.frx":073E
      ImageCount      =   0
      PrinterProperties=   "frmManMPporCodHilado.frx":081E
   End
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
      Left            =   0
      TabIndex        =   0
      Top             =   4680
      Width           =   7785
      Begin VB.TextBox txtPOrcentaje 
         Height          =   315
         Left            =   1290
         MaxLength       =   3
         TabIndex        =   3
         Top             =   600
         Width           =   705
      End
      Begin VB.TextBox txtCodMP 
         Height          =   315
         Left            =   1290
         MaxLength       =   4
         TabIndex        =   2
         Top             =   270
         Width           =   705
      End
      Begin VB.TextBox txtDesMP 
         Height          =   315
         Left            =   2010
         MaxLength       =   50
         TabIndex        =   1
         Top             =   240
         Width           =   5655
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
         Height          =   210
         Left            =   180
         TabIndex        =   5
         Top             =   322
         Width           =   495
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Porcentaje [%]"
         Height          =   210
         Left            =   180
         TabIndex        =   4
         Top             =   652
         Width           =   1050
      End
   End
   Begin VB.Label lblHILADO 
      Appearance      =   0  'Flat
      BackColor       =   &H80000018&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   315
      Left            =   0
      TabIndex        =   11
      Top             =   4440
      Width           =   7785
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Descripción del Hilado"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   30
      TabIndex        =   12
      Top             =   4200
      Width           =   1815
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Código de Hilado"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   60
      TabIndex        =   9
      Top             =   180
      Width           =   1380
   End
End
Attribute VB_Name = "frmManMPporCodHilado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public codigo As String, descripcion As String
Public Sano As String
Public SMes As String
Private strSQL As String
Private sTipo As String

Private iPos As Integer

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdBuscar.SetFocus
End Sub



Private Sub BtnExcepcion_Click()
    'HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR"
    'GrabarExcepciones
    If Trim(txtCodHILADO.Text) = "" Then
        MsgBox "Debe ingresar el Código de Hilado", vbInformation
        Exit Sub
    End If
    With FrmExcepcionAnoMes
        .Sano = Sano
        .SMes = SMes
        .Scod_Hilado = txtCodHILADO.Text
        .SHilado = lblHILADO.Caption
        .CARGAR
        .Show 1
    End With
    
End Sub

Private Sub cmdBuscar_Click()
'    If Len(Trim(txtCodHILADO.Text)) = 0 Then
'        MsgBox "Indique el código de hilado.....", vbExclamation
'        Exit Sub
'    End If
    On Error Resume Next
    strSQL = "EXEC HI_MUESTRA_MAT_PRIMA_POR_HILADO '" & txtCodHILADO & "'"
    Set GridReg.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    strSQL = "SELECT Descripcion = ISNULL( UPPER(LTRIM(RTRIM(Descripcion))),'' )  FROM HI_HILADOS WHERE cod_hilado = '" & txtCodHILADO & "'"
    lblHILADO = DevuelveCampo(strSQL, cCONNECT)
    GridReg.SetFocus
End Sub

Private Sub Command1_Click()
    If Trim(txtCodHILADO.Text) = "" Then
        MsgBox "Debe ingresar el Código de Hilado", vbInformation
        Exit Sub
    End If
    With FrmExcepcionAnoMesProv
        .Sano = Sano
        .SMes = SMes
        .Scod_Hilado = txtCodHILADO.Text
        .SHilado = lblHILADO.Caption
        .CARGAR
        .Show 1
    End With
End Sub

Private Sub GridReg_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    txtCodMP = GridReg.Value(GridReg.Columns("COD_MP").Index)
    txtDesMP = GridReg.Value(GridReg.Columns("DES_MP").Index)
    txtPOrcentaje = GridReg.Value(GridReg.Columns("POrC").Index)
End Sub

Private Sub txtCodHilado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdBuscar.SetFocus
End Sub

Private Sub txtCodMP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call BuscaMP(1)
End Sub

Private Sub txtDesMP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call BuscaMP(2)
End Sub

Private Sub txtPOrcentaje_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call MantFunc1.SetFocus
End Sub


Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            'BtnExcepcion.Enabled = True
            limpiar
            famDatos.Enabled = True
            txtCodMP.SetFocus
        Case "MODIFICAR"
            If GridReg.RowCount = 0 Then Exit Sub
            sTipo = "U"
            famDatos.Enabled = True
            
            ''''GrabarDatos
            '''''HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            If GridReg.RowCount = 0 Then Exit Sub
            If MsgBox("Desea eliminar el registro indicado......", vbQuestion + vbYesNo) = vbNo Then Exit Sub
            sTipo = "D"
            GrabarDatos
            cmdBuscar_Click
            HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR"
            
        Case "GRABAR"
                HabilitaMant Me.MantFunc1, "MODIFICAR/ADICIONAR/ELIMINAR"
                famDatos.Enabled = False
                GrabarDatos
                cmdBuscar_Click
                sTipo = ""
                
                Call GridReg.Find(GridReg.Columns("COD_MP").Index, jgexEqual, txtCodMP)
                If iPos = 1 Then
                   HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR"
                   txtCodMP = GridReg.Value(GridReg.Columns("COD_MP").Index)
                   txtDesMP = GridReg.Value(GridReg.Columns("DES_MP").Index)
                   txtPOrcentaje = GridReg.Value(GridReg.Columns("POrC").Index)
                   sTipo = "E"
                   iPos = 0
                End If
                
                HabilitaMant Me.MantFunc1, "MODIFICAR/GRABAR/DESHACER"
        Case "DESHACER"
            HabilitaMant Me.MantFunc1, "MODIFICAR/ADICIONAR/ELIMINAR"
            famDatos.Enabled = False
            cmdBuscar_Click
        Case "SALIR"
            Unload Me
    End Select
End Sub


'*************************************************************************************************************************************************
Private Sub BuscaMP(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    Select Case Opcion
        Case 1: strSQL = "SELECT Cod_Mat_Prima, descripcion FROM HI_MATERIA_PRIMA where Cod_Mat_Prima like '%" & txtCodMP & "%'"
    End Select
    
    txtCodMP = "": txtDesMP = ""
    With frmBusqGeneral3
        Set .oparent = Me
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

Private Sub limpiar()
    txtCodMP = Empty: txtDesMP = Empty: txtPOrcentaje = Empty
End Sub

Private Sub GrabarDatos()
    On Error GoTo SALTO_ERROR
    
    If Len(Trim(txtCodMP.Text)) = 0 Then
        MsgBox "Debe indicar la materia prima.....", vbExclamation
        Exit Sub
    End If
    
    strSQL = "EXEC UP_MAN_MAT_PRIMA_POR_HILADO '" & sTipo & "', '" & txtCodHILADO.Text & "', '" & txtCodMP.Text & "', " & CStr(Val(txtPOrcentaje.Text))
    ExecuteCommandSQL cCONNECT, strSQL
    Exit Sub
    
SALTO_ERROR:
    ErrorHandler err, "GrabarDatos"
End Sub


Private Sub GrabarExcepciones()
    On Error GoTo SALTO_ERROR

    If Len(Trim(txtCodMP.Text)) = 0 Then
        MsgBox "Debe indicar la materia prima.....", vbExclamation
        Exit Sub
    End If

    strSQL = "EXEC HI_ACTUALIZA_HILADOS_MAT_PRIMA_COSTOS_ANO_MES '" & sTipo & "','" & Sano & "' ,'" & SMes & "','" & txtCodHILADO.Text & "', '" & txtCodMP.Text & "', " & CStr(Val(txtPOrcentaje.Text))


    ExecuteCommandSQL cCONNECT, strSQL
    MsgBox "Se Grabó Coorectamente"
    Exit Sub

SALTO_ERROR:
    ErrorHandler err, "GrabarDatos"
End Sub
