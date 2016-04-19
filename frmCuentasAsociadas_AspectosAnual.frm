VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmCuentasAsociadas_AspectosAnual 
   Caption         =   "Areas Aspectos Costos Anual a Distribuir"
   ClientHeight    =   5880
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9210
   LinkTopic       =   "Form2"
   ScaleHeight     =   5880
   ScaleWidth      =   9210
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   4815
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8895
      Begin VB.Frame frmCuenta 
         Caption         =   "Datos"
         Height          =   1695
         Left            =   1080
         TabIndex        =   3
         Top             =   1440
         Visible         =   0   'False
         Width           =   6735
         Begin VB.TextBox txtCuenta 
            Height          =   285
            Left            =   960
            TabIndex        =   5
            Top             =   365
            Width           =   1290
         End
         Begin VB.TextBox txtDes_Cuenta 
            Height          =   285
            Left            =   2280
            TabIndex        =   4
            Top             =   365
            Width           =   4335
         End
         Begin FunctionsButtons.FunctButt FunctButt2 
            Height          =   510
            Left            =   2040
            TabIndex        =   7
            Top             =   960
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"frmCuentasAsociadas_AspectosAnual.frx":0000
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Cuenta :"
            Height          =   195
            Left            =   120
            TabIndex        =   6
            Top             =   405
            Width           =   600
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   4425
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   8640
         _ExtentX        =   15240
         _ExtentY        =   7805
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmCuentasAsociadas_AspectosAnual.frx":0096
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmCuentasAsociadas_AspectosAnual.frx":03E8
         Column(2)       =   "frmCuentasAsociadas_AspectosAnual.frx":04B0
         FormatStylesCount=   8
         FormatStyle(1)  =   "frmCuentasAsociadas_AspectosAnual.frx":0554
         FormatStyle(2)  =   "frmCuentasAsociadas_AspectosAnual.frx":068C
         FormatStyle(3)  =   "frmCuentasAsociadas_AspectosAnual.frx":073C
         FormatStyle(4)  =   "frmCuentasAsociadas_AspectosAnual.frx":07F0
         FormatStyle(5)  =   "frmCuentasAsociadas_AspectosAnual.frx":08C8
         FormatStyle(6)  =   "frmCuentasAsociadas_AspectosAnual.frx":0980
         FormatStyle(7)  =   "frmCuentasAsociadas_AspectosAnual.frx":0A60
         FormatStyle(8)  =   "frmCuentasAsociadas_AspectosAnual.frx":0F18
         ImageCount      =   1
         ImagePicture(1) =   "frmCuentasAsociadas_AspectosAnual.frx":1364
         PrinterProperties=   "frmCuentasAsociadas_AspectosAnual.frx":16B6
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2760
      TabIndex        =   2
      Top             =   5160
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmCuentasAsociadas_AspectosAnual.frx":188E
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmCuentasAsociadas_AspectosAnual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSql As String
Public oParent As Object
Public sAno As String
Public sCod_Area_Costos As String
Public sCod_Aspecto As String
Public CODIGO As String
Public DESCRIPCION As String
Public sOpcion As String


Public Sub Buscar()
On Error GoTo hand

  VB.Screen.MousePointer = vbHourglass
  
  strSql = "COSTOS_MUESTRA_AREAS_aspectos_COSTOS_anual_A_DISTRIBUIR '" & Trim(sAno) & "','" & Trim(sCod_Area_Costos) & "','" & Trim(sCod_Aspecto) & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
  
  GridEX1.Columns("Ano").Caption = "Año"
  GridEX1.Columns("Ano").Width = 500
  
  GridEX1.Columns("Area").Caption = "Area"
  GridEX1.Columns("Area").Width = 500
  
  GridEX1.Columns("Aspecto").Caption = "Aspecto"
  GridEX1.Columns("Aspecto").Width = 750
  
  GridEX1.Columns("Descripcion").Caption = "Descripcion"
  GridEX1.Columns("Descripcion").Width = 2500
  
  GridEX1.Columns("Cod_CtaCont").Caption = "Cuenta"
  GridEX1.Columns("Cod_CtaCont").Width = 1200
  
  GridEX1.Columns("Des_CtaCont").Caption = "Des. Cuenta"
  GridEX1.Columns("Des_CtaCont").Width = 3500
  
  VB.Screen.MousePointer = 0
Exit Sub

Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    
        Case "ADICIONAR"
            
            sOpcion = "I"
            frmCuenta.Visible = True
            txtCuenta.Text = ""
            txtDes_Cuenta.Text = ""
            txtCuenta.SetFocus
            
        Case "ELIMINAR"
        
            If GridEX1.RowCount = 0 Then Exit Sub
            
            If MsgBox("¿Seguro que Desea Eliminar el Registro?", vbYesNo) = vbYes Then
                sOpcion = "D"
                Call Eliminar
            Else
                Exit Sub
            End If
        
        Case "SALIR"
        
            Unload Me
        
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    
        Case "ACEPTAR"
    
            Call Mantenimiento
    
        Case "CANCELAR"
        
            frmCuenta.Visible = False
            txtCuenta.Text = ""
            txtDes_Cuenta.Text = ""
    
    End Select
End Sub

Public Sub Mantenimiento()
On Error GoTo err

strSql = "COSTOS_UP_MAN_cn_aspectos_costos_Anual '" & sOpcion & "','" & _
        Trim(sAno) & "','" & Trim(sCod_Area_Costos) & "','" & Trim(sCod_Aspecto) & "','" & Trim(txtCuenta.Text) & "'"
        
ExecuteCommandSQL cCONNECT, strSql

MsgBox "Proceso Exitoso", vbInformation

Buscar

frmCuenta.Visible = False

Exit Sub
err:
    ErrorHandler err, "Modificar"
End Sub

Public Sub Eliminar()
On Error GoTo err

strSql = "COSTOS_UP_MAN_cn_aspectos_costos_Anual '" & sOpcion & "','" & _
        Trim(sAno) & "','" & Trim(sCod_Area_Costos) & "','" & Trim(sCod_Aspecto) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)) & "'"
        
ExecuteCommandSQL cCONNECT, strSql

MsgBox "Proceso Exitoso", vbInformation

Buscar

frmCuenta.Visible = False

Exit Sub
err:
    ErrorHandler err, "Modificar"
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
Dim strSql  As String

    Select Case Tipo
    Case 1:
        strSql = "SELECT cod_ctacont as 'Código', des_ctacont as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ANO = '" & sAno & "' AND COD_CTACONT like '" & Trim(txtCuenta.Text) & "%' ORDER BY COD_CTACONT "
                
    Case 2, 3:
            strSql = "SELECT cod_ctacont AS 'Código', " & _
            " des_ctacont as 'Descripción' " & _
            "FROM CN_PLANCONTABLE " & _
            "WHERE ANO = '" & sAno & "' AND des_ctacont  LIKE '%" & Trim(Me.txtDes_Cuenta.Text) & "%' AND DATALENGTH(RTRIM(COD_CTACONT )) = 8 ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSql
        .Cargar_Datos
        Set .oParent = Me
        
        .DGridLista.Columns("Código").Caption = "Código"
        .DGridLista.Columns("Descripción").Caption = "Desc. Cuenta"
        
        .DGridLista.Columns("Descripción").Width = 4800
                
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        Else
            CODIGO = .DGridLista.Value(.DGridLista.Columns("Código").Index)
            DESCRIPCION = .DGridLista.Value(.DGridLista.Columns("Descripción").Index)
        End If
            
        
        If .DGridLista.RowCount > 0 And Not .bCancel Then
            txtCuenta = CODIGO
            txtDes_Cuenta = DESCRIPCION
            
            CODIGO = "": DESCRIPCION = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    txtCuenta.SetFocus
    Exit Sub
    
errx:
    errores err.Number
End Sub

