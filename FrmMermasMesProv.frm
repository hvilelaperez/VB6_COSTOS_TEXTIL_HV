VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form FrmMermasMesProv 
   Caption         =   "Mermas por Mes Proveedor"
   ClientHeight    =   7020
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8730
   LinkTopic       =   "Form1"
   ScaleHeight     =   7020
   ScaleWidth      =   8730
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame famDatos 
      Enabled         =   0   'False
      Height          =   1575
      Left            =   240
      TabIndex        =   5
      Top             =   4440
      Width           =   8295
      Begin VB.TextBox TxtProveedor 
         Height          =   285
         Left            =   3240
         MaxLength       =   50
         TabIndex        =   11
         Top             =   360
         Width           =   4920
      End
      Begin VB.TextBox TxtCodProveedor 
         Height          =   285
         Left            =   2040
         MaxLength       =   12
         TabIndex        =   0
         Top             =   360
         Width           =   1200
      End
      Begin VB.TextBox txtCodHilado 
         Height          =   285
         Left            =   2040
         MaxLength       =   1
         TabIndex        =   1
         Top             =   720
         Width           =   1200
      End
      Begin VB.TextBox txtDesHilado 
         Height          =   285
         Left            =   3240
         MaxLength       =   50
         TabIndex        =   7
         Top             =   720
         Width           =   4920
      End
      Begin VB.TextBox txtPorServicio 
         Height          =   285
         Left            =   2040
         MaxLength       =   12
         TabIndex        =   2
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label4 
         Caption         =   "Proveedor :"
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "Porcentaje Servicio : "
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   1080
         Width           =   1515
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Proceso :"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   720
         Width           =   675
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3135
      Left            =   240
      TabIndex        =   4
      Top             =   1080
      Width           =   8295
      _ExtentX        =   14631
      _ExtentY        =   5530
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
      Column(1)       =   "FrmMermasMesProv.frx":0000
      Column(2)       =   "FrmMermasMesProv.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmMermasMesProv.frx":016C
      FormatStyle(2)  =   "FrmMermasMesProv.frx":02A4
      FormatStyle(3)  =   "FrmMermasMesProv.frx":0354
      FormatStyle(4)  =   "FrmMermasMesProv.frx":0408
      FormatStyle(5)  =   "FrmMermasMesProv.frx":04E0
      FormatStyle(6)  =   "FrmMermasMesProv.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmMermasMesProv.frx":0678
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   3360
      TabIndex        =   3
      Top             =   6360
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"FrmMermasMesProv.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin VB.Label LblMes 
      BackColor       =   &H80000010&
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
      Left            =   3120
      TabIndex        =   15
      Top             =   600
      Width           =   855
   End
   Begin VB.Label Label7 
      Caption         =   "Mes :"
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
      Left            =   2520
      TabIndex        =   14
      Top             =   600
      Width           =   495
   End
   Begin VB.Label LblAnio 
      BackColor       =   &H80000010&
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
      Left            =   1080
      TabIndex        =   13
      Top             =   600
      Width           =   855
   End
   Begin VB.Label Label5 
      Caption         =   "Año :"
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
      Left            =   480
      TabIndex        =   12
      Top             =   600
      Width           =   495
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "MERMAS POR MES PROVEEDOR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1680
      TabIndex        =   6
      Top             =   120
      Width           =   4095
   End
End
Attribute VB_Name = "FrmMermasMesProv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Anio As String
Public Mes As String
Dim strSQL As String
Dim sTipo As String
Public Codigo As String, Descripcion As String
Dim iPos As Integer



Private Sub Form_Load()
    LblAnio.Caption = Anio
    LblMes.Caption = Mes
End Sub

Public Sub CARGAR()
    ''strSQL = "select * from HI_PORCENTAJE_MERMA_PRODUCCION_PROCESO_proveedor"
    strSQL = "select * from HI_PORCENTAJE_MERMA_PRODUCCION_PROCESO_proveedor where ano='" & Anio & "' and Mes='" & Mes & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.Columns("ano").Width = 0
    GridEX1.Columns("mes").Width = 0
    GridEX1.Columns("cod_usu").Width = 0
    GridEX1.Columns("fecha").Width = 0
    
    GridEX1.Columns("cod_proveedor").Caption = "Cod. Proveedor"
    GridEX1.Columns("cod_proceso_hilado").Caption = "Cod. Proc"
    GridEX1.Columns("porc_merma_servicio").Caption = "Porc. Merma Serv."
    
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    If GridEX1.RowCount > 0 Then
        
        
        'dtpFecha.Value = IIf(GridEX1.Value(GridEX1.Columns("Fec_Asignacion").Index) = Empty, Now, GridEX1.Value(GridEX1.Columns("Fec_Asignacion").Index))
        TxtCodProveedor.Text = Trim(GridEX1.Value(GridEX1.Columns("cod_proveedor").Index))
        TxtProveedor.Text = DevuelveCampo("Select des_proveedor from Lg_Proveedor where cod_proveedor='" & Trim(TxtCodProveedor.Text) & "'", cCONNECT)
        
        txtCodHilado.Text = GridEX1.Value(GridEX1.Columns("cod_proceso_hilado").Index)
        txtDesHilado.Text = DevuelveCampo("select descripcion from hi_proceso_hilado where cod_proceso_hilado='" & Trim(txtCodHilado.Text) & "' ", cCONNECT)
        
        txtPorServicio.Text = GridEX1.Value(GridEX1.Columns("porc_merma_servicio").Index)
        
    End If
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            limpiar
            famDatos.Enabled = True
            ''''''''''''dtpFecha.SetFocus
            Habilitar (True)
            TxtCodProveedor.SetFocus
        Case "MODIFICAR"
        
            If GridEX1.RowCount = 0 Then Exit Sub
            sTipo = "U"
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            famDatos.Enabled = True
            ''''dtpFecha.Enabled = True
            ''''TxtNro.Enabled = True
            ''''dtpFecha.SetFocus
            Habilitar (False)
             txtPorServicio.SetFocus
        Case "ELIMINAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            If MsgBox("Desea eliminar el registro indicado......", vbQuestion + vbYesNo) = vbNo Then Exit Sub
            sTipo = "D"
            GrabarDatos
            
            CARGAR
            HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR/MODIFICAR"
        Case "GRABAR"
                HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR/MODIFICAR"
                famDatos.Enabled = False
                iPos = GridEX1.Row
                GrabarDatos
                CARGAR
                sTipo = ""
                GridEX1.Row = iPos
                
                
                
                
                
                '''''Call GridEX1.Find(GridEX1.Columns("sec").Index, jgexEqual, Sec)
'''''                If iPos = 1 Then
'''''                   HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR/MODIFICAR"
'''''
'''''                   dtpFecha.Value = GridEX1.Value(GridEX1.Columns("fec_asignacion").Index)
'''''                   TxtNro.Text = GridEX1.Value(GridEX1.Columns("nro_Trabajadores").Index)
'''''                   sTipo = "E"
'''''                   iPos = 0
'''''                End If
        Case "DESHACER"
            HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR/MODIFICAR"
            famDatos.Enabled = False
            '''cmdBuscar_Click
            CARGAR
        Case "SALIR"
            Unload Me
    End Select
End Sub


Private Sub limpiar()
    TxtCodProveedor.Text = ""
    TxtProveedor.Text = ""
    txtCodHilado.Text = ""
    txtDesHilado.Text = ""
    txtPorServicio.Text = ""
End Sub

Private Sub Habilitar(flag As Boolean)
    TxtCodProveedor.Enabled = flag
    TxtProveedor.Enabled = flag
    txtCodHilado.Enabled = flag
    txtDesHilado.Enabled = flag
End Sub

Private Sub GrabarDatos()
    On Error GoTo SALTO_ERROR
    Dim Fec As Date

'    strSQL = "EXEC RH_UP_Man_Centros_Costos_Asignacion_Rol '" & Trim(SCod_Fabrica) & "','" & Trim(SCod_CenCost) & "','" & GridEX1.Value(GridEX1.Columns("sec").Index) & "','" & Format(dtpFecha.Value, "dd/mm/yyyy") & "','" & TxtNro.Text & "','" & sTipo & "'"

    strSQL = "HI_UP_Man_PORCENTAJE_MERMA_PRODUCCION_PROCESO_proveedor '" & sTipo & "','" & Anio & "','" & Mes & "','" & TxtCodProveedor.Text & "','" & txtCodHilado.Text & "','" & txtPorServicio.Text & "','" & vusu & "'"
                
    ExecuteCommandSQL cCONNECT, strSQL
    Exit Sub
    
SALTO_ERROR:
    ErrorHandler err, "GrabarDatos"
End Sub

Private Sub txtCodHilado_GotFocus()
    SelectionText txtCodHilado
End Sub

Private Sub txtCodHilado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        buscaProcesoHilado
        '''txtAnio.SetFocus
        txtPorServicio.SetFocus
    End If
End Sub


Private Sub buscaProcesoHilado()
On Error GoTo Fin
Dim rstAux As ADODB.Recordset
Dim strSQL As String
    strSQL = "SELECT cod_proceso_hilado, descripcion FROM hi_proceso_hilado "
    txtCodHilado = Trim(txtCodHilado)
    txtDesHilado = Trim(txtDesHilado)
  

    With frmBusqGeneral4
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            txtCodHilado = Trim(rstAux!cod_proceso_hilado)
            txtDesHilado = Trim(rstAux!Descripcion)

        End If
        
    End With
    Unload frmBusqGeneral4
    Set frmBusqGeneral4 = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral4
    Set frmBusqGeneral4 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Descuento (" & Opcion & ")"
End Sub

Private Sub TxtCodProveedor_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
        KeyAscii = 0
        BuscaProv 1
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtDesHilado_GotFocus()
    SelectionText txtDesHilado
End Sub





Private Sub txtPorServicio_KeyPress(KeyAscii As Integer)
    If KeyAscii = "13" Then
        MantFunc1.SetFocus
    End If
End Sub

Private Sub TxtProveedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaProv 2
        SendKeys "{TAB}"
    End If
End Sub


Private Sub BuscaProv(Opcion As Integer)
On Error GoTo ErrProv
    
    strSQL = "SELECT Cod_Proveedor AS Codigo, Des_Proveedor AS Descripcion " & _
             "FROM LG_PROVEEDOR WHERE "
    txtCod_Proveedor = Trim(TxtCodProveedor)
    txtDes_Proveedor = Trim(TxtProveedor)
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Proveedor LIKE '%" & txtCod_Proveedor & "%'"
    Case 2: strSQL = strSQL & "Des_Proveedor LIKE '%" & txtDes_Proveedor & "%'"
    End Select
    
    Set frmBusqGeneral.oParent = Me
    frmBusqGeneral.sQuery = strSQL
    frmBusqGeneral.Cargar_Datos
    frmBusqGeneral.DGridLista.Columns("Codigo").Width = 1155
    frmBusqGeneral.DGridLista.Columns("Descripcion").Width = 5040
    Set rstAux = frmBusqGeneral.DGridLista.ADORecordset
    If rstAux.RecordCount > 1 Then frmBusqGeneral.Show vbModal
    If rstAux.RecordCount = 1 Then frmBusqGeneral.cmdAceptar_Click
    
    If Codigo <> "" Then
        TxtCodProveedor = Codigo
        TxtProveedor = Descripcion
    End If
    
    Codigo = ""
    Descripcion = ""
    rstAux.Close: Set rstAux = Nothing
Exit Sub
ErrProv:
    sErr = err.Description
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub


