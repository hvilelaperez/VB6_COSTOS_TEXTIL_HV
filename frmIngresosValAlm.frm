VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmIngresosValAlm 
   Caption         =   "Ingresos Valorizables x Almacen Año - Mes"
   ClientHeight    =   2730
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5100
   LinkTopic       =   "Form1"
   ScaleHeight     =   2730
   ScaleWidth      =   5100
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraDatos 
      Height          =   1815
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Visible         =   0   'False
      Width           =   3915
      Begin VB.CommandButton cmdImprimir 
         Caption         =   "&Imprimir"
         Height          =   510
         Left            =   645
         TabIndex        =   17
         Top             =   960
         Width           =   1200
      End
      Begin VB.CommandButton cmdSalir 
         Caption         =   "&Salir"
         Height          =   510
         Left            =   2055
         TabIndex        =   19
         Top             =   960
         Width           =   1185
      End
      Begin VB.TextBox txtAnhioSem 
         Height          =   285
         Left            =   750
         TabIndex        =   15
         Top             =   195
         Width           =   690
      End
      Begin VB.TextBox txtMes 
         Height          =   300
         Left            =   3030
         LinkTimeout     =   2
         TabIndex        =   16
         Top             =   195
         Width           =   750
      End
      Begin VB.Label lblAnosemana 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   240
         Left            =   150
         TabIndex        =   21
         Top             =   585
         Width           =   3645
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   135
         TabIndex        =   20
         Top             =   255
         Width           =   330
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Mes :"
         Height          =   195
         Left            =   2085
         TabIndex        =   18
         Top             =   270
         Width           =   390
      End
   End
   Begin VB.TextBox txtDes_Proveedor 
      Height          =   315
      Left            =   2550
      TabIndex        =   9
      Top             =   1620
      Width           =   2445
   End
   Begin VB.TextBox txtCod_Proveedor 
      Height          =   315
      Left            =   1410
      TabIndex        =   8
      Top             =   1620
      Width           =   1095
   End
   Begin VB.TextBox txtDes_Item 
      Height          =   315
      Left            =   2550
      TabIndex        =   7
      Top             =   1245
      Width           =   2445
   End
   Begin VB.TextBox txtCod_Item 
      Height          =   315
      Left            =   1410
      TabIndex        =   6
      Top             =   1245
      Width           =   1095
   End
   Begin VB.OptionButton Option2 
      Caption         =   "Almacen Prendas"
      Height          =   240
      Left            =   2565
      TabIndex        =   1
      Top             =   135
      Width           =   1680
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Almacen Items"
      Height          =   240
      Left            =   360
      TabIndex        =   0
      Top             =   135
      Width           =   1680
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   570
      TabIndex        =   11
      Top             =   2100
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmIngresosValAlm.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MSComCtl2.DTPicker dtpDesde 
      Height          =   330
      Left            =   1410
      TabIndex        =   4
      Top             =   855
      Width           =   1320
      _ExtentX        =   2328
      _ExtentY        =   582
      _Version        =   393216
      CustomFormat    =   "dd/MM/yyyy"
      Format          =   61276163
      CurrentDate     =   39187
   End
   Begin VB.ComboBox cboAlmacen 
      Height          =   315
      Left            =   1410
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   495
      Width           =   3165
   End
   Begin MSComCtl2.DTPicker dtpHasta 
      Height          =   330
      Left            =   2760
      TabIndex        =   5
      Top             =   855
      Width           =   1320
      _ExtentX        =   2328
      _ExtentY        =   582
      _Version        =   393216
      CustomFormat    =   "dd/MM/yyyy"
      Format          =   61276163
      CurrentDate     =   39187
   End
   Begin VB.Label Label4 
      Caption         =   "Proveedor :"
      Height          =   240
      Left            =   120
      TabIndex        =   13
      Top             =   1665
      Width           =   1185
   End
   Begin VB.Label Label3 
      Caption         =   "Item :"
      Height          =   240
      Left            =   105
      TabIndex        =   12
      Top             =   1290
      Width           =   1185
   End
   Begin VB.Label Label2 
      Caption         =   "Rango Fechas"
      Height          =   240
      Left            =   105
      TabIndex        =   10
      Top             =   945
      Width           =   1185
   End
   Begin VB.Label Label1 
      Caption         =   "Almacen"
      Height          =   240
      Left            =   105
      TabIndex        =   2
      Top             =   540
      Width           =   1185
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   4575
      Top             =   2205
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmIngresosValAlm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String, Descripcion As String
Dim sTit As String, strSQL As String, sErr As String, rstAux As ADODB.Recordset

Private Sub cboAlmacen_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub cmdImprimir_Click()
ReporteFacturaGuia
End Sub

Private Sub cmdSalir_Click()
Me.fraDatos.Visible = False
End Sub

Private Sub dtpDesde_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub dtpDesde_LostFocus()
    dtpHasta.MinDate = dtpDesde
    dtpHasta.MaxDate = DateAdd("m", 6, dtpDesde)
End Sub

Private Sub dtpHasta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub Form_Load()
    dtpDesde = Date
    dtpDesde = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "FACTGUIA"
        Me.fraDatos.Visible = True
            Me.txtAnhioSem.SetFocus
    Case "CANCELAR"
        Unload Me
    End Select
End Sub

Private Sub Option1_Click()
    CargaAlmacenes
End Sub

Private Sub Option1_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub Option2_Click()
    CargaAlmacenes
End Sub

Private Sub Option2_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub CargaAlmacenes()
On Error GoTo ErrAlm
    sTit = "Cargar Almacenes por Tipo"
    strSQL = "EXEC TG_MUESTRA_ALMACENES_DISPONIBLES '" & IIf(Option1, "1", "2") & "'"
    cboAlmacen.Clear
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If rstAux.RecordCount > 0 Then rstAux.MoveFirst
    Do Until rstAux.EOF
        cboAlmacen.AddItem rstAux!Almacen
        rstAux.MoveNext
    Loop
    rstAux.Close: Set rstAux = Nothing
    If cboAlmacen.ListCount > 0 Then cboAlmacen.ListIndex = 0
Exit Sub
ErrAlm:
    sErr = err.Description
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\IngresosValAlm.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", IIf(Option1, "1", "2"), cboAlmacen.Text, _
    Format(dtpDesde, "dd/mm/yyyy"), Format(dtpHasta, "dd/mm/yyyy"), _
    txtCod_Item, txtCod_Proveedor, "", cCONNECT
    Set oo = Nothing
Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub

Sub ReporteFacturaGuia()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\IngresosValFacGuia.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", cboAlmacen.Text, Format(Me.txtAnhioSem.Text, "0000"), Format(Me.txtMes.Text, "00"), cCONNECT
    Set oo = Nothing
Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub


Private Sub BuscaProv(opcion As Integer)
On Error GoTo ErrProv
    
    strSQL = "SELECT Cod_Proveedor AS Codigo, Des_Proveedor AS Descripcion " & _
             "FROM LG_PROVEEDOR WHERE "
    txtCod_Proveedor = Trim(txtCod_Proveedor)
    txtDes_Proveedor = Trim(txtDes_Proveedor)
    Select Case opcion
    Case 1: strSQL = strSQL & "Cod_Proveedor LIKE '%" & txtCod_Proveedor & "%'"
    Case 2: strSQL = strSQL & "Des_Proveedor LIKE '%" & txtDes_Proveedor & "%'"
    End Select
    
    Set frmBusqGeneral.oparent = Me
    frmBusqGeneral.sQuery = strSQL
    frmBusqGeneral.CARGAR_DATOS
    frmBusqGeneral.DGridLista.Columns("Codigo").Width = 1155
    frmBusqGeneral.DGridLista.Columns("Descripcion").Width = 5040
    Set rstAux = frmBusqGeneral.DGridLista.ADORecordset
    If rstAux.RecordCount > 1 Then frmBusqGeneral.Show vbModal
    If rstAux.RecordCount = 1 Then frmBusqGeneral.CmdAceptar_Click
    
    If Codigo <> "" Then
        txtCod_Proveedor = Codigo
        txtDes_Proveedor = Descripcion
    End If
    
    Codigo = ""
    Descripcion = ""
    rstAux.Close: Set rstAux = Nothing
Exit Sub
ErrProv:
    sErr = err.Description
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

Private Sub BuscaItem(opcion As Integer)
On Error GoTo ErrProv
    
    sTit = "Busqueda de Item"
    
    txtCod_Item = Trim(txtCod_Item)
    txtDes_Item = Trim(txtDes_Item)
    
    strSQL = "EXEC LG_SM_BUSCA_ITEM " & opcion & ", '" & txtCod_Item & "', '" & _
             txtDes_Item & "'"
    
    Set frmBusqGeneral.oparent = Me
    frmBusqGeneral.sQuery = strSQL
    frmBusqGeneral.CARGAR_DATOS
    frmBusqGeneral.DGridLista.Columns("Codigo").Width = 960
    frmBusqGeneral.DGridLista.Columns("Descripcion").Width = 5040
    Set rstAux = frmBusqGeneral.DGridLista.ADORecordset
    If rstAux.RecordCount > 1 Then frmBusqGeneral.Show vbModal
    If rstAux.RecordCount = 1 Then frmBusqGeneral.CmdAceptar_Click
    
    If Codigo <> "" Then
        txtCod_Item = Codigo
        txtDes_Item = Trim(Descripcion)
    End If
    
    Codigo = ""
    Descripcion = ""
Exit Sub
ErrProv:
    sErr = err.Description
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If CDbl(Me.txtAnhioSem.Text) < 1990 Or Trim(Me.txtAnhioSem.Text) = "" Then
            MsgBox "Ingrese el Año correctamente", vbApplicationModal
        Else
            Me.txtAnhioSem.Text = Format(Trim(Me.txtAnhioSem.Text), "0000")
            Me.txtMes.SetFocus
        End If
    End If
End Sub
Private Sub txtMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If CDbl(Me.txtMes.Text) < 0 Or CDbl(Me.txtMes.Text) > 13 Or Trim(Me.txtMes.Text) = "" Then
            MsgBox "Ingrese el Mes Correctamente", vbApplicationModal
        Else
            Me.txtMes.Text = Format(Trim(Me.txtMes.Text), "00")
            Me.cmdImprimir.SetFocus
        End If
    End If
End Sub


Private Sub txtCod_Item_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        If Not IsNumeric(Left(txtCod_Item, 2)) Then _
        txtCod_Item = CompletaCodigo(Trim(txtCod_Item), 8, 2)
        BuscaItem 1
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtCod_Proveedor_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaProv 1
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtDes_Item_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaItem 2
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtDes_Proveedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaProv 2
        SendKeys "{TAB}"
    End If
End Sub

