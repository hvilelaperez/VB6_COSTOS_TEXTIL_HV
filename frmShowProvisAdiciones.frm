VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmShowProvisAdiciones 
   Caption         =   "Provisiones Adicionales para RRHH"
   ClientHeight    =   7605
   ClientLeft      =   120
   ClientTop       =   420
   ClientWidth     =   13470
   LinkTopic       =   "Form1"
   ScaleHeight     =   7605
   ScaleWidth      =   13470
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtTipo_Provision 
      Height          =   285
      Left            =   3840
      TabIndex        =   2
      Top             =   120
      Width           =   495
   End
   Begin VB.TextBox TxtDes_Tipo_Provision 
      Height          =   285
      Left            =   4440
      TabIndex        =   7
      Top             =   120
      Width           =   3600
   End
   Begin VB.TextBox txtAno 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   1425
      MaxLength       =   4
      TabIndex        =   0
      Top             =   120
      Width           =   540
   End
   Begin VB.TextBox txtPeriodo 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   2040
      MaxLength       =   2
      TabIndex        =   1
      Top             =   120
      Width           =   360
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6615
      Left            =   240
      TabIndex        =   6
      Top             =   720
      Width           =   11640
      _ExtentX        =   20532
      _ExtentY        =   11668
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      DatabaseName    =   " "
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmShowProvisAdiciones.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      IntProp5        =   " "
      ColumnsCount    =   4
      Column(1)       =   "frmShowProvisAdiciones.frx":0352
      Column(2)       =   "frmShowProvisAdiciones.frx":041A
      Column(3)       =   "frmShowProvisAdiciones.frx":04BE
      Column(4)       =   "frmShowProvisAdiciones.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowProvisAdiciones.frx":063E
      FormatStyle(2)  =   "frmShowProvisAdiciones.frx":0776
      FormatStyle(3)  =   "frmShowProvisAdiciones.frx":0826
      FormatStyle(4)  =   "frmShowProvisAdiciones.frx":08DA
      FormatStyle(5)  =   "frmShowProvisAdiciones.frx":09B2
      FormatStyle(6)  =   "frmShowProvisAdiciones.frx":0A6A
      FormatStyle(7)  =   "frmShowProvisAdiciones.frx":0B4A
      FormatStyle(8)  =   "frmShowProvisAdiciones.frx":1002
      ImageCount      =   1
      ImagePicture(1) =   "frmShowProvisAdiciones.frx":144E
      PrinterProperties=   "frmShowProvisAdiciones.frx":17A0
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   495
      Left            =   12120
      TabIndex        =   3
      Top             =   0
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   873
      Custom          =   "0~0~BUSCAR~True~True~&Buscar~0~0~1~~0~False~False~&Buscar~"
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   2370
      Left            =   12120
      TabIndex        =   4
      Top             =   840
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   4180
      Custom          =   $"frmShowProvisAdiciones.frx":1978
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   550
      ControlSeparator=   50
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   7080
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label2 
      Caption         =   "Tipo Provisión:"
      Height          =   450
      Left            =   3000
      TabIndex        =   8
      Tag             =   "Document Type"
      Top             =   120
      Width           =   735
   End
   Begin VB.Label Label1 
      Caption         =   "Año / Período:"
      Height          =   210
      Left            =   240
      TabIndex        =   5
      Tag             =   "Document Type"
      Top             =   150
      Width           =   1230
   End
End
Attribute VB_Name = "frmShowProvisAdiciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Public oParent As Object
Public codigo As String
Public descripcion As String
Public TipoAdd As String
Dim strSQL As String
Dim rstAux As ADODB.Recordset

Private Sub Form_Load()
    txtAno = Year(Date)
    txtPeriodo = StrZero(Month(Date), 2)
    
    Me.FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            If txtAno.Text = "" Then
                Aviso "Debe seleccionar año", 1
                Exit Sub
            End If
        
            If txtPeriodo.Text = "" Then
                Aviso "Debe seleccionar periodo ", 1
                Exit Sub
            End If
        
            If TxtTipo_Provision.Text = "" Then
                Aviso "Debe seleccionar Tipo de Procision", 1
                Exit Sub
            End If
            Load frmProvisAdicionales
            frmProvisAdicionales.sACCION = "I"
            Set frmProvisAdicionales.oParent = Me
            frmProvisAdicionales.sAno = txtAno.Text
            frmProvisAdicionales.speriodo = txtPeriodo.Text
            frmProvisAdicionales.sTipo_Provision = TxtTipo_Provision.Text
            frmProvisAdicionales.Show vbModal
            Set frmProvisAdicionales = Nothing
        Case "MODIFICAR"
            Load frmProvisAdicionales
            frmProvisAdicionales.sACCION = "U"
            Set frmProvisAdicionales.oParent = Me
            frmProvisAdicionales.sAno = txtAno.Text
            frmProvisAdicionales.speriodo = txtPeriodo.Text
            frmProvisAdicionales.sTipo_Provision = TxtTipo_Provision.Text
            frmProvisAdicionales.Txtcod_Fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
            frmProvisAdicionales.Txt_Centro = GridEX1.Value(GridEX1.Columns("cod_cencost").Index)
            frmProvisAdicionales.Txt_Descosto = GridEX1.Value(GridEX1.Columns("des_cencost").Index)
            frmProvisAdicionales.Txt_Tipo = GridEX1.Value(GridEX1.Columns("tip_planilla").Index)
            'frmProvisAdicionales.Txt_Planilla = GridEX1.Value(frmShowCN_DocumCtaCte.GridEX1.Columns("cod_cencost").Index)
            frmProvisAdicionales.txtCuenta = GridEX1.Value(GridEX1.Columns("cod_ctacont").Index)
            frmProvisAdicionales.txtDes_Cuenta = GridEX1.Value(GridEX1.Columns("des_ctacont").Index)
            frmProvisAdicionales.txtSoles = GridEX1.Value(GridEX1.Columns("imp_soles").Index)
            frmProvisAdicionales.txtDolares = GridEX1.Value(GridEX1.Columns("imp_dolares").Index)
            frmProvisAdicionales.txtGlosa = GridEX1.Value(GridEX1.Columns("glosa").Index)
            frmProvisAdicionales.Show vbModal
            Set frmProvisAdicionales = Nothing
            
        Case "ELIMINAR"
            Load frmProvisAdicionales
            frmProvisAdicionales.sACCION = "D"
            Set frmProvisAdicionales.oParent = Me
            frmProvisAdicionales.sAno = txtAno.Text
            frmProvisAdicionales.speriodo = txtPeriodo.Text
            frmProvisAdicionales.sTipo_Provision = TxtTipo_Provision.Text
            frmProvisAdicionales.Txtcod_Fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
            frmProvisAdicionales.Txt_Centro = GridEX1.Value(GridEX1.Columns("cod_cencost").Index)
            frmProvisAdicionales.Txt_Descosto = GridEX1.Value(GridEX1.Columns("des_cencost").Index)
            frmProvisAdicionales.Txt_Tipo = GridEX1.Value(GridEX1.Columns("tip_planilla").Index)
            'frmProvisAdicionales.Txt_Planilla = GridEX1.Value(frmShowCN_DocumCtaCte.GridEX1.Columns("cod_cencost").Index)
            frmProvisAdicionales.txtCuenta = GridEX1.Value(GridEX1.Columns("cod_ctacont").Index)
            frmProvisAdicionales.txtDes_Cuenta = GridEX1.Value(GridEX1.Columns("des_ctacont").Index)
            frmProvisAdicionales.txtSoles = GridEX1.Value(GridEX1.Columns("imp_soles").Index)
            frmProvisAdicionales.txtDolares = GridEX1.Value(GridEX1.Columns("imp_dolares").Index)
            frmProvisAdicionales.txtGlosa = GridEX1.Value(GridEX1.Columns("glosa").Index)
            frmProvisAdicionales.Show vbModal
            Set frmProvisAdicionales = Nothing
            
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub


Public Function Buscar() As Boolean
On Error GoTo errores
Dim sSQL As String
Dim vBookmark As Variant

sSQL = "COSTOS_Muestra_Provisiones_ADICIONALES '$','$','$'"
sSQL = VBsprintf(sSQL, txtAno.Text, txtPeriodo.Text, TxtTipo_Provision.Text)

vBookmark = GridEX1.Row
GridEX1.ClearFields

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.Row = vBookmark

GridEX1.ContinuousScroll = True

GridEX1.FrozenColumns = 2


GridEX1.Columns("DES_TIPO_PROVISION").Width = 1000
GridEX1.Columns("SUFIJO_CONTABLE").Width = 400
GridEX1.Columns("Tip_Planilla").Width = 400
GridEX1.Columns("Cod_Fabrica").Width = 500
GridEX1.Columns("Cod_Cencost").Width = 1500
GridEX1.Columns("DES_CENCOST").Width = 2000
GridEX1.Columns("Cod_Ctacont").Width = 1000
GridEX1.Columns("DES_CTACONT").Width = 2000
GridEX1.Columns("Imp_Soles").Width = 1200
GridEX1.Columns("Imp_Dolares").Width = 1200
GridEX1.Columns("GLOSA").Width = 2500

GridEX1.Columns("TIPO_PROVISION").Caption = "Tipo Provision"
GridEX1.Columns("DES_TIPO_PROVISION").Caption = "Descrip.Provision"
GridEX1.Columns("SUFIJO_CONTABLE").Caption = "Sufijo Contable"
GridEX1.Columns("Tip_Planilla").Caption = "Tipo Planilla"
GridEX1.Columns("Cod_Fabrica").Caption = "Fabrica"
GridEX1.Columns("Cod_Cencost").Caption = "C.Costo"
GridEX1.Columns("DES_CENCOST").Caption = "Descrip.C.Costo"
GridEX1.Columns("Cod_Ctacont").Caption = "Cuenta"

GridEX1.Columns("DES_CTACONT").Caption = "Descrip.Cta"
GridEX1.Columns("Imp_Soles").Caption = "Imp.Soles"
GridEX1.Columns("Imp_Dolares").Caption = "Imp.Dolares"
GridEX1.Columns("GLOSA").Caption = "Glosa"



Exit Function

errores:
    errores err.Number
End Function

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
Cancel = True
End Sub


Private Sub txtAno_GotFocus()
SelectionText txtAno
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub


Private Sub txtPeriodo_GotFocus()
    SelectionText txtPeriodo
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If txtPeriodo.Text <> "" Then
            txtPeriodo = StrZero(txtPeriodo, 2)
            TxtTipo_Provision.SetFocus
        Else
            BUSCA_PERIODOS_TRABAJO
        End If
    End If
End Sub


Private Sub BUSCA_PERIODOS_TRABAJO()
On Error GoTo errx
Dim strSQL  As String

    strSQL = " CN_MUESTRA_PERIODOS_TRABAJO '" & txtAno.Text & "'"
                    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSQL
        .Cargar_Datos
        Set .oParent = Me
        
        .DGridLista.Columns("Periodo").Caption = "Periodo"
        .DGridLista.Columns("Nom_Periodo").Caption = "Nomre de Periodo"
        
        .DGridLista.Columns("Nom_Periodo").Width = 4800
                
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        Else
            codigo = .DGridLista.Value(.DGridLista.Columns("Periodo").Index)
            descripcion = .DGridLista.Value(.DGridLista.Columns("Nom_Periodo").Index)
        End If
            
        
        If .DGridLista.RowCount > 0 And Not .bCancel Then
            txtPeriodo = codigo
            TxtTipo_Provision.SetFocus
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub

Private Sub TxtTipo_Provision_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Call Busca_Tipo_Provision("1")
    End If
End Sub


Sub Busca_Tipo_Provision(Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim iCol As Long

Set oTipo.oParent = Me

If Tipo = "1" Then
    strSQL = "SELECT tipo_provision as Codigo, des_tipo_provision as Descripcion from cn_tipo_provision_contable where tipo_provision like '" & Trim(TxtTipo_Provision.Text) & "%'"
Else
    strSQL = "SELECT tipo_provision as Codigo, des_tipo_provision as Descripcion from cn_tipo_provision_contable where des_tipo_provision like '%" & Trim(TxtDes_Tipo_Provision.Text) & "%'"
End If
With oTipo
    Set .oParent = Me
    .sQuery = strSQL
    .Cargar_Datos
    .Caption = "Selccionar Tipo Provisión"
    codigo = ".."
    Set rstAux = .DGridLista.ADORecordset
    
    .DGridLista.Columns("Codigo").Width = 700
    .DGridLista.Columns("Descripcion").Width = 5000

    
    If rstAux.RecordCount = 1 Then
        codigo = Trim(rstAux!codigo)
        descripcion = Trim(rstAux!descripcion)
    End If
    
    If rstAux.RecordCount > 1 Then .Show vbModal
    
    If codigo <> "" And rstAux.RecordCount > 0 Then
        TxtTipo_Provision = codigo
        TxtDes_Tipo_Provision = descripcion
        
        FunctButt2.SetFocus
    End If
End With

codigo = "": descripcion = ""
Unload oTipo
Set oTipo = Nothing
rstAux.Close
Set rstAux = Nothing
End Sub



Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Key & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
    
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Key & Chr(34) & ").CAPTION = " & Chr(34) & CStr(GridEX1.Columns(i).Key) & Chr(34)
    Next
End Sub
