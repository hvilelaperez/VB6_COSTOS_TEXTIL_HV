VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmManAjusteHilFibr 
   Caption         =   "Fibra Teñida"
   ClientHeight    =   7950
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9900
   LinkTopic       =   "Form1"
   ScaleHeight     =   7950
   ScaleWidth      =   9900
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   4215
      Left            =   0
      TabIndex        =   12
      Top             =   2640
      Width           =   9855
      Begin GridEX20.GridEX GridEX1 
         Height          =   3855
         Left            =   120
         TabIndex        =   13
         Top             =   240
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   6800
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmManAjusteHilFibr.frx":0000
         Column(2)       =   "frmManAjusteHilFibr.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmManAjusteHilFibr.frx":016C
         FormatStyle(2)  =   "frmManAjusteHilFibr.frx":02A4
         FormatStyle(3)  =   "frmManAjusteHilFibr.frx":0354
         FormatStyle(4)  =   "frmManAjusteHilFibr.frx":0408
         FormatStyle(5)  =   "frmManAjusteHilFibr.frx":04E0
         FormatStyle(6)  =   "frmManAjusteHilFibr.frx":0598
         ImageCount      =   0
         PrinterProperties=   "frmManAjusteHilFibr.frx":0678
      End
   End
   Begin VB.Frame Frame2 
      Height          =   855
      Left            =   1080
      TabIndex        =   10
      Top             =   6960
      Width           =   7335
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   600
         TabIndex        =   5
         Top             =   240
         Width           =   6255
         _ExtentX        =   11033
         _ExtentY        =   900
         Custom          =   $"frmManAjusteHilFibr.frx":0850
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
      Height          =   2655
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   9855
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   1320
         MaxLength       =   4
         ScrollBars      =   2  'Vertical
         TabIndex        =   0
         Top             =   1440
         Width           =   1005
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   495
         Left            =   8280
         TabIndex        =   4
         Top             =   1320
         Width           =   1215
      End
      Begin VB.TextBox txtDesHilado 
         Height          =   285
         Left            =   2760
         TabIndex        =   3
         Top             =   1920
         Width           =   4350
      End
      Begin VB.TextBox txtCodHilado 
         Height          =   285
         Left            =   1320
         TabIndex        =   2
         Top             =   1920
         Width           =   1365
      End
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   3360
         MaxLength       =   2
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   1440
         Width           =   645
      End
      Begin VB.Label Label5 
         Caption         =   "Fibra Teñida"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3840
         TabIndex        =   14
         Top             =   600
         Width           =   1815
      End
      Begin VB.Label Label2 
         Caption         =   "Mantenimiento Costos de Produccion"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2160
         TabIndex        =   11
         Top             =   240
         Width           =   4935
      End
      Begin VB.Label Label1 
         Caption         =   "Año :"
         Height          =   225
         Left            =   600
         TabIndex        =   9
         Top             =   1440
         Width           =   720
      End
      Begin VB.Label Label3 
         Caption         =   "Hilado :"
         Height          =   255
         Left            =   600
         TabIndex        =   8
         Top             =   1920
         Width           =   735
      End
      Begin VB.Label Label4 
         Caption         =   "Mes :"
         Height          =   225
         Left            =   2760
         TabIndex        =   7
         Top             =   1440
         Width           =   720
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   9240
      Top             =   7200
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmManAjusteHilFibr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public i As Integer
Public anio As String
Public opcion As String
Public codigo As String
Public descripcion As String
Public flag As Boolean


Private Sub btnBuscar_Click()
busquedaEspecifica
flag = True
End Sub
 

Sub busquedaEspecifica()
Dim subcadena As String
Dim cadena As String

subcadena = ""

If txtAno.Text <> "" Then
subcadena = subcadena & " and  A.ANO = '" & Trim(txtAno.Text) & "' "
End If


If txtMes.Text <> "" Then
subcadena = subcadena & " and A.MES = '" & Trim(txtMes.Text) & "' "
End If



If txtCodHilado.Text <> "" Then
subcadena = subcadena & " and A.COD_HILADO like '" & Trim(txtCodHilado.Text) & "%' "
End If



If txtDesHilado.Text <> "" Then
subcadena = subcadena & " and B.Descripcion like '" & Trim(txtDesHilado.Text) & "%' "
End If



subcadena = subcadena & " ORDER BY A.ANO, A.MES"



cadena = "SELECT A.ANO, A.MES, A.COD_HILADO, B.Descripcion, A.KILOS, A.SOLES, A.DOLARES FROM COSTOS_AJUSTE_HILANDERIA_FIBRA_TENIDA_CABECERA A, HI_HILADOS B WHERE A.COD_HILADO = B.COD_HILADO "

cadena = cadena & subcadena

On Error GoTo ErrCargaGrid
    strSQL = cadena
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    
Call formato
Exit Sub
ErrCargaGrid:
ErrorHandler err, "Carga_Grid"
End Sub

Private Sub Form_Load()
txtAno.Text = Year(Date)
txtMes.Text = Format(Date, "MM")
CARGA_GRID
Dim sSeguridad  As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt1.FunctionsUser = sSeguridad
flag = False
End Sub


Sub formato()
    GridEX1.Columns("Ano").Width = 1000
    GridEX1.Columns("Ano").Caption = "Año"
    
    GridEX1.Columns("Mes").Width = 1000
    GridEX1.Columns("Mes").Caption = "Mes"
    
    GridEX1.Columns("cod_hilado").Width = 1200
    GridEX1.Columns("cod_hilado").Caption = "Hilado"
    
    GridEX1.Columns("descripcion").Width = 3000
    GridEX1.Columns("descripcion").Caption = "Descripcion"
    
    GridEX1.Columns("kilos").Width = 800
    GridEX1.Columns("kilos").Caption = "Kilos"
    
    GridEX1.Columns("soles").Width = 800
    GridEX1.Columns("soles").Caption = "Soles"
    
    GridEX1.Columns("dolares").Width = 800
    GridEX1.Columns("dolares").Caption = "Dolares"
    
    
    GridEX1.AllowEdit = False
End Sub

Sub CARGA_GRID()
On Error GoTo ErrCargaGrid
    strSQL = "EXEC HI_MAN_COSTOS_AJUSTE_HILANDERIA_FIBRA_TENIDO_CABECERA 'V','','','',0,0,0"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
Call formato

Exit Sub
ErrCargaGrid:
ErrorHandler err, "Carga_Grid"
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    With frmAdicAjusteHilFibr
         .opcion = "adicionar"
         .txtAno.Text = txtAno.Text
         .txtMes.Text = txtMes.Text
         .cargarDatos
    End With
    frmAdicAjusteHilFibr.Show 1

    If flag = True Then
        busquedaEspecifica
    Else
        CARGA_GRID
    End If
       
    GridEX1.RowSelected(i) = True
    
Case "MODIFICAR"
    With frmAdicAjusteHilFibr
         .opcion = "modificar"
         .txtAno.Text = GridEX1.Value(GridEX1.Columns("ano").Index)
         .txtMes.Text = GridEX1.Value(GridEX1.Columns("mes").Index)
         .txtCodHilado.Text = GridEX1.Value(GridEX1.Columns("cod_hilado").Index)
         .txtKilos.Text = GridEX1.Value(GridEX1.Columns("kilos").Index)
         .txtSoles.Text = GridEX1.Value(GridEX1.Columns("soles").Index)
         .txtDolares.Text = GridEX1.Value(GridEX1.Columns("dolares").Index)
         .cargarDatos
    End With
    frmAdicAjusteHilFibr.Show 1

    If flag = True Then
        busquedaEspecifica
    Else
        CARGA_GRID
    End If

    GridEX1.RowSelected(i) = True
    
Case "ELIMINAR"
Dim valor As String
valor = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
If valor = vbYes Then
   eliminar
 
    If flag = True Then
        busquedaEspecifica
    Else
        CARGA_GRID
    End If
  
   GridEX1.RowSelected(i) = True
End If

Case "VERDET"
    With frmManAjusteHilFibrDet
    .anio = GridEX1.Value(GridEX1.Columns("ano").Index)
    .mes = GridEX1.Value(GridEX1.Columns("mes").Index)
    .hilado = GridEX1.Value(GridEX1.Columns("cod_hilado").Index)
    .CARGA_GRID
    End With
    frmManAjusteHilFibrDet.Show 1
    
    If flag = True Then
        busquedaEspecifica
    Else
        CARGA_GRID
    End If

    GridEX1.RowSelected(i) = True

Case "SALIR"
    Unload Me
End Select

End Sub







Private Sub GridEX1_Click()
   i = GridEX1.Row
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
 If KeyAscii = vbKeyReturn And txtCodHilado <> "" Then
        If RTrim(txtCodHilado.Text) = "" Then
            BUSCA_HILADO 3
        Else
            BUSCA_HILADO 1
        End If
        btnBuscar.SetFocus
    End If

 If KeyAscii = vbKeyReturn And txtCodHilado = "" Then
        BUSCA_HILADO 4
        btnBuscar.SetFocus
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


Sub eliminar()
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim proc As String
    Screen.MousePointer = vbHourglass
    
     
    strSQL = "EXEC HI_MAN_COSTOS_AJUSTE_HILANDERIA_FIBRA_TENIDO_CABECERA 'D','" & GridEX1.Value(GridEX1.Columns("ano").Index) & "','" & GridEX1.Value(GridEX1.Columns("mes").Index) & "','" & GridEX1.Value(GridEX1.Columns("cod_hilado").Index) & "',0,0,0"
    

    ExecuteSQL cCONNECT, strSQL

    
    Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
  Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler err, "Salvar_Datos"
       
End Sub


Private Sub txtDesHilado_GotFocus()
SelectionText txtDesHilado
End Sub

Private Sub txtDesHilado_KeyPress(KeyAscii As Integer)
 If KeyAscii = vbKeyReturn And txtDesHilado <> "" Then
        BUSCA_HILADO 4
        btnBuscar.SetFocus
 End If
End Sub



Private Sub txtMes_GotFocus()
SelectionText txtMes
End Sub

Private Sub txtMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
btnBuscar.SetFocus
End If
End Sub
