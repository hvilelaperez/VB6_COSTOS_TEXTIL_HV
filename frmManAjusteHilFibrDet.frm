VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmManAjusteHilFibrDet 
   Caption         =   "Fibra Teñida Detalle"
   ClientHeight    =   5280
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9810
   LinkTopic       =   "Form1"
   ScaleHeight     =   5280
   ScaleWidth      =   9810
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   855
      Left            =   1920
      TabIndex        =   2
      Top             =   4320
      Width           =   6015
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   480
         TabIndex        =   3
         Top             =   240
         Width           =   4995
         _ExtentX        =   8811
         _ExtentY        =   900
         Custom          =   $"frmManAjusteHilFibrDet.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Detalle"
      Height          =   3735
      Left            =   240
      TabIndex        =   0
      Top             =   600
      Width           =   9375
      Begin GridEX20.GridEX GridEX1 
         Height          =   3375
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   9135
         _ExtentX        =   16113
         _ExtentY        =   5953
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmManAjusteHilFibrDet.frx":012C
         Column(2)       =   "frmManAjusteHilFibrDet.frx":01F4
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmManAjusteHilFibrDet.frx":0298
         FormatStyle(2)  =   "frmManAjusteHilFibrDet.frx":03D0
         FormatStyle(3)  =   "frmManAjusteHilFibrDet.frx":0480
         FormatStyle(4)  =   "frmManAjusteHilFibrDet.frx":0534
         FormatStyle(5)  =   "frmManAjusteHilFibrDet.frx":060C
         FormatStyle(6)  =   "frmManAjusteHilFibrDet.frx":06C4
         ImageCount      =   0
         PrinterProperties=   "frmManAjusteHilFibrDet.frx":07A4
      End
   End
   Begin VB.Label Label1 
      Caption         =   "Detalle por Hilado"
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
      Left            =   3600
      TabIndex        =   4
      Top             =   240
      Width           =   2535
   End
End
Attribute VB_Name = "frmManAjusteHilFibrDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public i As Integer
Public anio As String
Public mes As String
Public hilado As String
Public opcion As String
Public codigo As String
Public descripcion As String

Private Sub Form_Load()
CARGA_GRID
End Sub


Sub CARGA_GRID()
On Error GoTo ErrCargaGrid
    strSQL = "EXEC HI_MAN_COSTOS_AJUSTE_HILANDERIA_FIBRA_TENIDO_DETALLE 'V','" & anio & "','" & mes & "','','','" & hilado & "',0"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    
    GridEX1.Columns("Ano").Width = 1000
    GridEX1.Columns("Ano").Caption = "Año"
    
    GridEX1.Columns("Mes").Width = 1000
    GridEX1.Columns("Mes").Caption = "Mes"
    
    GridEX1.Columns("cod_concepto").Width = 1000
    GridEX1.Columns("cod_concepto").Caption = "Codigo"
    
    GridEX1.Columns("des_concepto").Width = 1500
    GridEX1.Columns("des_concepto").Caption = "Concepto"
    
    GridEX1.Columns("cod_hilado").Width = 1500
    GridEX1.Columns("cod_hilado").Caption = "Hilado"
    
    GridEX1.Columns("soles_dice").Width = 1000
    GridEX1.Columns("soles_dice").Caption = "Soles Dice"
    
    GridEX1.Columns("soles_Debe").Width = 1000
    GridEX1.Columns("soles_Debe").Caption = "Soles Debe"
    
    GridEX1.AllowEdit = False
Exit Sub
ErrCargaGrid:
ErrorHandler err, "Carga_Grid"
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    With frmAdicAjusteHilFibrDet
         .opcion = "adicionar"
         .txtAno.Text = anio
         .txtMes.Text = mes
         .txtCodHilado.Text = hilado
         .CargarDatos
    End With
    frmAdicAjusteHilFibrDet.Show 1
    CARGA_GRID
    GridEX1.RowSelected(i) = True
    
    
 Case "MODIFICAR"
 With frmAdicAjusteHilFibrDet
         .opcion = "modificar"
         .txtAno.Text = GridEX1.Value(GridEX1.Columns("ano").Index)
         .txtMes.Text = GridEX1.Value(GridEX1.Columns("mes").Index)
         .txtConcepto.Text = GridEX1.Value(GridEX1.Columns("cod_concepto").Index)
         .txtDesConcepto.Text = GridEX1.Value(GridEX1.Columns("des_concepto").Index)
         .txtCodHilado.Text = GridEX1.Value(GridEX1.Columns("cod_hilado").Index)
         .txtSoles.Text = GridEX1.Value(GridEX1.Columns("soles_debe").Index)
          '.txtDolares.Text = GridEX1.Value(GridEX1.Columns("soles_debe").Index)
         .CargarDatos
    End With
    frmAdicAjusteHilFibrDet.Show 1
    CARGA_GRID
    GridEX1.RowSelected(i) = True
   
    
Case "ELIMINAR"
Dim valor As String
valor = MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbInformation + vbYesNo, "Mensaje")
If valor = vbYes Then
   eliminar
   CARGA_GRID
   GridEX1.RowSelected(i) = True
End If
Case "SALIR"
    Unload Me
End Select
End Sub


Sub eliminar()
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim proc As String
    Screen.MousePointer = vbHourglass
    
     
    strSQL = "EXEC HI_MAN_COSTOS_AJUSTE_HILANDERIA_FIBRA_TENIDO_DETALLE 'D','" & GridEX1.Value(GridEX1.Columns("ano").Index) & "','" & GridEX1.Value(GridEX1.Columns("mes").Index) & "','" & GridEX1.Value(GridEX1.Columns("cod_concepto").Index) & "','" & GridEX1.Value(GridEX1.Columns("des_concepto").Index) & "','" & GridEX1.Value(GridEX1.Columns("cod_hilado").Index) & "'," & GridEX1.Value(GridEX1.Columns("soles_debe").Index) & ""
    

    ExecuteSQL cCONNECT, strSQL

    
    Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
  Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler err, "Salvar_Datos"
       
End Sub


Private Sub GridEX1_Click()
   i = GridEX1.Row
End Sub
