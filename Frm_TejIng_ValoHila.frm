VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_TejIng_ValoHila 
   Caption         =   "Tejeduria Ingresos Valorizados - Hilado"
   ClientHeight    =   2580
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4635
   LinkTopic       =   "Form1"
   ScaleHeight     =   2580
   ScaleWidth      =   4635
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   2490
      TabIndex        =   7
      Top             =   2040
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Aceptar"
      Height          =   375
      Left            =   810
      TabIndex        =   6
      Top             =   2040
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4335
      Begin VB.Frame fraItem 
         Height          =   645
         Left            =   360
         TabIndex        =   3
         Top             =   840
         Width           =   3600
         Begin MSComCtl2.DTPicker DtDesde 
            Height          =   315
            Left            =   1200
            TabIndex        =   4
            Top             =   240
            Width           =   1830
            _ExtentX        =   3228
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "yyyy MMM"
            Format          =   59113475
            CurrentDate     =   37273
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Desde:"
            Height          =   195
            Index           =   0
            Left            =   480
            TabIndex        =   5
            Top             =   240
            Width           =   510
         End
      End
      Begin VB.ComboBox Cbo_Almacen 
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   2895
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   2
         Top             =   300
         Width           =   615
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3960
      Top             =   2040
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_TejIng_ValoHila"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstAux As ADODB.Recordset
Dim bFillingAlm As Boolean

Private Sub FillAlmacen()
Dim strSQL As String
On Error GoTo fin
    bFillingAlm = True
    strSQL = "Select Cod_Almacen + ' -' + Nom_Almacen as Almacen from lg_almacen where tip_item = 'T' and tip_presentacion = 'C'"
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then .MoveFirst
    Cbo_Almacen.Clear
    Do Until .EOF
        Cbo_Almacen.AddItem !Almacen
        .MoveNext
    Loop
    End With
    bFillingAlm = False
    If Cbo_Almacen.ListCount > 0 Then Cbo_Almacen.ListIndex = 0
Exit Sub
fin:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cargar Almacenes"
End Sub


Private Sub Command1_Click()
Dim Ano As String
Dim Mes As String
Dim Cod_Almacen As String
Dim Adors As New ADODB.Recordset
Dim stSQL As String
Dim uu As Object
Dim sEmpresa As String
On Error GoTo Fall

Ano = Format(DtDesde, "yyyy")
Mes = Format(DtDesde, "mm")
Cod_Almacen = Mid(Me.Cbo_Almacen.Text, 1, 2)

sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
stSQL = "tx_muestra_movimientos_tejeduria_incluyendo_valorizacion_hilado '" & Cod_Almacen & "','" & Ano & "','" & Mes & "'"
Set Adors = CargarRecordSetDesconectado(stSQL, cCONNECT)

Set uu = CreateObject("excel.Application")
    uu.workbooks.Open vRuta & "\RptTeje_IngresosValorizados.XLT"
    uu.Visible = True
    uu.displayAlerts = False
    uu.run "Reporte", Adors, sEmpresa
Set uu = Nothing
Exit Sub
Fall:
Set uu = Nothing
errores err.Description
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Form_Load()
FillAlmacen
DtDesde.Value = Date
End Sub
