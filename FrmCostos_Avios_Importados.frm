VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmCostos_Avios_Importados 
   Caption         =   "Costos_Avios_Importados"
   ClientHeight    =   6300
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8070
   LinkTopic       =   "Form1"
   ScaleHeight     =   6300
   ScaleWidth      =   8070
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2040
      TabIndex        =   7
      Top             =   5760
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"FrmCostos_Avios_Importados.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   615
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   8055
      Begin VB.Label LblNom_Fabrica 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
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
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1560
         TabIndex        =   6
         Top             =   240
         Width           =   2775
      End
      Begin VB.Label LblFabrica 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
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
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   960
         TabIndex        =   5
         Top             =   240
         Width           =   615
      End
      Begin VB.Label LblCod_OrdPro 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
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
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   5040
         TabIndex        =   4
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Np:"
         Height          =   195
         Left            =   4560
         TabIndex        =   3
         Top             =   285
         Width           =   255
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica: "
         Height          =   195
         Left            =   240
         TabIndex        =   2
         Top             =   280
         Width           =   615
      End
   End
   Begin GridEX20.GridEX gexLista 
      Height          =   4935
      Left            =   0
      TabIndex        =   0
      Top             =   720
      Width           =   8025
      _ExtentX        =   14155
      _ExtentY        =   8705
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmCostos_Avios_Importados.frx":00EA
      Column(2)       =   "FrmCostos_Avios_Importados.frx":01B2
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmCostos_Avios_Importados.frx":0256
      FormatStyle(2)  =   "FrmCostos_Avios_Importados.frx":038E
      FormatStyle(3)  =   "FrmCostos_Avios_Importados.frx":043E
      FormatStyle(4)  =   "FrmCostos_Avios_Importados.frx":04F2
      FormatStyle(5)  =   "FrmCostos_Avios_Importados.frx":05CA
      FormatStyle(6)  =   "FrmCostos_Avios_Importados.frx":0682
      ImageCount      =   0
      PrinterProperties=   "FrmCostos_Avios_Importados.frx":0762
   End
End
Attribute VB_Name = "FrmCostos_Avios_Importados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "DETALLE"
    Load FrmCostos_Avios_Importados_Detalle
    FrmCostos_Avios_Importados_Detalle.vCod_Fabrica = Me.LblFabrica
    FrmCostos_Avios_Importados_Detalle.vCod_OrdPro = Me.LblCod_OrdPro
    FrmCostos_Avios_Importados_Detalle.vCod_Item = gexLista.Value(gexLista.Columns("codigo").Index)
    FrmCostos_Avios_Importados_Detalle.Caption = FrmCostos_Avios_Importados_Detalle.Caption & Space(1) & gexLista.Value(gexLista.Columns("codigo").Index)
    FrmCostos_Avios_Importados_Detalle.CARGA_GRID
    FrmCostos_Avios_Importados_Detalle.Show vbModal
    Set FrmCostos_Avios_Importados_Detalle = Nothing
Case "SALIR"
    Unload Me
End Select
End Sub

Sub CARGA_GRID()
On Error GoTo errCarga_Grid
strSQL = "EXEC CT_MUESTRA_COSTO_AVIOS_IMPORTADOS_NP '" & LblFabrica.Caption & "','" & LblCod_OrdPro.Caption & "'"
Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

gexLista.Columns("Codigo").Width = 900
gexLista.Columns("nombre").Width = 3300
gexLista.Columns("UN").Width = 500
gexLista.Columns("Cantidad").Width = 1000
gexLista.Columns("Soles").Width = 1000
gexLista.Columns("Dolares").Width = 1000

Exit Sub
errCarga_Grid:
    ErrorHandler err, "Carga_Grid"
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptCostos_Avios_Importados.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    strSQL = "EXEC CT_MUESTRA_COSTO_AVIOS_IMPORTADOS_NP '" & LblFabrica.Caption & "','" & LblCod_OrdPro.Caption & "'"
    oo.Run "reporte", strSQL, LblFabrica.Caption, LblCod_OrdPro.Caption, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte Avios Importados " & err.Description, vbCritical, "Impresion"
End Sub

