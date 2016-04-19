VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Kardex_Lotes 
   Caption         =   "Kardex Lotes-Fardos"
   ClientHeight    =   8325
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12390
   LinkTopic       =   "Form1"
   ScaleHeight     =   8325
   ScaleWidth      =   12390
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   9840
      TabIndex        =   7
      Top             =   7800
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Kardex_Lotes.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   12375
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   10800
         TabIndex        =   6
         Top             =   240
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.ComboBox Cbo_Almacen 
         Height          =   315
         Left            =   960
         TabIndex        =   3
         Top             =   360
         Width           =   2295
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   4320
         TabIndex        =   5
         Top             =   360
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   61538307
         CurrentDate     =   37887
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año-Mes"
         Height          =   195
         Left            =   3480
         TabIndex        =   4
         Top             =   360
         Width           =   630
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
         Height          =   195
         Left            =   240
         TabIndex        =   2
         Top             =   360
         Width           =   615
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6735
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   12375
      _ExtentX        =   21828
      _ExtentY        =   11880
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_Kardex_Lotes.frx":0090
      Column(2)       =   "Frm_Kardex_Lotes.frx":0158
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Kardex_Lotes.frx":01FC
      FormatStyle(2)  =   "Frm_Kardex_Lotes.frx":0334
      FormatStyle(3)  =   "Frm_Kardex_Lotes.frx":03E4
      FormatStyle(4)  =   "Frm_Kardex_Lotes.frx":0498
      FormatStyle(5)  =   "Frm_Kardex_Lotes.frx":0570
      FormatStyle(6)  =   "Frm_Kardex_Lotes.frx":0628
      ImageCount      =   0
      PrinterProperties=   "Frm_Kardex_Lotes.frx":0708
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1320
      Top             =   7920
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Kardex_Lotes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cadenas As String
Public cadena2 As String
Private Sub Form_Load()
Dim oFrm As New Frm_Toolbar
oFrm.CambiarContenedor Me
Set oFrm = Nothing

LlenaAlmacen_fardos
dtpAnoMes.Value = Date
End Sub
Sub LlenaAlmacen_fardos()
On Error GoTo Fin
Dim sTit As String
    sTit = "Cargar Almacenes De Fardos"
    strSQL = "select Cod_Almacen , Nom_Almacen from  HI_ALMACEN"
     Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Cbo_Almacen.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            Cbo_Almacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
            .MoveNext
        Loop
        .Close
    End With
           If Cbo_Almacen.ListCount > 0 Then Cbo_Almacen.ListIndex = 0
    Set rstAux = Nothing
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, sTit
End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "BUSCAR"
    CARGA_GRID

End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Reporte
Case "SALIR"
    Unload Me

End Select
End Sub

Public Sub CARGA_GRID()
Dim strSQL As String
Dim strSQL1 As String
On Error GoTo err_Carga

strSQL = "exec HI_MUESTRA_KARDEX_VALORIZADO_ANO_MES '" & Left(Cbo_Almacen, 3) & "','" & Year(dtpAnoMes) & "','" & Format(Month(dtpAnoMes), "00") & "','1'"
strSQL1 = "exec HI_MUESTRA_KARDEX_VALORIZADO_ANO_MES '" & Left(Cbo_Almacen, 3) & "','" & Year(dtpAnoMes) & "','" & Format(Month(dtpAnoMes), "00") & "','2'"
cadenas = strSQL
cadena2 = strSQL1

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

'GridEX1.FrozenColumns = 4

GridEX1.Columns("Proveedor_Fardo").Visible = False
GridEX1.Columns("cod_mat_prima").Visible = False
GridEX1.Columns("cod_clamov").Visible = False
GridEX1.Columns("cod_almacen").Visible = False

GridEX1.Columns("cod_almacen").Visible = False

GridEX1.Columns("Cod_Lote").Caption = "Lote"
GridEX1.Columns("Cod_Lote").Width = 1000

GridEX1.Columns("Nombre_Materia_Prima").Caption = "Materia Prima"
GridEX1.Columns("Nombre_Materia_Prima").Width = "1800"

GridEX1.Columns("Tipo_Mov").Caption = "Movimiento"
GridEX1.Columns("Tipo_Mov").Width = "3285"

GridEX1.Columns("Nombre_Proveedor").Caption = "Proveedor"
GridEX1.Columns("Nombre_Proveedor").Width = "2295"

Exit Sub
err_Carga:
    ErrorHandler err, "CARGA_GRID"
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Rpt_Kardexlotes.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "reporte", Cbo_Almacen, cadenas, Year(dtpAnoMes) & "-" & Format(Month(dtpAnoMes), "00"), cadena2, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub


