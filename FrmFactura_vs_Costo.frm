VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmFactura_vs_Costo 
   Caption         =   "Reporte Facturas vs Costo"
   ClientHeight    =   2115
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5610
   LinkTopic       =   "Form1"
   ScaleHeight     =   2115
   ScaleWidth      =   5610
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5535
      Begin VB.TextBox TxtDes_Motivo 
         Height          =   315
         Left            =   1920
         Locked          =   -1  'True
         TabIndex        =   7
         Top             =   960
         Width           =   3495
      End
      Begin VB.TextBox TxtCod_Motivo 
         Height          =   315
         Left            =   1320
         TabIndex        =   6
         Top             =   960
         Width           =   615
      End
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   2490
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   1320
         TabIndex        =   3
         Top             =   600
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   61341699
         CurrentDate     =   37887
      End
      Begin VB.Label Label6 
         Caption         =   "Mot.Traslado:"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label Label2 
         Caption         =   "Periodo"
         Height          =   210
         Left            =   240
         TabIndex        =   4
         Top             =   720
         Width           =   1155
      End
      Begin VB.Label Label1 
         Caption         =   "Almacen"
         Height          =   210
         Left            =   240
         TabIndex        =   2
         Top             =   300
         Width           =   1155
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1560
      TabIndex        =   5
      Top             =   1560
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmFactura_vs_Costo.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   1560
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmFactura_vs_Costo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Public Codigo As String, Descripcion As String, TipoAdd As String

Sub Reporte()
On Error GoTo errReporte
Dim oo As Object, Periodo As String

strSQL = "Costos_Tejeduria_Despachos_Clientes_Ano_Mes '" & Left(cboAlmacen, 2) & "','" & Year(dtpAnoMes) & "','" & Format(Month(dtpAnoMes), "00") & "','" & Trim(TxtCod_Motivo.Text) & "'"

Periodo = Year(dtpAnoMes) & " / " & Format(Month(dtpAnoMes), "00")

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptFacturas_vs_Costo.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", strSQL, cboAlmacen.Text, Periodo, cCONNECT
    Set oo = Nothing

Exit Sub
errReporte:
    ErrorHandler err, "Reporte"
End Sub

Private Sub Form_Load()
FillAlmacen
dtpAnoMes.Value = Date
End Sub

Private Sub Form_Unload(Cancel As Integer)
 If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub

Private Sub FillAlmacen()
Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT Cod_Almacen, Nom_Almacen FROM TX_ALMACEN " & _
             "WHERE  Tip_Item = 'T' " & _
             "AND    Tip_Presentacion = 'C' " & _
             "AND    ISNULL(Flg_Pre_Tenido, 'N') = 'N'"
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    cboAlmacen.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            cboAlmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
            .MoveNext
        Loop
        .Close
    End With
    If cboAlmacen.ListCount > 0 Then cboAlmacen.ListIndex = 0
    Set rstAux = Nothing
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub BUSCAMOTTRA(Opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset
    strSQL = "select cod_mottra as Codigo, des_mottra as Descripcion from tx_mottra WHERE "
    
    Select Case Opcion
    Case 1: strSQL = strSQL & "cod_mottra like '%" & Trim(TxtCod_Motivo) & "%'"
    Case 2: strSQL = strSQL & "des_mottra like '%" & Trim(Me.TxtDes_Motivo) & "%'"
    End Select
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .CARGAR_DATOS
        
        .DGridLista.Columns("Codigo").Width = 1000
        .DGridLista.Columns("Descripcion").Width = 5000
        
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount = 1 Then
            Codigo = rstAux!Codigo
            Descripcion = rstAux!Descripcion
        ElseIf rstAux.RecordCount > 1 Then
            .Show vbModal
        End If
        
        If Codigo <> "" Then
            TxtCod_Motivo = Trim(rstAux!Codigo)
            TxtDes_Motivo = Trim(rstAux!Descripcion)
        End If
        FunctButt1.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Motivo Traslado "
End Sub

Private Sub TxtCod_Motivo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCAMOTTRA(1)
End If
End Sub

Private Sub TxtDes_Motivo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCAMOTTRA(2)
End If
End Sub
