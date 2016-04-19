VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmEvoAnualFabAnual 
   Caption         =   "Evolucion Anual Costos Fabricacion Hilado"
   ClientHeight    =   2850
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7515
   LinkTopic       =   "Form1"
   ScaleHeight     =   2850
   ScaleWidth      =   7515
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2655
      Left            =   0
      TabIndex        =   5
      Top             =   120
      Width           =   7455
      Begin VB.TextBox txtAnio 
         Height          =   300
         Left            =   1200
         MaxLength       =   4
         TabIndex        =   0
         Top             =   240
         Width           =   930
      End
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   720
         Width           =   4095
      End
      Begin VB.TextBox TxtCod_Hilado 
         Height          =   315
         Left            =   1200
         TabIndex        =   2
         Top             =   1200
         Width           =   1695
      End
      Begin VB.TextBox TxtDes_Hilado 
         Height          =   315
         Left            =   2880
         TabIndex        =   3
         Top             =   1200
         Width           =   4455
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   2160
         TabIndex        =   4
         Top             =   1800
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmEvoAnualFabAnual.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   100
         TabIndex        =   8
         Top             =   315
         Width           =   330
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Hilado :"
         Height          =   195
         Index           =   0
         Left            =   100
         TabIndex        =   7
         Top             =   1200
         Width           =   540
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         Height          =   195
         Index           =   2
         Left            =   100
         TabIndex        =   6
         Top             =   765
         Width           =   660
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   4320
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmEvoAnualFabAnual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
Public Codigo As String
Public Descripcion As String

Private Sub FillAlmacen()
Dim rstAux As ADODB.Recordset
    
    strSQL = "exec HIL_MUESTRA_ALMACENES '" & vusu & "'"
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


Private Sub cboAlmacen_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
TxtCod_Hilado.SetFocus
End If
End Sub

Private Sub Form_Load()
txtAnio.Text = Year(Date)
FillAlmacen
End Sub


Private Sub BUSCAHILADO(Opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset
    strSQL = "SELECT COD_HILADO as Codigo, DESCRIPCION From HI_HILADOS  WHERE "
    
    Select Case Opcion
    Case 1: strSQL = strSQL & "COD_HILADO like '%" & Trim(TxtCod_Hilado) & "%' ORDER BY COD_HILADO "
    Case 2: strSQL = strSQL & "Descripcion like '%" & Trim(Me.TxtDes_Hilado) & "%' ORDER BY DESCRIPCION "
    End Select
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        .DGridLista.Columns("Codigo").Width = 1200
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
            TxtCod_Hilado = Trim(rstAux!Codigo)
            TxtDes_Hilado = Trim(rstAux!Descripcion)
            FunctButt3.SetFocus
        End If
        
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
    "Búsqueda de Proceso Hilado"
End Sub


Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "IMPRIMIR"
        Call Reporte
    Case "SALIR"
        Unload Me
    End Select
End Sub

Private Sub txtAnio_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
cboAlmacen.SetFocus
End If
End Sub

Private Sub TxtCod_Hilado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
BUSCAHILADO (1)
End If
End Sub

Private Sub TxtDes_Hilado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
BUSCAHILADO (2)
End If
End Sub



 Public Sub Reporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " EXEC Costos_Muestra_MO_MP_GF_Hilado_Anual '" & txtAnio.Text & "','" & Left(cboAlmacen, 2) & "','" & Trim(TxtCod_Hilado) & "'"

Set Adors1 = GetRecordset(cCONNECT, strSQL)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_EvolAnual_Costos_Hilado.xlt"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAnio.Text, cboAlmacen.Text, Trim(TxtCod_Hilado) & "-" & Trim(TxtDes_Hilado.Text)
Set oo = Nothing

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub






