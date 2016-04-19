VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmKardexAnaliticoTejeduria 
   Caption         =   "Kardex Analitico Mensual"
   ClientHeight    =   2220
   ClientLeft      =   1875
   ClientTop       =   2190
   ClientWidth     =   6075
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   2220
   ScaleWidth      =   6075
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   6015
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   2340
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   360
         Width           =   2490
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   2340
         TabIndex        =   1
         Top             =   885
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   23592963
         CurrentDate     =   37887
      End
      Begin VB.Label lblFecCierre 
         Height          =   210
         Left            =   2355
         TabIndex        =   6
         Top             =   810
         Width           =   1680
      End
      Begin VB.Label Label2 
         Caption         =   "Periodo"
         Height          =   210
         Left            =   1080
         TabIndex        =   5
         Top             =   930
         Width           =   1155
      End
      Begin VB.Label Label1 
         Caption         =   "Almacen"
         Height          =   210
         Left            =   1080
         TabIndex        =   4
         Top             =   420
         Width           =   1155
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   1440
      TabIndex        =   2
      Top             =   1560
      Width           =   3060
      _ExtentX        =   5398
      _ExtentY        =   1005
      Custom          =   $"FrmKardexAnaliticoTejeduria.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1450
      ControlHeigth   =   550
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   2160
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmKardexAnaliticoTejeduria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String, rstAux As ADODB.Recordset, bFillingAlm As Boolean

Private Sub cboAlmacen_Click()
    If bFillingAlm Then Exit Sub
    strSQL = "Cod_Almacen = '" & Left(cboAlmacen, 2) & "'"
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
          .Find strSQL
        
    End With
End Sub

Private Sub cboAlmacen_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then SendKeys "{TAB}"
End Sub

Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then SendKeys "{TAB}"
End Sub

Private Sub Form_Load()
    dtpAnoMes = Date
    FillAlmacen
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oparent Is Nothing Then oparent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "IMPRIMIR"
        Call Reporte
    Case "SALIR"
        Unload Me
    End Select
End Sub

Private Sub FillAlmacen()
On Error GoTo Fin

    bFillingAlm = True
    strSQL = "TI_MUESTRA_ALMACENES_PARA_KARDEX_ANALITICO"
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then .MoveFirst
    cboAlmacen.Clear
    Do Until .EOF
        cboAlmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
        .MoveNext
    Loop
    End With
    bFillingAlm = False
    If cboAlmacen.ListCount > 0 Then cboAlmacen.ListIndex = 0
    
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cargar Almacenes"
End Sub

Sub Reporte()

On Error GoTo ErrorImpresion

Dim oo As Object, lvSql As String, Rs As New ADODB.Recordset, sRuta As String

lvSql = ""

Select Case rstAux!Tip_Item
  Case "H"
        If rstAux!Flg_Hilados_Propios = "S" And rstAux!Flg_Pre_Tenido = "N" Then
           lvSql = "costos_analitico_movimientos_valorizados_almacen_hilos_tejeduria '" & Left(cboAlmacen, 2) & " ','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "'"
           sRuta = vRuta & "\RptKardexAnaliticoTejeduriaHilos.XLT"
        End If
  Case "T"
        If rstAux!Tip_Presentacion = "T" Then
           lvSql = "costos_analitico_movimientos_valorizados_almacen_tela_acabada_tinto '" & Left(cboAlmacen, 2) & " ','" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "'"
           sRuta = vRuta & "\RptKardexAnaliticoTejeduria.XLT"
        End If
End Select
        
If lvSql = "" Then
  MsgBox "No se ha definido un Reporte para este Almacen", vbInformation & "AVISO"
  Exit Sub
End If

Screen.MousePointer = vbHourglass
        
Set Rs = CargarRecordSetDesconectado(lvSql, cCONNECT)
        
If Rs.BOF Or Rs.EOF Then
  Screen.MousePointer = vbDefault
  MsgBox "No hay Registros ha Imprimir para este Periodo", vbInformation & "AVISO"
  Exit Sub
End If

Set oo = CreateObject("excel.application")
oo.Workbooks.Open sRuta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "reporte", Rs, Trim(cboAlmacen.Text), Format(dtpAnoMes, "yyyy"), Format(dtpAnoMes, "mm")

Set oo = Nothing

Screen.MousePointer = vbDefault

Exit Sub
    
ErrorImpresion:

    Screen.MousePointer = vbDefault
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub
