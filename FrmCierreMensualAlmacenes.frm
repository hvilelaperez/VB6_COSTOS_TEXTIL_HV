VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmCierreMensualAlmacenes 
   Caption         =   "Cierre Mensual Almacenes Tintoreria"
   ClientHeight    =   2790
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7590
   LinkTopic       =   "Form1"
   ScaleHeight     =   2790
   ScaleWidth      =   7590
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2055
      Left            =   240
      TabIndex        =   0
      Top             =   0
      Width           =   7095
      Begin VB.Frame fraFechas 
         Height          =   1575
         Left            =   480
         TabIndex        =   10
         Top             =   240
         Width           =   6375
         Begin VB.CommandButton cmdSalir 
            Caption         =   "Salir"
            Height          =   495
            Left            =   3240
            TabIndex        =   16
            Top             =   960
            Width           =   1335
         End
         Begin VB.CommandButton cmdAceptar 
            Caption         =   "Aceptar"
            Height          =   495
            Left            =   1680
            TabIndex        =   15
            Top             =   960
            Width           =   1335
         End
         Begin MSComCtl2.DTPicker dpFin 
            Height          =   375
            Left            =   4440
            TabIndex        =   14
            Top             =   360
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   661
            _Version        =   393216
            Format          =   58720257
            CurrentDate     =   40639
         End
         Begin MSComCtl2.DTPicker dpIni 
            Height          =   375
            Left            =   1080
            TabIndex        =   12
            Top             =   360
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   661
            _Version        =   393216
            Format          =   58720257
            CurrentDate     =   40639
         End
         Begin VB.Label Label6 
            Caption         =   "Fecha Fin :"
            Height          =   255
            Left            =   3480
            TabIndex        =   13
            Top             =   480
            Width           =   975
         End
         Begin VB.Label Label5 
            Caption         =   "Fecha Ini :"
            Height          =   255
            Left            =   240
            TabIndex        =   11
            Top             =   480
            Width           =   975
         End
      End
      Begin VB.ComboBox cboTipoCierre 
         Height          =   315
         ItemData        =   "FrmCierreMensualAlmacenes.frx":0000
         Left            =   2340
         List            =   "FrmCierreMensualAlmacenes.frx":000A
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   1500
         Width           =   2490
      End
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   2340
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   360
         Width           =   2490
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   2340
         TabIndex        =   1
         Top             =   1125
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   58720259
         CurrentDate     =   37887
      End
      Begin VB.Label Label1 
         Caption         =   "Almacen"
         Height          =   210
         Left            =   1080
         TabIndex        =   7
         Top             =   420
         Width           =   1155
      End
      Begin VB.Label Label2 
         Caption         =   "Periodo"
         Height          =   210
         Left            =   1080
         TabIndex        =   6
         Top             =   1170
         Width           =   1155
      End
      Begin VB.Label Label3 
         Caption         =   "Ultimo Cierre"
         Height          =   210
         Left            =   1080
         TabIndex        =   5
         Top             =   810
         Width           =   1155
      End
      Begin VB.Label lblFecCierre 
         Height          =   210
         Left            =   2355
         TabIndex        =   4
         Top             =   810
         Width           =   1680
      End
      Begin VB.Label Label4 
         Caption         =   "Tipo de Cierre"
         Height          =   210
         Left            =   1080
         TabIndex        =   3
         Top             =   1560
         Width           =   1155
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   0
      TabIndex        =   8
      Top             =   2040
      Width           =   7530
      _ExtentX        =   13282
      _ExtentY        =   1191
      Custom          =   $"FrmCierreMensualAlmacenes.frx":0024
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   650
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
Attribute VB_Name = "FrmCierreMensualAlmacenes"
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
        If .EOF Then
            lblFecCierre = ""
        Else
            If Len(!FecCierre) < 10 Then
                lblFecCierre = ""
            Else
                lblFecCierre = Format(!FecCierre, "MMM yyyy")
                dtpAnoMes = DateAdd("m", 1, !FecCierre)
            End If
        End If
    End With
End Sub

Private Sub cboAlmacen_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then SendKeys "{TAB}"
End Sub

Private Sub cboTipoCierre_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then SendKeys "{TAB}"
End Sub

Sub Reporte()
On Error GoTo errReporte
Dim oo As Object
Dim sRuta_Logo As String
Dim strSQL As String
 
Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\RptHiladoCrudoATinto.XLT"
oo.Visible = True
oo.displayalerts = False

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)


strSQL = "COSTOS_MUESTRA_DESPACHOS_HILO_CRUDO_TINTO_HILOS '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Format(dpIni.Value, "dd/mm/yyyy") & "','" & Format(dpFin.Value, "dd/mm/yyyy") & "'"
oo.Visible = True
oo.displayalerts = False
oo.Run "reporte", strSQL, cCONNECT, rutaLogo, cboAlmacen.Text, (Format(dpIni.Value, "dd/mm/yyyy")), (Format(dpFin.Value, "dd/mm/yyyy"))

Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub


Private Sub cmdAceptar_Click()
Reporte
End Sub

Private Sub cmdSalir_Click()
fraFechas.Visible = False
End Sub

Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then SendKeys "{TAB}"
End Sub

Private Sub Form_Load()
    dtpAnoMes = Date
    FillAlmacen
    cboTipoCierre.ListIndex = 0
    fraFechas.Visible = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "CERRAR"
        CerrarMes
    Case "TELAS"
            With frmTelasCrudaSinValo
            .CodAreaCostos = Left(cboAlmacen, 2)
            .Ano = Format(dtpAnoMes, "yyyy")
            .MES = Format(dtpAnoMes, "mm")
            .CodConcepto = "" ' GridEX1.Value(GridEX1.Columns("Codigo").Index)
            .Show 1
            End With
    Case "NEGATIVOS"
        NegativoPrint
    Case "HICRTIH"
        fraFechas.Visible = True
        dpFin.Value = Now
        dpIni.Value = Now
    Case "VERMOVSNEG"
        With FrmMovsNegativo
            .SCodAlm = Left(cboAlmacen, 2)
            .SAlm = Mid(cboAlmacen, 3, 30)
            .Sano = Format(dtpAnoMes, "yyyy")
            .SMes = Format(dtpAnoMes, "mm")
            .Cargar
            .Show 1
        End With
    Case "SALIR"
        Unload Me
    End Select
End Sub




Private Sub NegativoPrint()
    On Error GoTo Fin
        Dim Tcaption As String
        strSQL = ""
        Tcaption = "Negativo Tintoreria Hilos"
        strSQL = "costos_muestra_stocks_negativos_th_ordtra "
        Load Frm_DetalleNegativos
        With Frm_DetalleNegativos
            .Caption = Tcaption
            .strSQL = strSQL & "'" & Left(Me.cboAlmacen, 2) & "' , '" & Format(Me.dtpAnoMes, "yyyy") & "' , '" & Format(Me.dtpAnoMes, "mm") & "'"
            .Buscar
            .Show vbModal
        End With
        Exit Sub
Fin:
    MsgBox err.Description
End Sub

Private Sub CerrarMes()
On Error GoTo Fin
Dim sTit As String, iAlm As Long
    sTit = "Cierre Mensual Almacenes Tintoreria"
    
    If lblFecCierre = "" Then
        MsgBox "No se puede determinar el ultimo cierre para este Almacen, " & _
        "no se puede continuar", vbExclamation + vbOKOnly, sTit
        Exit Sub
    End If
    
    Screen.MousePointer = 11
    
    iAlm = cboAlmacen.ListIndex
    
    strSQL = ""
    
    Select Case rstAux!Tip_Item
    Case "T"
        If rstAux!Tip_Presentacion = "C" And rstAux!Flg_Pre_Tenido = "S" Then
            strSQL = "EXEC ti_cierre_stock_valorizados_mensuales_ano_mes_cruda "
        ElseIf rstAux!Tip_Presentacion = "T" Then
            strSQL = "EXEC Ti_cierre_stock_valorizados_mensuales_ano_mes_acabada "
        End If

    Case "H"
        If rstAux!Tip_Presentacion = "C" And rstAux!Flg_Pre_Tenido = "S" And rstAux!Flg_Hilados_Propios = "S" Then
            strSQL = "EXEC TH_cierre_stock_valorizados_mensuales_ano_mes_cruda "
        ElseIf rstAux!Tip_Presentacion = "T" And rstAux!Flg_Tintoreria_Hilados_Tinto = "S" And rstAux!Flg_Hilados_Propios = "S" And rstAux!Flg_Almacen_Produccion_Tint_Hilos = "N" Then
            strSQL = "EXEC TH_cierre_stock_valorizados_mensuales_ano_mes_acabada "
        End If
    End Select
    
    If strSQL = "" Then
      MsgBox "No se ha definido Proceso de Cierre", vbInformation, "AVISO"
      Exit Sub
    End If
    
    strSQL = strSQL & "'" & Left(cboAlmacen, 2) & "', '" & Format(dtpAnoMes, _
            "yyyy") & "', '" & Format(dtpAnoMes, "mm") & "', '" & Left(cboTipoCierre, 1) & "'"
    
    ExecuteCommandSQL cCONNECT, strSQL
    
    FillAlmacen
    
    cboAlmacen.ListIndex = iAlm
    
    Screen.MousePointer = 0
    
    MsgBox "Proceso Terminado Satisfactoriamente", vbInformation + vbOKOnly, sTit
Exit Sub
Fin:
    Screen.MousePointer = 0
    MsgBox err.Description, vbCritical + vbOKOnly, sTit
End Sub

Private Sub FillAlmacen()
On Error GoTo Fin
    bFillingAlm = True
    'strSQL = "SELECT Cod_Almacen, Nom_Almacen, '28/' + ISNULL(Mes_Cierre " & _
             "+ '/' + Ano_Cierre, '') FecCierre, Tip_Item, Tip_Presentacion " & _
             "FROM LG_ALMACEN WHERE Tip_Item IN('I', 'H', 'T')"
    strSQL = "TI_MUESTRA_ALMACENES_PARA_CIERRE"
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


