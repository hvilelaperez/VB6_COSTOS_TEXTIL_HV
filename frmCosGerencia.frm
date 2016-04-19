VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmCosGerencia 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Costos Por OP"
   ClientHeight    =   10590
   ClientLeft      =   855
   ClientTop       =   780
   ClientWidth     =   11790
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   10590
   ScaleWidth      =   11790
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraRealCotizado 
      Caption         =   "Opciones de Impresión"
      Height          =   2010
      Left            =   3773
      TabIndex        =   30
      Top             =   2955
      Visible         =   0   'False
      Width           =   3975
      Begin VB.OptionButton optUnitario 
         Caption         =   "Costo Unitario por Prenda"
         Height          =   300
         Left            =   690
         TabIndex        =   32
         Top             =   795
         Width           =   2550
      End
      Begin VB.OptionButton optNPSimple 
         Caption         =   "Simple - O/P Seleccionada"
         Height          =   315
         Left            =   690
         TabIndex        =   31
         Top             =   450
         Value           =   -1  'True
         Width           =   3075
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   720
         TabIndex        =   33
         Top             =   1320
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmCosGerencia.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   8970
      Left            =   10245
      TabIndex        =   16
      Top             =   1560
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   15822
      Custom          =   $"frmCosGerencia.frx":0090
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1450
      ControlHeigth   =   550
      ControlSeparator=   50
   End
   Begin GridEX20.GridEX gexCosto 
      Height          =   1515
      Left            =   0
      TabIndex        =   15
      Top             =   1545
      Width           =   10185
      _ExtentX        =   17965
      _ExtentY        =   2672
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      FontName        =   "Tahoma"
      FontBold        =   -1  'True
      FontWeight      =   700
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmCosGerencia.frx":0682
      Column(2)       =   "frmCosGerencia.frx":074A
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmCosGerencia.frx":07EE
      FormatStyle(2)  =   "frmCosGerencia.frx":0936
      FormatStyle(3)  =   "frmCosGerencia.frx":09E6
      FormatStyle(4)  =   "frmCosGerencia.frx":0A9A
      FormatStyle(5)  =   "frmCosGerencia.frx":0B72
      FormatStyle(6)  =   "frmCosGerencia.frx":0C2A
      ImageCount      =   0
      PrinterProperties=   "frmCosGerencia.frx":0D0A
   End
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   10170
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "&Buscar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   900
         Left            =   8640
         Picture         =   "frmCosGerencia.frx":0EE2
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   300
         Width           =   1275
      End
      Begin VB.OptionButton optAnoMes 
         Caption         =   "Año Mes"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   210
         Left            =   210
         TabIndex        =   3
         Top             =   1035
         Width           =   1695
      End
      Begin VB.OptionButton optGrupoTex 
         Caption         =   "Grupo Textil"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   210
         Left            =   210
         TabIndex        =   2
         Top             =   765
         Width           =   1695
      End
      Begin VB.OptionButton optCliente 
         Caption         =   "Cliente / PO"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   210
         Left            =   210
         TabIndex        =   1
         Top             =   510
         Width           =   1695
      End
      Begin VB.OptionButton optOP 
         Caption         =   "por O/P"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   210
         Left            =   210
         TabIndex        =   0
         Top             =   240
         Width           =   1695
      End
      Begin VB.Frame fraOP 
         Height          =   1125
         Left            =   2055
         TabIndex        =   17
         Top             =   180
         Width           =   6360
         Begin VB.TextBox txtCod_OrdPro 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   930
            TabIndex        =   13
            Top             =   660
            Width           =   750
         End
         Begin VB.TextBox txtNom_Fabrica 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1530
            TabIndex        =   12
            Top             =   285
            Width           =   1500
         End
         Begin VB.TextBox txtCod_Fabrica 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   930
            TabIndex        =   11
            Top             =   285
            Width           =   570
         End
         Begin VB.Label lblDes_EstPro 
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1725
            TabIndex        =   20
            Top             =   660
            Width           =   4440
         End
         Begin VB.Label lblTit_OP 
            Caption         =   "OP"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H8000000D&
            Height          =   255
            Left            =   150
            TabIndex        =   19
            Top             =   690
            Width           =   750
         End
         Begin VB.Label Label1 
            Caption         =   "Fabrica"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H8000000D&
            Height          =   255
            Left            =   150
            TabIndex        =   18
            Top             =   315
            Width           =   705
         End
      End
      Begin VB.Frame fraGrupo 
         Height          =   1125
         Left            =   2055
         TabIndex        =   24
         Top             =   180
         Width           =   6360
         Begin VB.TextBox TxtCodGrupo 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1020
            TabIndex        =   4
            Top             =   450
            Width           =   1215
         End
         Begin VB.TextBox TxtDesGrupo 
            BackColor       =   &H80000004&
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2220
            TabIndex        =   25
            Top             =   450
            Width           =   3765
         End
         Begin VB.Label Label20 
            Caption         =   "Grupo :"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H8000000D&
            Height          =   210
            Left            =   255
            TabIndex        =   26
            Top             =   495
            Width           =   615
         End
      End
      Begin VB.Frame fraAnoMes 
         Height          =   1125
         Left            =   2055
         TabIndex        =   27
         Top             =   180
         Width           =   6360
         Begin VB.TextBox txtMes 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2325
            TabIndex        =   7
            Top             =   405
            Width           =   405
         End
         Begin VB.TextBox txtAno 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1575
            TabIndex        =   6
            Top             =   405
            Width           =   720
         End
         Begin VB.Label Label2 
            Caption         =   "Año Mes"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H8000000D&
            Height          =   225
            Left            =   555
            TabIndex        =   28
            Top             =   450
            Width           =   900
         End
      End
      Begin VB.Frame fraCliente 
         Height          =   1125
         Left            =   2055
         TabIndex        =   21
         Top             =   180
         Width           =   6360
         Begin VB.TextBox txtCod_PurOrd 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   810
            TabIndex        =   10
            Top             =   645
            Width           =   3870
         End
         Begin VB.TextBox txtNom_Cliente 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1605
            TabIndex        =   9
            Top             =   255
            Width           =   3870
         End
         Begin VB.TextBox txtAbr_Cliente 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   810
            TabIndex        =   8
            Top             =   255
            Width           =   750
         End
         Begin VB.Label Label4 
            Caption         =   "Cliente"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H8000000D&
            Height          =   255
            Left            =   150
            TabIndex        =   23
            Top             =   315
            Width           =   615
         End
         Begin VB.Label Label3 
            Caption         =   "PO"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H8000000D&
            Height          =   255
            Left            =   150
            TabIndex        =   22
            Top             =   690
            Width           =   615
         End
      End
   End
   Begin GridEX20.GridEX gexCostoDet 
      Height          =   7365
      Left            =   0
      TabIndex        =   29
      Top             =   3120
      Width           =   10185
      _ExtentX        =   17965
      _ExtentY        =   12991
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      FontName        =   "Tahoma"
      FontBold        =   -1  'True
      FontWeight      =   700
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmCosGerencia.frx":1324
      Column(2)       =   "frmCosGerencia.frx":13EC
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmCosGerencia.frx":1490
      FormatStyle(2)  =   "frmCosGerencia.frx":15D8
      FormatStyle(3)  =   "frmCosGerencia.frx":1688
      FormatStyle(4)  =   "frmCosGerencia.frx":173C
      FormatStyle(5)  =   "frmCosGerencia.frx":1814
      FormatStyle(6)  =   "frmCosGerencia.frx":18CC
      ImageCount      =   0
      PrinterProperties=   "frmCosGerencia.frx":19AC
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   2790
      Top             =   8415
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmCosGerencia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public codigo As String, Descripcion As String, tipoAdd As String, sValor As String
Dim strSQL As String, sCod_Fabrica As String, sTit As String, sErr As String, _
    sCod_OrdPro As String, sCod_Cliente As String, sOpcion As String, _
    sCod_PurOrd As String, sCod_GrupoTex As String, sAno As String, sMes As String, _
    rstAux As ADODB.Recordset

Private Sub cmdBuscar_Click()
On Error GoTo ErrBusq
    sTit = "Mostrar Costos"
    
    sCod_Fabrica = "": sCod_OrdPro = "": sCod_Cliente = ""
    sCod_PurOrd = "": sCod_GrupoTex = "": sAno = "": sMes = ""
    
    sOpcion = ""
    Select Case True
    Case optOP
        sOpcion = "1"
        sCod_Fabrica = txtCod_Fabrica
        sCod_OrdPro = txtCod_OrdPro
    Case optCliente
        sOpcion = "2"
        sCod_Cliente = txtAbr_Cliente.Tag
        sCod_PurOrd = txtCod_PurOrd
    Case optGrupoTex
        sOpcion = "3"
        sCod_GrupoTex = TxtCodGrupo
    Case optAnoMes
        sOpcion = "4"
        sAno = txtAno
        sMes = txtMes
    End Select
    
    Screen.MousePointer = 11
    
    strSQL = "EXEC CT_MUESTRA_ORDENES_PRODUCCION_A_REVISAR '" & sOpcion & "', '" & _
             sCod_Fabrica & "', '" & sCod_OrdPro & "', '" & sCod_Cliente & "', '" & _
             sCod_PurOrd & "', '" & sCod_GrupoTex & "', '" & sAno & "', '" & sMes & "'"
    Set gexCosto.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    gexCosto.Columns("Fab").Width = 465
    gexCosto.Columns("OP").Width = 800
    gexCosto.Columns("Estilo").Width = 3100
    gexCosto.Columns("Cliente").Width = 680
    gexCosto.Columns("Est_Cli").Width = 1600
    gexCosto.Columns("Prendas").Width = 1000
    gexCosto.Columns("PO").Width = 1470
    gexCosto.Columns("Grupo").Width = 950
    
    Screen.MousePointer = 0
Exit Sub
ErrBusq:
    sErr = err.Description
    Screen.MousePointer = 0
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub

Private Sub cmdBuscar_GotFocus()
    cmdBuscar_Click
End Sub

Private Sub Form_Load()
Dim sSeguridad As String
    
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    FunctButt1.FunctionsUser = sSeguridad
        
    strSQL = "SELECT Titulo_Abr_Orden FROM TG_CONTROL"
    lblTit_OP = Trim(DevuelveCampo(strSQL, cCONNECT))
    optOP.Caption = lblTit_OP
    optOP = True
    'BuscaFabrica 1
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "VERDET"
        gexCostoDet_DblClick
    Case "SALIR"
        Unload Me
    Case "RESUMEN"
        Reporte
    Case "COMPARATIVOCOSTOS"
        ReporteComparativoCostos
    Case "ANALITICO"
        Frm_Analitico.sCod_Fabrica = txtCod_Fabrica
        Frm_Analitico.sCod_OrdPro = txtCod_OrdPro
        Frm_Analitico.CARGA_GRID
        Frm_Analitico.Show 1
    Case "DESPACHOS"
        If gexCosto.RowCount = 0 Then Exit Sub
        Load FrmVerDespachosporMes
        FrmVerDespachosporMes.Vcod_fabrica = gexCosto.Value(gexCosto.Columns("Fab").Index)
        FrmVerDespachosporMes.Vcod_ordpro = gexCosto.Value(gexCosto.Columns("op").Index)
        FrmVerDespachosporMes.CARGA_GRID
        FrmVerDespachosporMes.Show vbModal
        Set FrmVerDespachosporMes = Nothing
    Case "ABRIR"
        If gexCosto.RowCount = 0 Then Exit Sub
        Abrir_Po
    Case "POS"
        Load FrmVerOps_x_Cerrar
        FrmVerOps_x_Cerrar.CARGA_GRID
        FrmVerOps_x_Cerrar.Show vbModal
        Set FrmVerOps_x_Cerrar = Nothing
    Case "HILADOSHILANDERIA"
      Call Carga_Detalle_Hilos("Hilado_2004..Hi_Bolsas_Ordenes_Compra_Tejeduria '" & gexCosto.Value(gexCosto.Columns("Fab").Index) & "','" & gexCosto.Value(gexCosto.Columns("op").Index) & "'", "Despachos de Hilos Hilanderia NP " & gexCosto.Value(gexCosto.Columns("op").Index), "Estos son los hilados despachos por Hilanderia a Ordenes de Servicio de Tejeduria relacionadas a esta NP", True)
    Case "HILADOSPRODUCCION"
      Call Carga_Detalle_Hilos("Tj_Muestra_Hilados_Otros_Proveedores_NP '" & gexCosto.Value(gexCosto.Columns("Fab").Index) & "','" & gexCosto.Value(gexCosto.Columns("op").Index) & "'", "Despachos de Hilos Produccion NP " & gexCosto.Value(gexCosto.Columns("op").Index), "Estos son los hilados despachos por Almacen Crudo-Tejeduria a Planta a Ordenes de Tejeduria relacionados con esta NP ", False)
    Case "DETALLEAVIOS"
        If gexCosto.RowCount = 0 Then Exit Sub
        Load FrmCostos_Avios_Importados
        FrmCostos_Avios_Importados.LblFabrica.Caption = gexCosto.Value(gexCosto.Columns("Fab").Index)
        FrmCostos_Avios_Importados.LblNom_Fabrica.Caption = DevuelveCampo("SELECT NOM_FABRICA FROM TG_FABRICA WHERE COD_FABRICA='" & gexCosto.Value(gexCosto.Columns("Fab").Index) & "'", cCONNECT)
        FrmCostos_Avios_Importados.LblCod_OrdPro.Caption = gexCosto.Value(gexCosto.Columns("op").Index)
        FrmCostos_Avios_Importados.CARGA_GRID
        FrmCostos_Avios_Importados.Show vbModal
        Set FrmCostos_Avios_Importados = Nothing
    Case "COMPOSICION"
        If gexCosto.RowCount = 0 Then Exit Sub
        Call Reporte_Composicion
    Case "REALVSCOTIZADO"
        optNPSimple.Value = "1"
        fraRealCotizado.Visible = True
    Case "TRAZAPART"
        If gexCosto.RowCount = 0 Then Exit Sub
        Call Reporte_Trazabilidad_Partidad
    Case "CONPART"
        If gexCosto.RowCount = 0 Then Exit Sub
        Call Reporte_Consumo_Partidas
    End Select
End Sub

Public Sub Reporte_Consumo_Partidas()
On Error GoTo fin
Dim uu As Object
Dim strSQL1 As String
Dim sRuta_Logo As String
Dim oRs As New Recordset
    
    strSQL1 = "SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sRuta_Logo = DevuelveCampo(strSQL1, cCONNECT)

    strSQL = "Costos_Revisa_Usos_Partidas_Telas_Acabadas_Grupo '" & Trim(gexCosto.Value(gexCosto.Columns("OP").Index)) & "','" & Trim(gexCosto.Value(gexCosto.Columns("Grupo").Index)) & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
Set uu = CreateObject("excel.application")
    uu.workbooks.Open App.Path & "\Rpt_Consumo_Partidas.xlt"
    uu.Visible = True
    uu.displayalerts = False
    uu.run "Reporte", sRuta_Logo, oRs, Trim(gexCosto.Value(gexCosto.Columns("OP").Index)), Trim(gexCosto.Value(gexCosto.Columns("Grupo").Index))
    Set uu = Nothing
    Exit Sub
    
fin:
    Set uu = Nothing
    MsgBox err.Description
End Sub

Public Sub Reporte_Trazabilidad_Partidad()
On Error GoTo fin
Dim uu As Object
Dim strSQL1 As String
Dim sRuta_Logo As String
Dim oRs As New Recordset
    
    strSQL1 = "SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sRuta_Logo = DevuelveCampo(strSQL1, cCONNECT)

    strSQL = "costos_muestra_posicion_partidas_op_crudo_servicio '" & Trim(gexCosto.Value(gexCosto.Columns("OP").Index)) & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
Set uu = CreateObject("excel.application")
    uu.workbooks.Open App.Path & "\RptTrazabilidad_De_Partidas.xlt"
    uu.Visible = True
    uu.displayalerts = False
    uu.run "Reporte", sRuta_Logo, oRs, Trim(gexCosto.Value(gexCosto.Columns("OP").Index))
    Set uu = Nothing
    Exit Sub
    
fin:
    Set uu = Nothing
    MsgBox err.Description
End Sub

Sub Carga_Detalle_Hilos(sql As String, lvTitulo As String, lvGlosa As String, bTipo As Boolean)

  If gexCosto.RowCount = 0 Then Exit Sub
  With frmCosGerenciaDetHilos
    Load frmCosGerenciaDetHilos
    .Caption = lvTitulo
    .strGlosa = lvGlosa
    .lfHilanderia = bTipo
    .strSQL = sql
    .Buscar
    .Show vbModal
  End With
  Set frmCosGerenciaDetHilos = Nothing

End Sub

Private Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, sPrCp As String
    
    If Me.gexCosto.RowCount = 0 Then Exit Sub
    
    strSQL = "select ruta_logo from seguridad..seg_empresas where cod_Empresa='" & vemp1 & "'"
    
    frmCosGerPrint.Show vbModal
    If frmCosGerPrint.bCancel Then
        Unload frmCosGerPrint
        Exit Sub
    End If
    
    If frmCosGerPrint.optProg.Value = False Then
        If frmCosGerPrint.optSoles.Value = True Then
            sValor = "S"
        Else
            sValor = "D"
        End If
    Else
        sValor = ""
    
    End If
    'Programado ó Comprado
    sPrCp = IIf(frmCosGerPrint.optProg, "S", "N")
    Unload frmCosGerPrint
    
    Screen.MousePointer = 11
    
    Set oo = CreateObject("excel.application")
    
    oo.workbooks.Open vRuta & "\ResCostos.xlt"
    oo.Visible = True
    oo.run "REPORTE", gexCosto.Value(gexCosto.Columns("Fab").Index), gexCosto.Value(gexCosto.Columns("OP").Index), sPrCp, "", cCONNECT, sValor
    
    Screen.MousePointer = vbNormal
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
ErrorImpresion:
    Screen.MousePointer = 0
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

Private Sub BuscaFabrica(tipo As Integer)


    Select Case tipo
        Case 1:
                              
                    strSQL = "Select  Nom_Fabrica From TG_FABRICA WHERE Cod_Fabrica = '" & Trim(txtCod_Fabrica) & "'"
                    txtNom_Fabrica.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    SendKeys "{TAB}"
                    
        Case 2:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    oTipo.sQuery = "Select Cod_Fabrica, Nom_Fabrica From TG_FABRICA"
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If codigo <> "" Then
'                         Set GridEX1.Recordset = Nothing
                         txtCod_Fabrica.Text = Trim(codigo)
                         txtNom_Fabrica.Text = Trim(Descripcion)
                         codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    SendKeys "{TAB}"
    End Select
    
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
                ImprimirRealvsCotizado
        Case "SALIR"
            fraRealCotizado.Visible = False
    End Select
End Sub

Private Sub gexCosto_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrMost
Dim fmtAux As JSFmtCondition, iCol As Integer
    
    If gexCosto.RowCount = 0 Or gexCosto.Row < 1 Then Exit Sub
    
    strSQL = "EXEC CT_EXTRAE_COSTOS_TOTALES_POR_OP '" & gexCosto.Value( _
    gexCosto.Columns("Fab").Index) & "', '" & gexCosto.Value( _
    gexCosto.Columns("OP").Index) & "'"
    
    Set gexCostoDet.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Set fmtAux = gexCostoDet.FmtConditions.Add(gexCostoDet.Columns("Nivel").Index, jgexEqual, 1)
    fmtAux.FormatStyle.BackColor = &HC0C000 '&H808000
    fmtAux.FormatStyle.ForeColor = vbBlack
    Set fmtAux = gexCostoDet.FmtConditions.Add(gexCostoDet.Columns("Nivel").Index, jgexEqual, 2)
    fmtAux.FormatStyle.BackColor = vbWhite '&HC0C000
    fmtAux.FormatStyle.ForeColor = vbBlack
    Set fmtAux = gexCostoDet.FmtConditions.Add(gexCostoDet.Columns("Nivel").Index, jgexEqual, 3)
    fmtAux.FormatStyle.BackColor = &HFFFFC0
    fmtAux.FormatStyle.ForeColor = vbBlack
    fmtAux.FormatStyle.FontBold = False
    
    gexCostoDet.Columns("Tipo").Visible = False
    gexCostoDet.Columns("Des_Tipo").Width = 4500
    gexCostoDet.Columns("Prendas").Width = 1400
    gexCostoDet.Columns("Precio_Unitario").Width = 1400
    gexCostoDet.Columns("Importe").Width = 1800
    gexCostoDet.Columns("Nivel").Visible = False
    
    gexCostoDet.Columns("Prendas").Format = "#,##0"
    gexCostoDet.Columns("Precio_Unitario").Format = "#,##0.00"
    gexCostoDet.Columns("Importe").Format = "#,##0.00"
    
    gexCostoDet.Columns("Des_Tipo").Caption = "Concepto"
    
Exit Sub
ErrMost:
End Sub

Private Sub gexCostoDet_DblClick()
    If gexCostoDet.RowCount = 0 Then Exit Sub
    If gexCostoDet.Value(gexCostoDet.Columns("Nivel").Index) <> 2 Then Exit Sub
    
    frmCosDet.sDes = Trim(gexCostoDet.Value(gexCostoDet.Columns("Des_Tipo").Index))
    frmCosDet.sCod_Fabrica = gexCosto.Value(gexCosto.Columns("Fab").Index)
    frmCosDet.sCod_OrdPro = gexCosto.Value(gexCosto.Columns("OP").Index)
    frmCosDet.MostrarDet
    frmCosDet.Show vbModal
End Sub

Private Sub optAnoMes_Click()
    OptVisible
End Sub

Private Sub optAnoMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub optcliente_Click()
    OptVisible
End Sub

Private Sub optCliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub optGrupoTex_Click()
    OptVisible
End Sub

Private Sub optGrupoTex_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub optOP_Click()
    OptVisible
End Sub

Private Sub OptVisible()
    txtCod_OrdPro = ""
    lblDes_EstPro = ""
    txtAbr_Cliente = ""
    txtAbr_Cliente.Tag = ""
    txtNom_Cliente = ""
    txtCod_PurOrd = ""
    TxtCodGrupo = ""
    TxtDesGrupo = ""
    txtAno = ""
    txtMes = ""
    
    fraOP.Visible = optOP
    fraCliente.Visible = optCliente
    fraGrupo.Visible = optGrupoTex
    fraAnoMes.Visible = optAnoMes
    
    
End Sub

Private Sub optOP_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtAbr_Cliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaCliente 1
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        txtAno = Format(txtAno, "0000")
        SendKeys "{TAB}"
    End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaFabrica 1
    End If
End Sub

Private Sub txtCod_OrdPro_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        txtCod_OrdPro = Format(txtCod_OrdPro, "00000")
        strSQL = "SELECT b.Des_EstPro FROM ES_ORDPRO a, ES_ESTPRO b " & _
                 "WHERE a.Cod_OrdPro = '" & txtCod_OrdPro & "' " & _
                 "AND   a.Cod_EstPro = b.Cod_EstPro"
        lblDes_EstPro = DevuelveCampo(strSQL, cCONNECT)
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtCod_PurOrd_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaPurOrd
        SendKeys "{TAB}"
    End If
End Sub

Private Sub TxtCodGrupo_Change()
    If Trim(codigo) <> "" Or Trim(TxtCodGrupo.Text) = "" Then
        Exit Sub
    End If
        Load frmBuscaGrupo
        Set frmBuscaGrupo.oParent = Me
        frmBuscaGrupo.varTipo = "1"
        frmBuscaGrupo.txtCod_GrupoTex = Me.TxtCodGrupo
        frmBuscaGrupo.CARGA_GRID
        frmBuscaGrupo.Show 1
        
        Set frmBuscaGrupo = Nothing
        
        TxtCodGrupo = codigo
        TxtDesGrupo = Descripcion
'        If Trim(Codigo) <> "" Then
'            Me.TxtCodGrupo.Text = Codigo
'            Me.TxtDesGrupo.Text = Descripcion
'            Load FrmOPxGrupo
'            Set FrmOPxGrupo.oParent = Me
'            FrmOPxGrupo.Grupo = Codigo
'            FrmOPxGrupo.CARGAR_DATOS
'            FrmOPxGrupo.Show 1
'            'Me.CmdBuscar.SetFocus
'        End If
        codigo = ""
        Descripcion = ""
End Sub

Private Sub txtDes_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaFabrica 2
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        txtMes = Format(txtMes, "00")
        SendKeys "{TAB}"
    End If
End Sub

Public Sub BuscaCliente(Opcion As Integer)
On Error GoTo fin
Dim iCol As Long
    
'    Flg_ClientePropio = False
'    txtCod_FamGrupo.TabIndex = 19
'    txtDes_FamGrupo.TabIndex = 20
'    txtCod_Tela_tejeduria.TabIndex = 21
'    txtCod_Tela_tejeduria.Enabled = False
    
    txtAbr_Cliente = Trim(txtAbr_Cliente)
    txtNom_Cliente = Trim(txtNom_Cliente)
    strSQL = "SELECT Abr_Cliente, Nom_Cliente, Cod_Cliente FROM TG_CLIENTE WHERE "
    
    Select Case Opcion
    Case 1: strSQL = strSQL & "Abr_Cliente like '%" & txtAbr_Cliente & "%'"
    Case 2: strSQL = strSQL & "Nom_Cliente like '%" & txtNom_Cliente & "%'"
    End Select
    strSQL = strSQL & " ORDER BY Abr_Cliente"
    
    txtAbr_Cliente = ""
    txtAbr_Cliente.Tag = ""
    txtNom_Cliente = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Client Selection"
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Abr_Cliente").Caption = "Abrev."
        .DGridLista.Columns("Abr_Cliente").Width = 700
        .DGridLista.Columns("Nom_Cliente").Caption = "Client"
        .DGridLista.Columns("Nom_Cliente").Width = 5000
        For iCol = 3 To .DGridLista.Columns.Count
            .DGridLista.Columns(iCol).Visible = False
        Next iCol
        
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            txtAbr_Cliente.Tag = Trim(rstAux!Cod_Cliente)
            txtAbr_Cliente = Trim(rstAux!Abr_cliente)
            txtNom_Cliente = Trim(rstAux!Nom_Cliente)
            If Opcion = 1 Then SendKeys "{TAB}"
        End If
    End With
    codigo = "": Descripcion = ""
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Busca Cliente (" & Opcion & ")"
End Sub

Private Sub TxtNom_Cliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaCliente 2
        SendKeys "{TAB}"
    End If
End Sub

Public Sub BuscaPurOrd()
On Error GoTo fin
Dim iCol As Long
    
'    Flg_ClientePropio = False
'    txtCod_FamGrupo.TabIndex = 19
'    txtDes_FamGrupo.TabIndex = 20
'    txtCod_Tela_tejeduria.TabIndex = 21
'    txtCod_Tela_tejeduria.Enabled = False
    
    txtCod_PurOrd = Trim(txtCod_PurOrd)
    strSQL = "SELECT Cod_PurOrd, Fec_DespachoAct, Cod_Destino FROM TG_PURORD " & _
             "WHERE Cod_Cliente = '" & txtAbr_Cliente.Tag & "' " & _
             "AND   Cod_PurOrd LIKE '%" & txtCod_PurOrd & "%' " & _
             "ORDER BY Cod_PurOrd"
    
    txtCod_PurOrd = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Client Selection"
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Cod_PurOrd").Caption = "P.O."
        .DGridLista.Columns("Cod_PurOrd").Width = 2000
        .DGridLista.Columns("Fec_DespachoAct").Caption = "Fecha Despacho"
        .DGridLista.Columns("Fec_DespachoAct").Width = 2500
        For iCol = 3 To .DGridLista.Columns.Count
            .DGridLista.Columns(iCol).Visible = False
        Next iCol
        
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            txtCod_PurOrd = Trim(rstAux!Cod_PurOrd)
        End If
    End With
    codigo = "": Descripcion = ""
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede continuar", vbExclamation + vbOKOnly, _
    "Busca P.O."
End Sub

Private Sub txtNom_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaFabrica 2
        'SendKeys "{TAB}"
    End If
End Sub

Private Sub ReporteComparativoCostos()
On Error GoTo ErrorImpresion
Dim oo As Object, sPrCp As String
Dim sCod_EstCli  As String
Dim sEmpresa As String
Dim varNumCotizacion As Integer

    sCod_EstCli = FixNulos(DevuelveCampo("SELECT COD_ESTCLI FROM ES_ORDPRO WHERE COD_FABRICA + COD_ORDPRO = '" & txtCod_Fabrica.Text & txtCod_OrdPro.Text & "'", cCONNECT), vbString)
    varNumCotizacion = FixNulos(DevuelveCampo("SELECT  NUM_SOLICITUD_COSTEO_ASIGNADA From TG_LOTESTPRO WHERE COD_FABRICA + COD_ORDPRO = '" & txtCod_Fabrica.Text & txtCod_OrdPro.Text & "'", cCONNECT), vbLong)
    sEmpresa = DevuelveCampo("SELECT Des_empresa FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

    ExecuteCommandSQL cCONNECT, "UP_VALIDA_IMPRESION_COMPARATIVO_COSTOS '" & txtCod_Fabrica.Text & "','" & txtCod_OrdPro.Text & "'"
    
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open vRuta & "\CotizadoReal.xlt"
    oo.Visible = True
    oo.displayalerts = False
    oo.run "Reporte", varNumCotizacion, txtCod_Fabrica.Text, txtCod_OrdPro.Text, sCod_EstCli, "S", "N", "R", cCONNECT, "", "", "", "", sEmpresa
    
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
ErrorImpresion:
    Screen.MousePointer = 0
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub


Sub Abrir_Po()
Dim vMensaje As Variant

On Error GoTo errAbrirPo
vMensaje = MsgBox("¿Seguro que desea abri PO/Est.Cliente?", vbYesNo)
If vMensaje = vbNo Then Exit Sub

sCod_Cliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente ='" & gexCosto.Value(gexCosto.Columns("Cliente").Index) & "'", cCONNECT)
strSQL = "es_abre_po_estilo_cliente '" & sCod_Cliente & "','" & gexCosto.Value(gexCosto.Columns("po").Index) & "','" & gexCosto.Value(gexCosto.Columns("est_cli").Index) & "'"
ExecuteCommandSQL cCONNECT, strSQL

MsgBox "Se Abrio Correctamente", vbCritical, "Sistemas Costo"

sCod_Cliente = ""
Exit Sub
errAbrirPo:
    MsgBox err.Description, vbCritical, "Abrir Po/Est.Cliente"
End Sub

Sub Reporte_Composicion()
On Error GoTo ErrorImpresion
Dim oo As Object
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open vRuta & "\RptComposicionTelas_x_NP.xlt"
    oo.Visible = True
    oo.displayalerts = False
    strSQL = "costos_muestra_hilados_por_tela_op '" & gexCosto.Value(gexCosto.Columns("Fab").Index) & "','" & gexCosto.Value(gexCosto.Columns("Op").Index) & "'"
    oo.run "reporte", strSQL, gexCosto.Value(gexCosto.Columns("Fab").Index), gexCosto.Value(gexCosto.Columns("Op").Index), cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte Composicion Tela x NP " & err.Description, vbCritical, "Impresion"
End Sub



Private Sub ImprimirRealvsCotizado()
On Error GoTo ERRX
Dim oo As Object, sEmpresa As String
Dim sCod_EstCli  As String
Dim varNumCotizacion As Integer

    sCod_EstCli = FixNulos(DevuelveCampo("SELECT COD_ESTCLI FROM ES_ORDPRO WHERE COD_FABRICA + COD_ORDPRO = '" & txtCod_Fabrica.Text & txtCod_OrdPro.Text & "'", cCONNECT), vbString)
    varNumCotizacion = FixNulos(DevuelveCampo("SELECT  NUM_SOLICITUD_COSTEO_ASIGNADA From TG_LOTESTPRO WHERE COD_FABRICA + COD_ORDPRO = '" & txtCod_Fabrica.Text & txtCod_OrdPro.Text & "'", cCONNECT), vbLong)
    sEmpresa = DevuelveCampo("SELECT Des_Empresa FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
        
    'ExecuteCommandSQL cCONNECT, "UP_VALIDA_IMPRESION_COMPARATIVO_COSTOS '" & txtCod_Fabrica.Text & "','" & txtCod_OrdPro.Text & "'"
    
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open vRuta & "\rptCostoRealvsCotizado.xlt"
    oo.Visible = True
    oo.displayalerts = False
    If optNPSimple.Value = "1" Then
        oo.run "Reporte", varNumCotizacion, txtCod_Fabrica.Text, txtCod_OrdPro.Text, sCod_EstCli, "S", "N", "R", cCONNECT, "", "", "", "", "N", "", "" ', sEmpresa
    End If
    
    'If optAgrupado.Value = "1" Then
    '    oo.Run "Reporte", varNumCotizacion, txtCod_Fabrica.Text, "", sCod_EstCli, "S", "N", "R", cCONNECT, "", "", "", "", "N"
    'End If
    
    If optUnitario.Value = "1" Then
        oo.run "Reporte", varNumCotizacion, txtCod_Fabrica.Text, txtCod_OrdPro.Text, sCod_EstCli, "S", "N", "R", cCONNECT, "", "", "", "", "S", "", "" ', sEmpresa
    End If
    
    Set oo = Nothing
    Screen.MousePointer = 0

Exit Sub
ERRX:
    MsgBox "Hubo error en la impresion del Reporte Composicion Tela x NP " & err.Description, vbCritical, "Impresion"
End Sub
