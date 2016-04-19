VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmStockValorizadosTextilMensual 
   Caption         =   "Stock Valorizados Textiles Mensuales"
   ClientHeight    =   6195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7965
   LinkTopic       =   "Form1"
   ScaleHeight     =   6195
   ScaleWidth      =   7965
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   2895
      Left            =   360
      TabIndex        =   9
      Top             =   2640
      Width           =   7335
      Begin VB.Frame fraQuimicos 
         Height          =   1575
         Left            =   3000
         TabIndex        =   27
         Top             =   480
         Width           =   3615
         Begin VB.OptionButton optAviosQyc 
            Caption         =   "Quimicos y Colorantes"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   28
            Top             =   360
            Value           =   -1  'True
            Width           =   2775
         End
      End
      Begin VB.OptionButton optQuimicosCol 
         Caption         =   "Avios Rep. Quimicos y Colorantes"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   26
         Top             =   2160
         Width           =   2535
      End
      Begin VB.Frame fraTintoreriaHilos 
         Height          =   1575
         Left            =   3000
         TabIndex        =   23
         Top             =   480
         Width           =   3615
         Begin VB.OptionButton optHiladoTeñido 
            Caption         =   "HiladoTeñido"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   25
            Top             =   840
            Width           =   1695
         End
         Begin VB.OptionButton optHiladoCrudo 
            Caption         =   "Hilado Crudo"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   24
            Top             =   360
            Value           =   -1  'True
            Width           =   1695
         End
      End
      Begin VB.Frame fraTintoreriaTelas 
         Height          =   1575
         Left            =   3000
         TabIndex        =   20
         Top             =   480
         Width           =   3615
         Begin VB.OptionButton optTelaCruda 
            Caption         =   "Tela Cruda"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   22
            Top             =   360
            Value           =   -1  'True
            Width           =   1695
         End
         Begin VB.OptionButton optTelaAcabada 
            Caption         =   "Tela Acabada"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   21
            Top             =   840
            Width           =   1695
         End
      End
      Begin VB.Frame fraTejeduria 
         Height          =   1575
         Left            =   3000
         TabIndex        =   17
         Top             =   480
         Width           =   3615
         Begin VB.OptionButton opTejTelaCruda 
            Caption         =   "Tela Cruda"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   19
            Top             =   840
            Width           =   1695
         End
         Begin VB.OptionButton optTejHilados 
            Caption         =   "Hilados"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   18
            Top             =   360
            Value           =   -1  'True
            Width           =   1695
         End
      End
      Begin VB.Frame fraHilanderia 
         Height          =   1575
         Left            =   3000
         TabIndex        =   14
         Top             =   480
         Width           =   3615
         Begin VB.OptionButton optFardos 
            Caption         =   "Fardos"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   16
            Top             =   360
            Value           =   -1  'True
            Width           =   1695
         End
         Begin VB.OptionButton optHilados 
            Caption         =   "Hilados"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   15
            Top             =   840
            Width           =   1695
         End
      End
      Begin VB.OptionButton optTintoreriaHilos 
         Caption         =   "Tintoreria de Hilos"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   13
         Top             =   1680
         Width           =   2535
      End
      Begin VB.OptionButton optTintoreriaTelas 
         Caption         =   "Tintoreria de Telas"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   12
         Top             =   1200
         Width           =   2535
      End
      Begin VB.OptionButton optTejeduria 
         Caption         =   "Tejeduria"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   11
         Top             =   720
         Width           =   1695
      End
      Begin VB.OptionButton optHilanderia 
         Caption         =   "Hilanderia"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   360
      TabIndex        =   1
      Top             =   960
      Width           =   7335
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   3120
         MaxLength       =   2
         TabIndex        =   5
         Top             =   960
         Width           =   615
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   1320
         MaxLength       =   4
         TabIndex        =   4
         Top             =   960
         Width           =   735
      End
      Begin MSDataListLib.DataCombo dcAlmacen 
         Height          =   315
         Left            =   1350
         TabIndex        =   2
         Top             =   360
         Width           =   3945
         _ExtentX        =   6959
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         Text            =   ""
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Año: "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   360
         TabIndex        =   7
         Top             =   960
         Width           =   420
      End
      Begin VB.Label Label3 
         Caption         =   "Mes: "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2520
         TabIndex        =   6
         Top             =   960
         Width           =   375
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   360
         TabIndex        =   3
         Top             =   405
         Width           =   720
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2760
      TabIndex        =   8
      Top             =   5640
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmStockValorizadosTextilMensual.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6720
      Top             =   5640
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      Caption         =   "STOCKS VALORIZADOS MENSUALES"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1920
      TabIndex        =   0
      Top             =   240
      Width           =   3975
   End
End
Attribute VB_Name = "FrmStockValorizadosTextilMensual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public CODIGO As String, DESCRIPCION As String, tipoAdd As String
Private strSql As String
Private iOpcion As Integer
Public SQL As String

Private Sub CargaAlmacen(strSql As String)
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    With dcAlmacen
        Set .RowSource = oRs
        .BoundColumn = "COD_ALMACEN"
        .ListField = "NOM_ALMACEN"
    End With
    Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cargar Almacenes"
End Sub

Private Sub Form_Load()
SQL = "select Cod_Almacen, Nom_Almacen from hi_almacen where tip_item = 'f' and flg_fardos_propios = 'S'"
Call CargaAlmacen(SQL)
dcAlmacen.BoundText = ""
    
    fraHilanderia.Visible = True
    fraTejeduria.Visible = False
    fraTintoreriaTelas.Visible = False
    fraTintoreriaHilos.Visible = False
    fraQuimicos.Visible = False
End Sub

Sub Reporte()
On Error GoTo errReporte
Dim oo As Object
Dim sRuta_Logo As String
Dim sector As String
Dim sAlmacen As String
Dim strSql As String
Dim xlt As String
 
If optHilanderia.Value = True Then

    If optFardos.Value = True Then
        sector = "Hilanderia - Fardos"
        strSql = "costos_stocks_valorizados_materia_prima_fibras '" & dcAlmacen.BoundText & "','" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "'"
        xlt = "\RptStockValorizadosHilanderiaFardos.XLT"
    End If
    
    If optHilados.Value = True Then
        sector = "Hilanderia - Hilados"
        strSql = "costos_stocks_valorizados_hilados_mensual '" & dcAlmacen.BoundText & "','" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "'"
        xlt = "\RptStockValorizadosTextilMensual.XLT"
    End If
    
End If

If optTejeduria.Value = True Then
    
    If optTejHilados.Value = True Then
        sector = "Tejeduria - Hilados"
        strSql = "costos_stocks_valorizados_hilados_tejeduria_mensual '" & dcAlmacen.BoundText & "','" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "'"
        xlt = "\RptStockValorizadosTejeduriaHilados.XLT"
    End If
    
    
    If opTejTelaCruda.Value = True Then
        sector = "Tejeduria - Tela Cruda"
        strSql = "costos_stocks_valorizados_tela_cruda_tejeduria_mensual '" & dcAlmacen.BoundText & "','" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "'"
        xlt = "\RptStockValorizadosTejeduriaTelaCruda.XLT"
    End If

End If

If optTintoreriaTelas.Value = True Then
    
    If optTelaCruda.Value = True Then
        sector = "Tintoreria Telas - Tela Cruda"
        strSql = "costos_stocks_valorizados_tela_cruda_tintoreria_mensual '" & dcAlmacen.BoundText & "','" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "'"
        xlt = "\RptStockValorizadosTintoreriaTelaCruda.XLT"
    End If
    
    
    If optTelaAcabada.Value = True Then
        sector = "Tintoreria Telas - Tela Acabada"
        strSql = "costos_stocks_valorizados_tela_tenida_tintoreria_mensual '" & dcAlmacen.BoundText & "','" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "'"
        xlt = "\RptStockValorizadosTintoreriaTelaAcabada.XLT"
    End If
    
End If

If optTintoreriaHilos.Value = True Then
    
    If optHiladoCrudo.Value = True Then
        sector = "Tintoreria Hilos - Hilado Crudo"
        strSql = "costos_stocks_valorizados_hilado_crudo_tintoreria_mensual '" & dcAlmacen.BoundText & "','" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "'"
        xlt = "\RptStockValorizadosTintoreriaHilosHiladoCrudo.XLT"
        
    End If
    
    If optHiladoTeñido.Value = True Then
        sector = "Tintoreria Hilos - Hilado Teñido"
        strSql = "costos_stocks_valorizados_hilado_tenido_tintoreria_mensual '" & dcAlmacen.BoundText & "','" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "'"
        xlt = "\RptStockValorizadosTintoreriaHilosHiladoTeñido.XLT"
    End If

End If

If optQuimicosCol.Value = True Then
        If optAviosQyc.Value = True Then
        sector = "Avios, Repuestos, Quimicos y Colorantes - QyC"
        strSql = "costos_stocks_valorizados_items_mensual '" & dcAlmacen.BoundText & "','" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "'"
        xlt = "\RptStockValorizadosAviosQyc.XLT"
        End If
End If




sAlmacen = dcAlmacen.Text & "(" & UCase(dcAlmacen.BoundText) & ")"

 
Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & xlt
oo.Visible = True
oo.DisplayAlerts = False

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

oo.Visible = True
oo.DisplayAlerts = False
oo.Run "reporte", strSql, cCONNECT, rutaLogo, sAlmacen, sector, txtAno, txtMes

Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub





Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"

If dcAlmacen.Text = "" Then
MsgBox "Selecciones Almacen", vbExclamation, "Mensaje"
Exit Sub
End If


If txtAno.Text = "" Then
MsgBox "Ingrese Año", vbExclamation, "Mensaje"
txtAno.SetFocus
Exit Sub
End If


If txtMes.Text = "" Then
MsgBox "Ingrese Mes", vbExclamation, "Mensaje"
txtMes.SetFocus
Exit Sub
End If

Reporte
Case "SALIR"
  Unload Me
End Select
End Sub

Private Sub optAviosQyc_Click()
 SQL = "SELECT Cod_Almacen, Nom_Almacen FROM LG_ALMACEN WHERE TIP_ITEM = 'I'"

    Call CargaAlmacen(SQL)
    dcAlmacen.BoundText = ""
End Sub

Private Sub opTejTelaCruda_Click()
    SQL = "select * from tx_almacen where tip_item = 'T' AND TIP_PRESENTACION = 'C'AND FLG_PRE_TENIDO = 'N'"
    Call CargaAlmacen(SQL)
    dcAlmacen.BoundText = ""
End Sub

Private Sub optFardos_Click()
SQL = "select Cod_Almacen, Nom_Almacen from hi_almacen where tip_item = 'f' and flg_fardos_propios = 'S'"
Call CargaAlmacen(SQL)
dcAlmacen.BoundText = ""
End Sub

Private Sub optHiladoCrudo_Click()
    SQL = "select Cod_Almacen, Nom_Almacen from tx_almacen where tip_item = 'h' and tip_presentacion = 'C' AND FLG_hilados_propios = 's' AND FLG_PRE_TENIDO = 'S'"

    Call CargaAlmacen(SQL)
    dcAlmacen.BoundText = ""
End Sub

Private Sub optHilados_Click()
SQL = "SELECT COD_ALMACEN, NOM_ALMACEN FROM HI_ALMACEN WHERE TIP_ITEM = 'H'"
Call CargaAlmacen(SQL)
dcAlmacen.BoundText = ""
End Sub

Private Sub optHiladoTeñido_Click()
    SQL = "select  Cod_Almacen, Nom_Almacen from tx_almacen where tip_item = 'h' and tip_presentacion = 't' AND FLG_hilados_propios = 's'"
    Call CargaAlmacen(SQL)
    dcAlmacen.BoundText = ""
End Sub

Private Sub optHilanderia_Click()

If optFardos.Value = True Then
SQL = "select Cod_Almacen, Nom_Almacen from hi_almacen where tip_item = 'f' and flg_fardos_propios = 'S'"
Else
SQL = "SELECT COD_ALMACEN, NOM_ALMACEN FROM HI_ALMACEN WHERE TIP_ITEM = 'H'"

End If

Call CargaAlmacen(SQL)
dcAlmacen.BoundText = ""

    fraHilanderia.Visible = True
    fraTejeduria.Visible = False
    fraTintoreriaTelas.Visible = False
    fraTintoreriaHilos.Visible = False
    fraQuimicos.Visible = False
End Sub

Private Sub optQuimicosCol_Click()
    
    SQL = "SELECT Cod_Almacen, Nom_Almacen FROM LG_ALMACEN WHERE TIP_ITEM = 'I'"

    Call CargaAlmacen(SQL)
    dcAlmacen.BoundText = ""

    fraHilanderia.Visible = False
    fraTejeduria.Visible = False
    fraTintoreriaTelas.Visible = False
    fraTintoreriaHilos.Visible = False
    fraQuimicos.Visible = True
End Sub

Private Sub optTejeduria_Click()

If optTejHilados.Value = True Then
SQL = "select * from tx_almacen where tip_item = 'h' and tip_presentacion = 'c' and flg_hilados_propios = 's'"
Else
SQL = "select * from tx_almacen where tip_item = 'T' AND TIP_PRESENTACION = 'C'AND FLG_PRE_TENIDO = 'N'"
End If


    Call CargaAlmacen(SQL)
    dcAlmacen.BoundText = ""
    fraHilanderia.Visible = False
    fraTejeduria.Visible = True
    fraTintoreriaTelas.Visible = False
    fraTintoreriaHilos.Visible = False
    fraQuimicos.Visible = False
    
End Sub

Private Sub optTejHilados_Click()
SQL = "select * from tx_almacen where tip_item = 'h' and tip_presentacion = 'c' and flg_hilados_propios = 's'"
Call CargaAlmacen(SQL)
dcAlmacen.BoundText = ""
End Sub

Private Sub optTelaAcabada_Click()
SQL = "select Cod_Almacen, Nom_Almacen from tx_almacen where tip_item = 'T' and tip_presentacion = 'T'AND FLG_PRINCIPAL = 'S'"
    Call CargaAlmacen(SQL)
    dcAlmacen.BoundText = ""
End Sub

Private Sub optTelaCruda_Click()
    SQL = "select Cod_Almacen, Nom_Almacen  from tx_almacen where tip_item = 'T' and tip_presentacion = 'c' and flg_pre_tenido  = 'S'"
    Call CargaAlmacen(SQL)
    dcAlmacen.BoundText = ""
End Sub

Private Sub optTintoreriaHilos_Click()
If optHiladoCrudo.Value = True Then
SQL = "select Cod_Almacen, Nom_Almacen from tx_almacen where tip_item = 'h' and tip_presentacion = 'C' AND FLG_hilados_propios = 's' AND FLG_PRE_TENIDO = 'S'"
Else
SQL = "select  Cod_Almacen, Nom_Almacen from tx_almacen where tip_item = 'h' and tip_presentacion = 't' AND FLG_hilados_propios = 's'"
End If
    Call CargaAlmacen(SQL)
    dcAlmacen.BoundText = ""
    fraHilanderia.Visible = False
    fraTejeduria.Visible = False
    fraTintoreriaTelas.Visible = False
    fraTintoreriaHilos.Visible = True
    fraQuimicos.Visible = False
End Sub

Private Sub optTintoreriaTelas_Click()
If optTelaCruda.Value = True Then
SQL = "select Cod_Almacen, Nom_Almacen  from tx_almacen where tip_item = 'T' and tip_presentacion = 'c' and flg_pre_tenido  = 'S'"
Else
SQL = "select Cod_Almacen, Nom_Almacen from tx_almacen where tip_item = 'T' and tip_presentacion = 'T'AND FLG_PRINCIPAL = 'S'"
End If
      Call CargaAlmacen(SQL)
    dcAlmacen.BoundText = ""
    
    fraHilanderia.Visible = False
    fraTejeduria.Visible = False
    fraTintoreriaTelas.Visible = True
    fraTintoreriaHilos.Visible = False
    fraQuimicos.Visible = False

End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
   txtMes.SetFocus
 Else

   Call SoloNumeros(txtAno, KeyAscii)
 End If
End Sub


Private Sub txtMes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    FunctButt1.SetFocus
  Else
  Call SoloNumeros(txtMes, KeyAscii)
 End If
End Sub
