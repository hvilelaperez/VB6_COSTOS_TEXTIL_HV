VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmServicioPostTenidoValorizado 
   BorderStyle     =   1  'Fixed Single
   Caption         =   " Servicios Post-Teñido Valorizado"
   ClientHeight    =   1935
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6225
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1935
   ScaleWidth      =   6225
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   120
      TabIndex        =   2
      Top             =   0
      Width           =   6015
      Begin VB.ComboBox cbMes 
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         ItemData        =   "frmServicioPostTenidoValorizado.frx":0000
         Left            =   3120
         List            =   "frmServicioPostTenidoValorizado.frx":0028
         TabIndex        =   8
         Top             =   630
         Width           =   1695
      End
      Begin VB.TextBox txtAno 
         Height          =   360
         Left            =   1200
         TabIndex        =   5
         Top             =   630
         Width           =   1215
      End
      Begin MSDataListLib.DataCombo dcAlmacenes 
         Height          =   315
         Left            =   1200
         TabIndex        =   3
         Top             =   240
         Width           =   4695
         _ExtentX        =   8281
         _ExtentY        =   556
         _Version        =   393216
         Text            =   ""
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Mes"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   2640
         TabIndex        =   7
         Top             =   720
         Width           =   345
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   6
         Top             =   720
         Width           =   315
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacenes"
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   900
      End
   End
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Salir"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4920
      TabIndex        =   1
      Top             =   1320
      Width           =   1215
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3600
      TabIndex        =   0
      Top             =   1320
      Width           =   1215
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   1320
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   120
      X2              =   6120
      Y1              =   1200
      Y2              =   1200
   End
End
Attribute VB_Name = "frmServicioPostTenidoValorizado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSQL As String


Private Sub Form_Load()
    Dim oRs As New Recordset
    strSQL = "SELECT [CODIGO] = COD_ALMACEN, [DESCRIPCION] = COD_ALMACEN + SPACE(2) + UPPER(NOM_ALMACEN) FROM LG_ALMACEN ORDER BY COD_ALMACEN"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    oRs.MoveFirst
    With dcAlmacenes
        Set .RowSource = oRs
        .ListField = "DESCRIPCION"
        .BoundColumn = "CODIGO"
        .BoundText = oRs.Fields("CODIGO").Value
    End With
    txtAno = Year(Date)
    cbMes.ListIndex = 0
End Sub

Private Sub cmdImprimir_Click()
   On Error GoTo ERROR
   Dim oRs As New Recordset
   Dim sMes As String
        
  sMes = Right("000" & CStr(cbMes.ListIndex + 1), 2)
    
   strSQL = "EXECUTE Costos_Ingresos_Post_Tenidos_Mensuales_Almacen '" & dcAlmacenes.BoundText & "', '" & txtAno & "', '" & sMes & "'"
   Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
   If oRs.RecordCount > 0 Then
   
        Dim oo As Object, vRutaLogo As Variant
        Dim sRutaLogo As String
    
        strSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
        sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
        sRutaLogo = CStr(IIf(IsNull(sRutaLogo), "", sRutaLogo))
        
        
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\RptServiciosPostTeñido.XLT"
        oo.DisplayAlerts = False
        oo.Visible = True
        
        oo.Run "REPORTE", CStr(sRutaLogo), oRs, dcAlmacenes.Text, txtAno & "/" & cbMes.List(cbMes.ListIndex)
        Set oo = Nothing
   Else
        MsgBox "No se han encontrado datos para imprirmir....", vbInformation
   End If
   Set oRs = Nothing
   Exit Sub
   
ERROR:
    Set oRs = Nothing
    ErrorHandler err, "[VENTAS] : Ranking de Ventas por Pais-Destino"
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub
