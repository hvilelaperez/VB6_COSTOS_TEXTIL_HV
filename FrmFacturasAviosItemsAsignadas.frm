VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmFacturasAviosItemsAsignadas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "FACTURAS AVIOS/ITEMS ASIGNADAS"
   ClientHeight    =   1590
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6570
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1590
   ScaleWidth      =   6570
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1440
      TabIndex        =   5
      Top             =   960
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   900
      Custom          =   $"FrmFacturasAviosItemsAsignadas.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   80
      TabIndex        =   0
      Top             =   0
      Width           =   6375
      Begin VB.ComboBox CmbAlmacen 
         Height          =   315
         Left            =   960
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   240
         Width           =   2595
      End
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   4680
         TabIndex        =   1
         Top             =   240
         Width           =   1530
         _ExtentX        =   2699
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "MM / yyyy"
         Format          =   55705603
         CurrentDate     =   37987
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   795
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Mes/Año :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3720
         TabIndex        =   2
         Top             =   360
         Width           =   900
      End
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   80
      X2              =   6450
      Y1              =   840
      Y2              =   840
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   960
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmFacturasAviosItemsAsignadas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Sub LlenarCombos()
    LlenaCombo CmbAlmacen, "Select a.Cod_Almacen + space(2) + a.Nom_Almacen+space(100)+ a.Cod_Almacen from lg_almacen a, lg_segalm b  where a.cod_almacen=b.cod_almacen and b.cod_usuario='" & vusu & "' order by 1", cCONNECT
End Sub

Private Sub Form_Load()
    DTAnoMes.Value = Date
    Call LlenarCombos
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR": Call Reporte
        Case "IMPRIMIR_X_FAMILIA": Call ReportePorFamilia
         Case "RESUMEN": Call ImprimirResumen
        Case "SALIR": Unload Me
    End Select
End Sub

'******************************************************************************************************************************************************************************************************************
'==> Procedimientos de Usuario
'******************************************************************************************************************************************************************************************************************
Private Sub ReportePorFamilia()
    On Error GoTo errReporte
    
    Dim oo As Object, lvSql As String
    Dim oRs As New Recordset
    Dim sRutaImg As String
    
    sRutaImg = DevuelveCampo("SELECT Ruta_Logo FROM SEGURIDAD..SEG_EMPRESAS WHERE cod_EMPRESA ='" & vemp & "'", cCONNECT)
    strSQL = "costos_asignacion_mensual_almacenes_items_por_item '" & Trim(Right(Me.CmbAlmacen, 2)) & "','" & _
                                                                      Format(DTAnoMes.Value, "YYYY") & "','" & _
                                                                      Format(DTAnoMes.Value, "MM") & "'"
    
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptFacturasAviosItemsPorFamilia.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaImg, oRs, Trim(CmbAlmacen.Text), _
                                Format(DTAnoMes.Value, "MM") & "/" & Format(DTAnoMes.Value, "YYYY")
    Set oo = Nothing
    Set oRs = Nothing
    
    Exit Sub
errReporte:
        Set oo = Nothing
        Set oRs = Nothing
        MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
    Exit Sub
End Sub

Private Sub Reporte()
    Dim oo As Object, lvSql As String
    On Error GoTo errReporte
    
    strSQL = "costos_asignacion_mensual_almacenes_items '" & Trim(Right(Me.CmbAlmacen, 2)) & "','" & Format(DTAnoMes.Value, "YYYY") & "','" & Format(DTAnoMes.Value, "MM") & "'"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptFacturasAviosItems.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", strSQL, cCONNECT, Format(DTAnoMes.Value, "MM") & "/" & Format(DTAnoMes.Value, "YYYY"), Trim(CmbAlmacen.Text)
    Set oo = Nothing
    Exit Sub
errReporte:
        Set oo = Nothing
        MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
    Exit Sub
End Sub



 Public Sub ImprimirResumen()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = "costos_asignacion_mensual_almacenes_items_por_item '" & Trim(Right(Me.CmbAlmacen, 2)) & "','" & Format(DTAnoMes.Value, "YYYY") & "','" & Format(DTAnoMes.Value, "MM") & "','s'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Asignacion_Men_Alm_Item.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, Format(DTAnoMes.Value, "MM") & "/" & Format(DTAnoMes.Value, "YYYY"), Trim(CmbAlmacen.Text)
Set oo = Nothing
Exit Sub
ErrorImpresion:
   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub
