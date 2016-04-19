VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmConsolidadosMensualMovConfecciones0 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consolidados Mensuales Almacenes Items / Q y C"
   ClientHeight    =   3360
   ClientLeft      =   2370
   ClientTop       =   3660
   ClientWidth     =   6165
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   3360
   ScaleWidth      =   6165
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frOpt 
      Height          =   1455
      Left            =   1800
      TabIndex        =   10
      Top             =   -120
      Visible         =   0   'False
      Width           =   2415
      Begin VB.OptionButton optDetallado 
         Caption         =   "Detallado"
         Height          =   255
         Left            =   600
         TabIndex        =   12
         Top             =   840
         Width           =   975
      End
      Begin VB.OptionButton opResumido 
         Caption         =   "Resumido"
         Height          =   255
         Left            =   600
         TabIndex        =   11
         Top             =   360
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Opciones"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1440
      Left            =   600
      TabIndex        =   6
      Top             =   1200
      Width           =   4815
      Begin VB.Frame fraDetFam 
         Height          =   765
         Left            =   795
         TabIndex        =   13
         Top             =   165
         Width           =   3225
         Begin VB.OptionButton optFam 
            Caption         =   "Resumen Por Familia"
            Height          =   255
            Left            =   795
            TabIndex        =   15
            Top             =   435
            Width           =   1890
         End
         Begin VB.OptionButton optDet 
            Caption         =   "Detallado"
            Height          =   255
            Left            =   795
            TabIndex        =   14
            Top             =   150
            Value           =   -1  'True
            Width           =   1455
         End
      End
      Begin VB.OptionButton OptDolares 
         Caption         =   "Dolares"
         Height          =   255
         Left            =   3480
         TabIndex        =   9
         Top             =   1095
         Width           =   855
      End
      Begin VB.OptionButton OptSoles 
         Caption         =   "Soles"
         Height          =   255
         Left            =   2280
         TabIndex        =   8
         Top             =   1095
         Width           =   735
      End
      Begin VB.OptionButton OptKilos 
         Caption         =   "Kilos/Unidades"
         Height          =   255
         Left            =   480
         TabIndex        =   7
         Top             =   1095
         Value           =   -1  'True
         Width           =   1455
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1830
      TabIndex        =   5
      Top             =   2715
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmConsolidadosMensualMovConfecciones.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6135
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   4095
      End
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   1560
         TabIndex        =   3
         Top             =   720
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   23986179
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   480
         TabIndex        =   4
         Top             =   840
         Width           =   750
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         Height          =   195
         Index           =   2
         Left            =   480
         TabIndex        =   2
         Top             =   315
         Width           =   660
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   2040
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmConsolidadosMensualMovConfecciones0"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Dim Tip_Item, Tip_Presentacion, Flg_Pre_Tenido As String
Dim sOpcion As Integer

Private Sub cboAlmacen_Click()
Tip_Item = DevuelveCampo("select tip_item from LG_ALMACEN where cod_almacen ='" & Mid(cboAlmacen.Text, 1, 2) & "'", cCONNECT)
Tip_Presentacion = DevuelveCampo("select Tip_Presentacion from LG_ALMACEN where cod_almacen ='" & Mid(cboAlmacen.Text, 1, 2) & "'", cCONNECT)
End Sub

Private Sub Form_Load()
DTAnoMes.Value = Date
FillAlmacen
End Sub

Private Sub FillAlmacen()
Dim rstAux As ADODB.Recordset
    
    strSQL = "COSTOS_MUESTRA_LG_ALMACENES '" & vusu & "'"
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

Private Sub Form_Unload(Cancel As Integer)
If Not oparent Is Nothing Then oparent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"

  If Tip_Item = "I" And Not frOpt.Visible Then
    frOpt.Visible = True
  Else
    Call Reporte
  End If
  
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvOpcion As String
Dim Cadena, Cadena1 As String
    If OptKilos Then
        sOpcion = 0
        lvOpcion = " EN KILOS"
        If Tip_Item = "I" Then lvOpcion = " EN UNIDADES"
    ElseIf OptSoles Then
        sOpcion = 1
        lvOpcion = " EN SOLES"
    Else
        sOpcion = 2
        lvOpcion = " EN DOLARES"
    End If

    Set oo = CreateObject("excel.application")
    
    If Tip_Item = "T" And Tip_Presentacion = "C" Then
        Cadena = "costos_lg_almacen_tela_cruda_confecciones_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        Cadena1 = "costos_lg_almacen_tela_cruda_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
        oo.Workbooks.Open vRuta & "\RptConsolidadoMensualAlmConf.XLT"
    ElseIf Tip_Item = "T" And Tip_Presentacion = "T" Then
        If optDet.Value Then
            Cadena = "costos_lg_almacen_tela_acabada_confecciones_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
            Cadena1 = "costos_lg_almacen_tela_acabada_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
            oo.Workbooks.Open vRuta & "\RptConsolidadoMensualAlmConfCruda.XLT"
        Else
            Cadena = "costos_lg_almacen_tela_acabada_confecciones_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
            Cadena1 = "costos_lg_almacen_tela_acabada_consolidado_mensual_Resumen '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion)
            oo.Workbooks.Open vRuta & "\RptConsolidadoMensualAlmConfCruda_Resumen.XLT"
        End If
        
    ElseIf Tip_Item = "I" Then
        Cadena = "costos_lg_almacen_items_consolidado_mensual_Tipos_Mov '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        Cadena1 = "costos_lg_almacen_items_consolidado_mensual '" & Mid(cboAlmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & Val(sOpcion) & ",'" & IIf(opResumido, "N", "S") & "'"
        oo.Workbooks.Open vRuta & "\RptConsolidadoMensualItems.XLT"
        lvOpcion = lvOpcion & IIf(opResumido, " RESUMIDO", " DETALLADO")
    Else
        MsgBox "Consolidado no disponible para Almacén selecionado", vbInformation
        Exit Sub
    End If
    
    oo.Visible = True
    oo.DisplayAlerts = False
    
    If Tip_Item = "I" Then
      oo.Run "reporte", Cadena, Cadena1, cboAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00"), cCONNECT, lvOpcion, opResumido
    Else
      oo.Run "reporte", Cadena, Cadena1, cboAlmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00"), cCONNECT, lvOpcion
    End If
    
    Set oo = Nothing
    Unload Me
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub
