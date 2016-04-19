VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmAnalisis_Costo_Ventas 
   Caption         =   "Analisis de Costo de Ventas"
   ClientHeight    =   2115
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3630
   LinkTopic       =   "Form1"
   ScaleHeight     =   2115
   ScaleWidth      =   3630
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   600
      TabIndex        =   2
      Top             =   1200
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmAnalisis_Costo_Ventas.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.TextBox TxtAnio 
      Height          =   285
      Left            =   1560
      TabIndex        =   0
      Top             =   600
      Width           =   1215
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   677
      _cy             =   677
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      Caption         =   "Año :"
      Height          =   255
      Left            =   960
      TabIndex        =   1
      Top             =   600
      Width           =   495
   End
End
Attribute VB_Name = "FrmAnalisis_Costo_Ventas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
     Select Case ActionName
         Case "IMPRIMIR"
            Reporte
         Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub TxtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
End Sub




Private Sub Reporte()
On Error GoTo Fin
Dim oo As Object, vRutaLogo As String
Dim STRSQL As String
Dim oRs As adodb.Recordset
Dim oRs1 As adodb.Recordset
Dim oRs2 As adodb.Recordset
Dim oRs3 As adodb.Recordset
Dim oRs4 As adodb.Recordset
Dim oRs5 As adodb.Recordset
    
Dim oRs6 As adodb.Recordset
Dim oRs7 As adodb.Recordset
Dim oRs8 As adodb.Recordset
Dim oRs9 As adodb.Recordset
Dim oRs10 As adodb.Recordset
Dim oRs11 As adodb.Recordset
Dim oRs12 As adodb.Recordset


If vemp = "01" Then
    STRSQL = "exec ct_kardex_mensual_textil_hilo_crudo '20','" & TxtAnio.Text & "','01','','s','S','S','1'"
    Set oRs = GetRecordset(cCONNECT, STRSQL)
    
    If oRs.RecordCount = 0 Then
        MsgBox "No Existen Registros"
        Exit Sub
    End If
        
    STRSQL = "ct_kardex_mensual_textil_telas_crudas '50','" & TxtAnio.Text & "','01','','s','S','S','1'"
    Set oRs1 = GetRecordset(cCONNECT, STRSQL)
    
    STRSQL = "ct_kardex_mensual_textil_telas_acabadas '38','" & TxtAnio.Text & "','01','','s','S','S','1'"
    Set oRs2 = GetRecordset(cCONNECT, STRSQL)
    
    STRSQL = "ct_kardex_mensual_textil_tinto_hilo_tenido  '21','" & TxtAnio.Text & "','01','','s','S','S','1'"
    Set oRs3 = GetRecordset(cCONNECT, STRSQL)
    
    STRSQL = "COSTOS_KARDEX_VALORIZADO_DETALLE_APT_MANUFACTURA '62','" & TxtAnio.Text & "','01','s','s','S',1"
    Set oRs4 = GetRecordset(cCONNECT, STRSQL)
    
    STRSQL = "costos_sunat_costo_ventas_lavanderia '" & TxtAnio.Text & "'"
    Set oRs5 = GetRecordset(cCONNECT, STRSQL)
    
    STRSQL = "COSTOS_CUENTAS_CONTABLES_COSTO_VENTAS '" & TxtAnio.Text & "','HI'"
    Set oRs6 = GetRecordset(cCONNECT, STRSQL)
    
    STRSQL = "COSTOS_CUENTAS_CONTABLES_COSTO_VENTAS '" & TxtAnio.Text & "','TJ'"
    Set oRs7 = GetRecordset(cCONNECT, STRSQL)
    
    STRSQL = "COSTOS_CUENTAS_CONTABLES_COSTO_VENTAS '" & TxtAnio.Text & "','TI'"
    Set oRs8 = GetRecordset(cCONNECT, STRSQL)
    
    STRSQL = "COSTOS_CUENTAS_CONTABLES_COSTO_VENTAS '" & TxtAnio.Text & "','TH'"
    Set oRs9 = GetRecordset(cCONNECT, STRSQL)
    
    STRSQL = "COSTOS_CUENTAS_CONTABLES_COSTO_VENTAS '" & TxtAnio.Text & "','LV'"
    Set oRs10 = GetRecordset(cCONNECT, STRSQL)
        
    STRSQL = "COSTOS_CUENTAS_CONTABLES_COSTO_VENTAS '" & TxtAnio.Text & "','CF'"
    Set oRs11 = GetRecordset(cCONNECT, STRSQL)
    
    STRSQL = "exec ct_kardex_mensual_textil_hilo_crudo '30','" & TxtAnio.Text & "','01','','s','S','S','1'"
    Set oRs12 = GetRecordset(cCONNECT, STRSQL)
Else
    Set oRs = Nothing
    Set oRs1 = Nothing
    Set oRs2 = Nothing
    Set oRs3 = Nothing
    STRSQL = "COSTOS_KARDEX_VALORIZADO_DETALLE_APT_MANUFACTURA '62','" & TxtAnio.Text & "','01','s','s','S',1"
    Set oRs4 = GetRecordset(cCONNECT, STRSQL)
    
    Set oRs5 = Nothing
    Set oRs6 = Nothing
    Set oRs7 = Nothing
    Set oRs8 = Nothing
    Set oRs9 = Nothing
    Set oRs10 = Nothing
    Set oRs11 = Nothing
End If


    
    STRSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS " & _
             "WHERE Cod_Empresa = '" & vemp & "'"
    vRutaLogo = DevuelveCampo(STRSQL, cCONNECT)
    
    Screen.MousePointer = 11
    
    Set oo = CreateObject("excel.application")
    
    oo.Workbooks.Open vRuta & "\Analisis_Costo_Ventas.XLT"
    
    oo.DisplayAlerts = False
    oo.Visible = True
    oo.Run "REPORTE", vRutaLogo, oRs, oRs1, oRs2, oRs3, oRs4, oRs5, oRs6, oRs7, oRs8, oRs9, oRs10, oRs11, "Año : " & TxtAnio.Text, oRs12
    
    
            
    Screen.MousePointer = vbNormal
    Set oo = Nothing
Exit Sub
Fin:
    Screen.MousePointer = vbNormal
    MsgBox err.Description
End Sub

