VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmConsultas_Varias_tintoreria 
   Caption         =   "Consultas Varias Tintoreria"
   ClientHeight    =   7515
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9765
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7515
   ScaleWidth      =   9765
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   9735
      Begin VB.OptionButton Option1 
         Caption         =   "1. Datos Referenciales por Máquina"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Value           =   -1  'True
         Width           =   3015
      End
      Begin VB.OptionButton Option1 
         Caption         =   "2. Tiempos de Proceso por Máquina"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   8
         Top             =   600
         Width           =   3015
      End
      Begin VB.OptionButton Option1 
         Caption         =   "3. Costos por Segmento Proceso"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   7
         Top             =   960
         Width           =   2775
      End
      Begin VB.TextBox txtProcesoCod 
         Enabled         =   0   'False
         Height          =   320
         Left            =   3795
         MaxLength       =   3
         TabIndex        =   6
         Top             =   930
         Width           =   495
      End
      Begin VB.TextBox txtProcesoDes 
         Enabled         =   0   'False
         Height          =   320
         Left            =   4305
         MaxLength       =   55
         TabIndex        =   5
         Top             =   930
         Width           =   2895
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   720
         Left            =   7920
         TabIndex        =   3
         Top             =   360
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   1270
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1300
         ControlHeigth   =   700
         ControlSeparator=   110
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Proceso"
         Height          =   195
         Left            =   3120
         TabIndex        =   10
         Top             =   1000
         Width           =   585
      End
   End
   Begin VB.Frame Frame2 
      Height          =   5175
      Left            =   0
      TabIndex        =   0
      Top             =   1440
      Width           =   9735
      Begin GridEX20.GridEX GridEX1 
         Height          =   4800
         Left            =   75
         TabIndex        =   1
         Top             =   240
         Width           =   9570
         _ExtentX        =   16880
         _ExtentY        =   8467
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "FrmConsultas_Varias_tintoreria.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "FrmConsultas_Varias_tintoreria.frx":0352
         Column(2)       =   "FrmConsultas_Varias_tintoreria.frx":041A
         FormatStylesCount=   8
         FormatStyle(1)  =   "FrmConsultas_Varias_tintoreria.frx":04BE
         FormatStyle(2)  =   "FrmConsultas_Varias_tintoreria.frx":05F6
         FormatStyle(3)  =   "FrmConsultas_Varias_tintoreria.frx":06A6
         FormatStyle(4)  =   "FrmConsultas_Varias_tintoreria.frx":075A
         FormatStyle(5)  =   "FrmConsultas_Varias_tintoreria.frx":0832
         FormatStyle(6)  =   "FrmConsultas_Varias_tintoreria.frx":08EA
         FormatStyle(7)  =   "FrmConsultas_Varias_tintoreria.frx":09CA
         FormatStyle(8)  =   "FrmConsultas_Varias_tintoreria.frx":0E82
         ImageCount      =   1
         ImagePicture(1) =   "FrmConsultas_Varias_tintoreria.frx":12CE
         PrinterProperties=   "FrmConsultas_Varias_tintoreria.frx":1620
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   720
      Left            =   2520
      TabIndex        =   4
      Top             =   6720
      Width           =   4770
      _ExtentX        =   8414
      _ExtentY        =   1270
      Custom          =   $"FrmConsultas_Varias_tintoreria.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1500
      ControlHeigth   =   700
      ControlSeparator=   110
   End
End
Attribute VB_Name = "FrmConsultas_Varias_tintoreria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo, Descripcion As String

Public DTAnoMes As String

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    If Option1(0).Value = True Then
        Call CargarGrilla(" EXEC costos_muestra_Tintoreria_Telas_Maquinas_Tenido_Datos_Referenciales '" & Year(DTAnoMes) & "','" & Format(Month(Me.DTAnoMes), "00") & "'")
    ElseIf Option1(1).Value = True Then
        Call CargarGrilla(" EXEC COSTOS_TI_MUESTRA_TIEMPOS_MAQUINAS_TINTO_SEGUN_PROCESOS '" & Year(DTAnoMes) & "','" & Format(Month(Me.DTAnoMes), "00") & "'")
    Else
        Call CargarGrilla(" EXEC costos_muestra_Tintoreria_Telas_Maquinas_Tenido_Segmentos_Costeo '" & Year(DTAnoMes) & "','" & Format(Month(Me.DTAnoMes), "00") & "','" & Trim(txtProcesoCod.Text) & "'")
    End If
End Sub

Sub CargarGrilla(ByVal strSql As String)
On Error GoTo hand

  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
  
Exit Sub
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            If GridEX1.RowCount > 0 Then
                If Option1(0).Value = True Then
                    Call IMPRIMIR_CONSULTAS_VARIAS_TINTORERIA("\RptCostos_Tinto_Datos_Referenciales.XLT")
                ElseIf Option1(1).Value = True Then
                    Call IMPRIMIR_CONSULTAS_VARIAS_TINTORERIA("\RptCostos_Tinto_Tiempos_Proceso.XLT")
                Else
                    Call IMPRIMIR_CONSULTAS_VARIAS_TINTORERIA("\RptCostos_Tinto_Costos_Segmento.XLT")
                End If
            End If
        
        Case "IMPRIMIR2"
            If GridEX1.RowCount > 0 Then
                If Option1(2).Value = True Then
                    Call IMPRIMIR_CONSULTAS_VARIAS_TINTORERIA_DETALLE
                Else
                    MsgBox "Debe elegir la opcion 3. Verificar."
                End If
            End If
            
        Case "SALIR"
            Unload Me
            
    End Select
End Sub

Sub IMPRIMIR_CONSULTAS_VARIAS_TINTORERIA(ByVal vExcel As String)
On Error GoTo ErrorImpresion
    Dim oo As Object
     
    Dim Adors1 As New ADODB.Recordset
    Dim rutaLogo As String
    rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
    
'    strSql = " EXEC costos_muestra_Tintoreria_Telas_Maquinas_Tenido_Segmentos_Costeo '" & Year(DTAnoMes) & "','" & Format(Month(Me.DTAnoMes), "00") & "','" & Trim(txtProcesoCod.Text) & "','" & 1 & "','" & 2 & "'"
'
'    Set Adors1 = CargarRecordSetDesconectado(strSql, cCONNECT)
    Set Adors1 = GridEX1.ADORecordset
    If Adors1.RecordCount > 0 Then
        Set oo = CreateObject("Excel.Application")
            oo.Workbooks.Open vRuta & vExcel
            oo.Visible = True
            oo.displayalerts = False
            
            If Option1(2).Value = True Then
                oo.Run "Reporte", Adors1, rutaLogo, Year(DTAnoMes), Format(Month(Me.DTAnoMes), "00"), Trim(txtProcesoCod.Text), Trim(txtProcesoDes.Text)
            Else
                oo.Run "Reporte", Adors1, rutaLogo, Year(DTAnoMes), Format(Month(Me.DTAnoMes), "00")
            End If
            
        Set oo = Nothing
    Else
        MsgBox "No hay datos para mostrar"
    End If
Exit Sub
ErrorImpresion:
       Screen.MousePointer = vbNormal
        Set oo = Nothing
        MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

Sub IMPRIMIR_CONSULTAS_VARIAS_TINTORERIA_DETALLE()
On Error GoTo ErrorImpresion
    Dim oo As Object
     
    Dim Adors1 As New ADODB.Recordset
    Dim rutaLogo As String
    rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
    
    strSql = " EXEC costos_muestra_Tintoreria_Telas_Maquinas_Tenido_Segmentos_Costeo_Detalle '" & Year(DTAnoMes) & "','" & Format(Month(Me.DTAnoMes), "00") & "','" & Trim(txtProcesoCod.Text) & "','" & Format(GridEX1.Value(GridEX1.Columns("Fecha_Inicio").Index), "dd/mm/yyyy hh:mm:ss") & "','" & Format(GridEX1.Value(GridEX1.Columns("Fecha_Fin").Index), "dd/mm/yyyy hh:mm:ss") & "'"
    
    Set Adors1 = CargarRecordSetDesconectado(strSql, cCONNECT)
    
    If Adors1.RecordCount > 0 Then
        Set oo = CreateObject("Excel.Application")
            oo.Workbooks.Open vRuta & "\RptCostos_Tinto_Costos_Segmento_Detalle.XLT"
            oo.Visible = True
            oo.displayalerts = False
            oo.Run "Reporte", Adors1, rutaLogo, Year(DTAnoMes), Format(Month(Me.DTAnoMes), "00"), Trim(txtProcesoCod.Text), Trim(txtProcesoDes.Text), GridEX1.Value(GridEX1.Columns("Fecha_Inicio").Index), GridEX1.Value(GridEX1.Columns("Fecha_Fin").Index)
        Set oo = Nothing
    Else
        MsgBox "No hay datos para mostrar"
    End If
Exit Sub
ErrorImpresion:
       Screen.MousePointer = vbNormal
        Set oo = Nothing
        MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion Detalle"
End Sub

Private Sub Option1_Click(Index As Integer)
    If Index = 2 Then
        txtProcesoCod.Enabled = True
        txtProcesoDes.Enabled = True
        txtProcesoCod.SetFocus
    Else
        txtProcesoCod.Enabled = False
        txtProcesoDes.Enabled = False
    End If
End Sub

Public Sub BUSCA_PROCESO(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
'        Case 1:
'                    strSql = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.Txt_Tipo.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
'                    Me.Txt_Planilla.Text = Trim(DevuelveCampo(strSql, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
'                    If Tipo = 2 Then
'                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.Txt_Planilla.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
'                    Else
'                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
'                    End If
                    
                    oTipo.sQuery = " exec costos_muestra_Tintoreria_Telas_Maquinas_Tenido_Segmentos_Costeo_Procesos '" & Year(DTAnoMes) & "','" & Format(Month(Me.DTAnoMes), "00") & "'"
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtProcesoCod.Text = Trim(Codigo)
                        Me.txtProcesoDes.Text = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
                    FunctButt2.SetFocus
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA PROCESO"
End Sub

Private Sub txtProcesoCod_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCA_PROCESO(2)
    End If
End Sub
