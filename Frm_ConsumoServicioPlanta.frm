VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_ConsumoServicioPlanta 
   Caption         =   "Orden de Trabajo Tintorería"
   ClientHeight    =   6840
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12180
   LinkTopic       =   "Form1"
   ScaleHeight     =   6840
   ScaleWidth      =   12180
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   5175
      Left            =   0
      TabIndex        =   7
      Top             =   960
      Width           =   12015
      Begin GridEX20.GridEX GridEX1 
         Height          =   4800
         Left            =   75
         TabIndex        =   8
         Top             =   240
         Width           =   11850
         _ExtentX        =   20902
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
         ImagePicture1   =   "Frm_ConsumoServicioPlanta.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "Frm_ConsumoServicioPlanta.frx":0352
         Column(2)       =   "Frm_ConsumoServicioPlanta.frx":041A
         FormatStylesCount=   8
         FormatStyle(1)  =   "Frm_ConsumoServicioPlanta.frx":04BE
         FormatStyle(2)  =   "Frm_ConsumoServicioPlanta.frx":05F6
         FormatStyle(3)  =   "Frm_ConsumoServicioPlanta.frx":06A6
         FormatStyle(4)  =   "Frm_ConsumoServicioPlanta.frx":075A
         FormatStyle(5)  =   "Frm_ConsumoServicioPlanta.frx":0832
         FormatStyle(6)  =   "Frm_ConsumoServicioPlanta.frx":08EA
         FormatStyle(7)  =   "Frm_ConsumoServicioPlanta.frx":09CA
         FormatStyle(8)  =   "Frm_ConsumoServicioPlanta.frx":0E82
         ImageCount      =   1
         ImagePicture(1) =   "Frm_ConsumoServicioPlanta.frx":12CE
         PrinterProperties=   "Frm_ConsumoServicioPlanta.frx":1620
      End
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   11775
      Begin VB.TextBox txtDes 
         Height          =   320
         Left            =   2040
         MaxLength       =   55
         TabIndex        =   2
         Top             =   297
         Width           =   2295
      End
      Begin VB.TextBox txtCod 
         Height          =   320
         Left            =   960
         MaxLength       =   6
         TabIndex        =   1
         Top             =   297
         Width           =   1095
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   9000
         TabIndex        =   3
         Top             =   250
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   6600
         TabIndex        =   4
         Top             =   285
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   91553795
         CurrentDate     =   37987
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Maquina :"
         Height          =   195
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Width           =   705
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   4800
         TabIndex        =   5
         Top             =   360
         Width           =   750
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   540
      Left            =   2400
      TabIndex        =   9
      Top             =   6240
      Width           =   6585
      _ExtentX        =   11615
      _ExtentY        =   953
      Custom          =   $"Frm_ConsumoServicioPlanta.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   510
      ControlSeparator=   10
   End
End
Attribute VB_Name = "Frm_ConsumoServicioPlanta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String, lvCod_Area As String, lvAno As String, lvMes As String

Private Sub configura_grid()

GridEX1.Columns("Id_Ot").Width = 705
GridEX1.Columns("Cod_Color").Width = 1000
GridEX1.Columns("Des_Color").Width = 2200
GridEX1.Columns("Cod_Maquina_Tinto").Width = 1000
GridEX1.Columns("des_maquina_tinto").Width = 2200
GridEX1.Columns("PeriodoAno").Width = 700
GridEX1.Columns("PeriodoMes").Width = 700
GridEX1.Columns("Cod_Planta").Width = 700
GridEX1.Columns("Des_Planta").Width = 2200
GridEX1.Columns("Cod_Usuario").Width = 1000
GridEX1.Columns("Fec_Creacion").Width = 1000

End Sub

Private Sub DTAnoMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then FunctButt2.SetFocus
End Sub

Private Sub Form_Load()
'    Dim mfecha As String
'    mfecha = DevuelveCampo("SELECT DBO.TG_MUESTRA_SIGUIENTE_ANO_MES_COSTOS ()", cCONNECT)
'    Me.DTAnoMes = mfecha
'    FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
Me.DTAnoMes = Date
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Dim SFECHA As Date, lvSql As String
On Error GoTo hand

Select Case ActionName
Case "ADICIONAR"
  
  If lvCod_Area = "" Then FunctButt1.SetFocus
  If txtCod.Text = "" Then Exit Sub
  
  With Frm_ConsumoServicioPlantaAdiciona
    .lblPlanta.Caption = txtCod + "-" + txtDes
    .Txt_NroOT.Enabled = False
    .lvNew = False
    .Show 1
    If .lvNew Then Buscar
  End With
  
Case "MODIFICAR"
  
  If GridEX1.RowCount = 0 Then Exit Sub
  With Frm_ConsumoServicioPlantaAdiciona
    .Txt_NroOT.Text = GridEX1.Value(GridEX1.Columns("Id_Ot").Index)
    .Txt_NroOT.Enabled = False
    .lblPlanta.Caption = GridEX1.Value(GridEX1.Columns("Cod_Planta").Index) + "-" + GridEX1.Value(GridEX1.Columns("Des_Planta").Index)
    .txt_codmaquina = GridEX1.Value(GridEX1.Columns("Cod_Maquina_Tinto").Index)
    .txt_desmaquina = GridEX1.Value(GridEX1.Columns("Des_Maquina_Tinto").Index)
    .txtCod_Color = GridEX1.Value(GridEX1.Columns("Cod_Color").Index)
    .txtDes_Color = GridEX1.Value(GridEX1.Columns("Des_Color").Index)
    .DTAnoMes = GridEX1.Value(GridEX1.Columns("PeriodoMes").Index) + "/" + GridEX1.Value(GridEX1.Columns("PeriodoAno").Index)
   
    .lvNew = True
    .Show 1
    If .lvNew Then Buscar
  End With
Case "ELIMINAR"
  If GridEX1.RowCount = 0 Then Exit Sub
  If MsgBox("¿ESTA SEGURO DE ELIMINAR ESTE REGISTRO?", vbYesNo, "ELIMINACION") = vbYes Then
    lvSql = "Exec Sp_Graba_CabOtTinto '" & "D" & "','" & GridEX1.Value(GridEX1.Columns("Id_Ot").Index) & "'"
    ExecuteCommandSQL cCONNECT, lvSql
    Buscar
  End If
'Case "DETPROCTINTO"
'    If GridEX1.RowCount = 0 Then Exit Sub
'    With frmDetalleProcesosTinto
'    .CodAreaCostos = txtCod
'    .Ano = Year(Me.DTAnoMes)
'    .MES = Format(Month(Me.DTAnoMes), "00")
'    .CodConcepto = GridEX1.Value(GridEX1.Columns("Codigo").Index)
'    '.Caption = "Detalle por Proceso Ano:" & Year(Me.DTAnoMes) & "-Mes: " & Month(Me.DTAnoMes)
'    .Show 1
'    End With
'
'Case "FIJOSTINTO"
'Dim scampo1 As Double, scampo2 As Double, scampo3 As Double, scampo4 As Double, scampo5 As Double, scampo6 As Double, scampo7 As Integer
'  With FrmCostosFijoTinto
'
'        strSQL = "SELECT count(*) FROM Costos_Fijos_Tintoreria_Telas_Ano_Mes where ano ='" & Year(DTAnoMes) & "' and mes ='" & StrZero(Month(DTAnoMes), 2) & "'"
'        scampo7 = Trim(DevuelveCampo(strSQL, cCONNECT))
'
'        If scampo7 > 0 Then
'
'                strSQL = "SELECT costo_kg_vapor_x_kgtela FROM Costos_Fijos_Tintoreria_Telas_Ano_Mes where ano ='" & Year(DTAnoMes) & "' and mes ='" & StrZero(Month(DTAnoMes), 2) & "'"
'                .txt1 = Trim(DevuelveCampo(strSQL, cCONNECT))
'
'                strSQL = "SELECT costo_lth2o FROM Costos_Fijos_Tintoreria_Telas_Ano_Mes where ano ='" & Year(DTAnoMes) & "' and mes ='" & StrZero(Month(DTAnoMes), 2) & "'"
'                .txt2 = Trim(DevuelveCampo(strSQL, cCONNECT))
'
'                strSQL = "SELECT costo_energia_x_kgtela FROM Costos_Fijos_Tintoreria_Telas_Ano_Mes where ano ='" & Year(DTAnoMes) & "' and mes ='" & StrZero(Month(DTAnoMes), 2) & "'"
'                .txt3 = Trim(DevuelveCampo(strSQL, cCONNECT))
'
'                strSQL = "SELECT costo_personal_x_kgtela FROM Costos_Fijos_Tintoreria_Telas_Ano_Mes where ano ='" & Year(DTAnoMes) & "' and mes ='" & StrZero(Month(DTAnoMes), 2) & "'"
'                .txt4 = Trim(DevuelveCampo(strSQL, cCONNECT))
'
'                strSQL = "SELECT Depreciacion_x_Kg FROM Costos_Fijos_Tintoreria_Telas_Ano_Mes where ano ='" & Year(DTAnoMes) & "' and mes= '" & StrZero(Month(DTAnoMes), 2) & "'"
'                .txt5 = Trim(DevuelveCampo(strSQL, cCONNECT))
'
'                strSQL = "SELECT Otros_Indirectos_x_Kg FROM Costos_Fijos_Tintoreria_Telas_Ano_Mes where ano ='" & Year(DTAnoMes) & "' and mes= '" & StrZero(Month(DTAnoMes), 2) & "'"
'                .txt6 = Trim(DevuelveCampo(strSQL, cCONNECT))
'
'
'    End If
'    .Caption = "Año/Mes " & Year(DTAnoMes) & " / " & StrZero(Month(DTAnoMes), 2)
'    .lvAno = Year(DTAnoMes)
'    .lvMes = StrZero(Month(DTAnoMes), 2)
'    .Show 1
'  End With
'
'Case "PROIND"
'    ejecutarIndirectos
'
'Case "EVOLUCION"
'    Call IMPRIMIR_EVOLUCION
'
'Case "CONVATIN"
'    With FrmConsultas_Varias_tintoreria
'        .DTAnoMes = Me.DTAnoMes
'        .Show 1
'    End With
    
Case "SALIR"
 Unload Me
End Select

Exit Sub
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub


Sub ejecutarIndirectos()
On Error GoTo err
 Dim SQL As String

 
 SQL = "EXEC costos_prorrateo_costos_indirectos_textiles '" & Year(DTAnoMes) & "','" & Right("0" & Month(DTAnoMes), 2) & "'"
 ExecuteCommandSQL cCONNECT, SQL
 
 
  MsgBox "Proceso Terminado Satisfactoriamente", vbInformation + vbOKOnly

Exit Sub
err:
    ErrorHandler err, "Reporte"
End Sub


Sub Buscar()

Dim SFECHA As Date
On Error GoTo hand

  If txtCod = "" Then
    MsgBox "INGRESE UNA PLANTA", vbInformation, "AVISO"
    txtCod = ""
    txtDes = ""
    txtCod.SetFocus
    Exit Sub
  End If
  
  If gfVerificar_ExisteRegistroTabla("TG_PLANTA", "Cod_Planta='" & txtCod & "'", cCONNECT) = eNoExiste Then
    MsgBox "LA PLANTA NO EXISTE", vbInformation, "AVISO"
    txtCod = ""
    txtDes = ""
    txtCod.SetFocus
    Exit Sub
  End If


  strSQL = "Exec Sp_MuestraOtPartida '" & Trim(txtCod.Text) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  configura_grid
  lvCod_Area = txtCod
  lvAno = Year(DTAnoMes)
  lvMes = Format(Month(DTAnoMes), "00")
  
Exit Sub
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Buscar
End Sub

Private Sub txtCod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
      If Trim(txtCod.Text) <> "" Then
          BUSCAMAQUINA (1)
      Else
          BUSCAMAQUINA (2)
      End If
  End If
End Sub
Private Sub BUSCAMAQUINA(sOpcion As Integer)
On Error GoTo hand
        
    Set frmBusqGeneral.oParent = Me
    strSQL = "Exec Sp_MuestraMaquinaTinto '" & sOpcion & "','" & Trim(txtCod.Text) & "','" & Trim(txtDes.Text) & "'"

    
    frmBusqGeneral.SQuery = strSQL
    frmBusqGeneral.CARGAR_DATOS
    frmBusqGeneral.Show 1
    txtCod.Text = Trim(Codigo)
    txtDes.Text = Trim(Descripcion)
    
    Descripcion = ""
    Codigo = ""
    
Exit Sub
hand:
    ErrorHandler err, "CmdStatus_Click"
End Sub
Public Sub BUSCAPLANTA(tipo As Integer)
    Select Case tipo
        Case 1:
                    strSQL = "Select Cod_Planta as Codigo,Des_Planta as Descripcion From TG_PLANTA where Flg_Estado='A' AND Cod_Planta ='" & Trim(txtCod.Text) & "'"
                    txtDes.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    oTipo.SQuery = "Select Cod_Planta as Codigo,Des_Planta as Descripcion From TG_PLANTA where Flg_Estado='A' AND Des_Planta Like '%" & Trim(txtDes.Text) & "%'"
                    oTipo.CARGAR_DATOS
                    oTipo.DGridLista.Columns("Codigo").Width = 700
                    oTipo.DGridLista.Columns("Descripcion").Width = 4170
                    oTipo.Show 1
                    If Codigo <> "" Then
                         Set GridEX1.Recordset = Nothing
                         txtCod.Text = Trim(Codigo)
                         txtDes.Text = Trim(Descripcion)
                         Codigo = "": Descripcion = ""
                         
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    
End Sub

Private Sub txtDes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then BUSCAMAQUINA (2)
End Sub

Sub IMPRIMIR_EVOLUCION()
'On Error GoTo ErrorImpresion
'    Dim oo As Object
'    Dim strSQL As String
'    Dim Adors1 As New ADODB.Recordset
'    Dim rutaLogo As String
'    rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
'
'    strSQL = " EXEC co_registro_costos_x_area_Mensual 'C','" & Trim(txtCod.Text) & "','" & Year(DTAnoMes) & "'"
'    Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)
'
'    If Adors1.RecordCount > 0 Then
'        Set oo = CreateObject("Excel.Application")
'            oo.Workbooks.Open vRuta & "\RptEvolucion_Costos_Indirectos_Manufactura.XLT"
'            oo.Visible = True
'            oo.DisplayAlerts = False
'            oo.Run "Reporte", Adors1, rutaLogo, Trim(txtCod.Text), Trim(txtDes.Text), Year(DTAnoMes)
'        Set oo = Nothing
'    Else
'        MsgBox "No hay datos para mostrar"
'    End If
'Exit Sub
'ErrorImpresion:
'       Screen.MousePointer = vbNormal
'        Set oo = Nothing
'        MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

