VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRegistroCostosxArea 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Registro de Costos por Area"
   ClientHeight    =   6900
   ClientLeft      =   1830
   ClientTop       =   1185
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6900
   ScaleWidth      =   11880
   Begin VB.Frame Frame2 
      Height          =   5175
      Left            =   0
      TabIndex        =   6
      Top             =   960
      Width           =   11775
      Begin GridEX20.GridEX GridEX1 
         Height          =   4800
         Left            =   70
         TabIndex        =   5
         Top             =   240
         Width           =   11610
         _ExtentX        =   20479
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
         ImagePicture1   =   "FrmRegistroCostosxArea.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "FrmRegistroCostosxArea.frx":0352
         Column(2)       =   "FrmRegistroCostosxArea.frx":041A
         FormatStylesCount=   8
         FormatStyle(1)  =   "FrmRegistroCostosxArea.frx":04BE
         FormatStyle(2)  =   "FrmRegistroCostosxArea.frx":05F6
         FormatStyle(3)  =   "FrmRegistroCostosxArea.frx":06A6
         FormatStyle(4)  =   "FrmRegistroCostosxArea.frx":075A
         FormatStyle(5)  =   "FrmRegistroCostosxArea.frx":0832
         FormatStyle(6)  =   "FrmRegistroCostosxArea.frx":08EA
         FormatStyle(7)  =   "FrmRegistroCostosxArea.frx":09CA
         FormatStyle(8)  =   "FrmRegistroCostosxArea.frx":0E82
         ImageCount      =   1
         ImagePicture(1) =   "FrmRegistroCostosxArea.frx":12CE
         PrinterProperties=   "FrmRegistroCostosxArea.frx":1620
      End
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   11775
      Begin VB.TextBox txtCod 
         Height          =   320
         Left            =   720
         MaxLength       =   3
         TabIndex        =   0
         Top             =   297
         Width           =   615
      End
      Begin VB.TextBox txtDes 
         Height          =   320
         Left            =   1440
         MaxLength       =   55
         TabIndex        =   1
         Top             =   297
         Width           =   2295
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   9000
         TabIndex        =   4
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
         Left            =   4920
         TabIndex        =   2
         Top             =   285
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   59179011
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   4080
         TabIndex        =   9
         Top             =   360
         Width           =   750
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Area :"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   360
         Width           =   420
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   540
      Left            =   0
      TabIndex        =   7
      Top             =   6240
      Width           =   11820
      _ExtentX        =   20849
      _ExtentY        =   953
      Custom          =   $"FrmRegistroCostosxArea.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   510
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6240
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmRegistroCostosxArea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSql As String, lvCod_Area As String, lvAno As String, lvMes As String

Private Sub configura_grid()
GridEX1.Columns("codigo").Width = 705
GridEX1.Columns("Descripcion").Width = 3885
GridEX1.Columns("Importe_Soles").Width = 1215
GridEX1.Columns("Importe_Dolares").Width = 1215
End Sub

Private Sub DTAnoMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then FunctButt2.SetFocus
End Sub





Private Sub Form_Load()
    Dim mfecha As String
    mfecha = DevuelveCampo("SELECT DBO.TG_MUESTRA_SIGUIENTE_ANO_MES_COSTOS ()", cCONNECT)
    Me.DTAnoMes = mfecha
    FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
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

  SFECHA = "01 " & Format(DTAnoMes, "MMM yyyy")
  SFECHA = DateAdd("m", 1, SFECHA)
  SFECHA = DateAdd("d", -1, SFECHA)

  With frmActualizaCostosxArea
    .Caption = "Area " & txtDes
    .lvCodAreaCostos = lvCod_Area
    .lvAno = lvAno
    .lvMes = lvMes
    .lvNew = True
    .Show 1
    If .lvNew Then Buscar
  End With
  
Case "MODIFICAR"
  
  If GridEX1.RowCount = 0 Then Exit Sub
  With frmActualizaCostosxArea
    .txtCod = GridEX1.Value(GridEX1.Columns("Codigo").Index)
    .txtDes = GridEX1.Value(GridEX1.Columns("descripcion").Index)
    .txtSoles = GridEX1.Value(GridEX1.Columns("Importe_Soles").Index)
    .txtDolares = GridEX1.Value(GridEX1.Columns("Importe_Dolares").Index)
    .txtCod.Enabled = False
    .txtDes.Enabled = False
    .Caption = "Area " & txtDes
    .lvCodAreaCostos = lvCod_Area
    .lvAno = lvAno
    .lvMes = lvMes
    .lvNew = False
    .Show 1
    If .lvNew Then Buscar
  End With
Case "ELIMINAR"
  If GridEX1.RowCount = 0 Then Exit Sub
  If MsgBox("ESTA SEGURO DE ELIMINAR ESTE CONCEPTO", vbYesNo, "ELIMINACION") = vbYes Then
    lvSql = "co_registro_costos_x_area '" & "D" & "','" & lvCod_Area & "','" & lvAno & "','" & lvMes & "','" & GridEX1.Value(GridEX1.Columns("Codigo").Index) & "'"
    ExecuteCommandSQL cCONNECT, lvSql
    Buscar
  End If
Case "DETPROCTINTO"
    If GridEX1.RowCount = 0 Then Exit Sub
    With frmDetalleProcesosTinto
    .CodAreaCostos = txtCod
    .Ano = Year(Me.DTAnoMes)
    .MES = Format(Month(Me.DTAnoMes), "00")
    .CodConcepto = GridEX1.Value(GridEX1.Columns("Codigo").Index)
    '.Caption = "Detalle por Proceso Ano:" & Year(Me.DTAnoMes) & "-Mes: " & Month(Me.DTAnoMes)
    .Show 1
    End With

Case "FIJOSTINTO"
Dim scampo1 As Double, scampo2 As Double, scampo3 As Double, scampo4 As Double, scampo5 As Double, scampo6 As Double, scampo7 As Integer
  With FrmCostosFijoTinto
  
        strSql = "SELECT count(*) FROM Costos_Fijos_Tintoreria_Telas_Ano_Mes where ano ='" & Year(DTAnoMes) & "' and mes ='" & StrZero(Month(DTAnoMes), 2) & "'"
        scampo7 = Trim(DevuelveCampo(strSql, cCONNECT))
        
        If scampo7 > 0 Then
  
                strSql = "SELECT costo_kg_vapor_x_kgtela FROM Costos_Fijos_Tintoreria_Telas_Ano_Mes where ano ='" & Year(DTAnoMes) & "' and mes ='" & StrZero(Month(DTAnoMes), 2) & "'"
                .txt1 = Trim(DevuelveCampo(strSql, cCONNECT))
                
                strSql = "SELECT costo_lth2o FROM Costos_Fijos_Tintoreria_Telas_Ano_Mes where ano ='" & Year(DTAnoMes) & "' and mes ='" & StrZero(Month(DTAnoMes), 2) & "'"
                .txt2 = Trim(DevuelveCampo(strSql, cCONNECT))
                
                strSql = "SELECT costo_energia_x_kgtela FROM Costos_Fijos_Tintoreria_Telas_Ano_Mes where ano ='" & Year(DTAnoMes) & "' and mes ='" & StrZero(Month(DTAnoMes), 2) & "'"
                .txt3 = Trim(DevuelveCampo(strSql, cCONNECT))
                
                strSql = "SELECT costo_personal_x_kgtela FROM Costos_Fijos_Tintoreria_Telas_Ano_Mes where ano ='" & Year(DTAnoMes) & "' and mes ='" & StrZero(Month(DTAnoMes), 2) & "'"
                .txt4 = Trim(DevuelveCampo(strSql, cCONNECT))
                
                strSql = "SELECT Depreciacion_x_Kg FROM Costos_Fijos_Tintoreria_Telas_Ano_Mes where ano ='" & Year(DTAnoMes) & "' and mes= '" & StrZero(Month(DTAnoMes), 2) & "'"
                .txt5 = Trim(DevuelveCampo(strSql, cCONNECT))
                
                strSql = "SELECT Otros_Indirectos_x_Kg FROM Costos_Fijos_Tintoreria_Telas_Ano_Mes where ano ='" & Year(DTAnoMes) & "' and mes= '" & StrZero(Month(DTAnoMes), 2) & "'"
                .txt6 = Trim(DevuelveCampo(strSql, cCONNECT))

    
    End If
    .Caption = "Año/Mes " & Year(DTAnoMes) & " / " & StrZero(Month(DTAnoMes), 2)
    .lvAno = Year(DTAnoMes)
    .lvMes = StrZero(Month(DTAnoMes), 2)
    .Show 1
  End With
  
Case "PROIND"
    ejecutarIndirectos

Case "EVOLUCION"
    Call IMPRIMIR_EVOLUCION
    
Case "CONVATIN"
    With FrmConsultas_Varias_tintoreria
        .DTAnoMes = Me.DTAnoMes
        .Show 1
    End With
    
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
    MsgBox "INGRESE UN AREA", vbInformation, "AVISO"
    txtCod = ""
    txtDes = ""
    txtCod.SetFocus
    Exit Sub
  End If
  
  If gfVerificar_ExisteRegistroTabla("Costos_Areas", "cod_area_costos='" & txtCod & "'", cCONNECT) = eNoExiste Then
    MsgBox "ESTA AREA NO EXISTE", vbInformation, "AVISO"
    txtCod = ""
    txtDes = ""
    txtCod.SetFocus
    Exit Sub
  End If

  SFECHA = "01 " & Format(DTAnoMes, "MMM yyyy")
  SFECHA = DateAdd("m", 1, SFECHA)
  SFECHA = DateAdd("d", -1, SFECHA)

  strSql = "co_registro_costos_x_area '" & "C" & "','" & Trim(txtCod.Text) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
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
          BUSCAAREA (1)
      Else
          BUSCAAREA (2)
      End If
  End If
End Sub

Public Sub BUSCAAREA(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    strSql = "SELECT Descripcion FROM Costos_Areas where cod_area_costos ='" & Trim(txtCod.Text) & "'"
                    txtDes.Text = Trim(DevuelveCampo(strSql, cCONNECT))
                    
        Case 2:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    oTipo.sQuery = "co_Consulta_Costos_Areas"
                    oTipo.Cargar_Datos
                    oTipo.DGridLista.Columns("cod_area_costos").Width = 700
                    oTipo.DGridLista.Columns("Descripcion").Width = 4170
                    oTipo.Show 1
                    If Codigo <> "" Then
                         Set GridEX1.Recordset = Nothing
                         txtCod.Text = Trim(Codigo)
                         txtDes.Text = Trim(Descripcion)
                         Codigo = "": Descripcion = ""
                         DTAnoMes.SetFocus
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    
End Sub

Private Sub txtDes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then BUSCAAREA (2)
End Sub


Sub IMPRIMIR_EVOLUCION()
On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim strSql As String
    Dim Adors1 As New ADODB.Recordset
    Dim rutaLogo As String
    rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
    
    strSql = " EXEC co_registro_costos_x_area_Mensual 'C','" & Trim(txtCod.Text) & "','" & Year(DTAnoMes) & "'"
    Set Adors1 = CargarRecordSetDesconectado(strSql, cCONNECT)
    
    If Adors1.RecordCount > 0 Then
        Set oo = CreateObject("Excel.Application")
            oo.Workbooks.Open vRuta & "\RptEvolucion_Costos_Indirectos_Manufactura.XLT"
            oo.Visible = True
            oo.displayalerts = False
            oo.Run "Reporte", Adors1, rutaLogo, Trim(txtCod.Text), Trim(txtDes.Text), Year(DTAnoMes)
        Set oo = Nothing
    Else
        MsgBox "No hay datos para mostrar"
    End If
Exit Sub
ErrorImpresion:
       Screen.MousePointer = vbNormal
        Set oo = Nothing
        MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub
