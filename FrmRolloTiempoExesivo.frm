VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRolloTiempoExesivo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Rollos con Tiempos  Reales por Revisar"
   ClientHeight    =   6945
   ClientLeft      =   435
   ClientTop       =   1125
   ClientWidth     =   10635
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6945
   ScaleWidth      =   10635
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Ç 
      Height          =   735
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   10575
      Begin VB.Frame Frame1 
         BorderStyle     =   0  'None
         Height          =   612
         Left            =   2280
         TabIndex        =   10
         Top             =   120
         Width           =   6735
         Begin VB.TextBox txtOT 
            Height          =   285
            Left            =   4320
            TabIndex        =   13
            Top             =   210
            Width           =   735
         End
         Begin VB.TextBox txtPorcetaje 
            Height          =   285
            Left            =   2160
            TabIndex        =   12
            Text            =   "70"
            Top             =   210
            Width           =   735
         End
         Begin VB.Label Label4 
            Caption         =   "OT"
            Height          =   252
            Left            =   3960
            TabIndex        =   15
            Top             =   216
            Width           =   492
         End
         Begin VB.Label Label3 
            Caption         =   "Porcentaje"
            Height          =   252
            Left            =   1200
            TabIndex        =   11
            Top             =   240
            Width           =   852
         End
      End
      Begin VB.TextBox txtDes_Maquina 
         Height          =   285
         Left            =   6705
         TabIndex        =   3
         Top             =   308
         Width           =   2190
      End
      Begin VB.TextBox txtCod_Maquina 
         Height          =   285
         Left            =   5775
         TabIndex        =   2
         Top             =   308
         Width           =   900
      End
      Begin VB.TextBox txtMinutos 
         Alignment       =   1  'Right Justify
         Height          =   320
         Left            =   3960
         MaxLength       =   55
         TabIndex        =   1
         Text            =   "0"
         Top             =   290
         Width           =   855
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   9120
         TabIndex        =   14
         Top             =   135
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
         Left            =   960
         TabIndex        =   0
         Top             =   285
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   55902211
         CurrentDate     =   39108
      End
      Begin VB.Label Label12 
         Caption         =   "Máquina :"
         Height          =   210
         Left            =   5040
         TabIndex        =   9
         Top             =   345
         Width           =   735
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tiempo Max Minutos :"
         Height          =   195
         Left            =   2280
         TabIndex        =   8
         Top             =   353
         Width           =   1560
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   360
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5400
      Left            =   0
      TabIndex        =   4
      Top             =   840
      Width           =   10530
      _ExtentX        =   18574
      _ExtentY        =   9525
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmRolloTiempoExesivo.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmRolloTiempoExesivo.frx":0352
      Column(2)       =   "FrmRolloTiempoExesivo.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmRolloTiempoExesivo.frx":04BE
      FormatStyle(2)  =   "FrmRolloTiempoExesivo.frx":05F6
      FormatStyle(3)  =   "FrmRolloTiempoExesivo.frx":06A6
      FormatStyle(4)  =   "FrmRolloTiempoExesivo.frx":075A
      FormatStyle(5)  =   "FrmRolloTiempoExesivo.frx":0832
      FormatStyle(6)  =   "FrmRolloTiempoExesivo.frx":08EA
      FormatStyle(7)  =   "FrmRolloTiempoExesivo.frx":09CA
      FormatStyle(8)  =   "FrmRolloTiempoExesivo.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "FrmRolloTiempoExesivo.frx":12CE
      PrinterProperties=   "FrmRolloTiempoExesivo.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1560
      TabIndex        =   5
      Top             =   6360
      Width           =   7530
      _ExtentX        =   13282
      _ExtentY        =   900
      Custom          =   $"FrmRolloTiempoExesivo.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6240
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmRolloTiempoExesivo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public CODIGO As String
Public DESCRIPCION As String
Public tipoAdd As String

Dim strSQL As String, lvCod_Area As String, lvAno As String, lvMes As String
 
Private Sub CONFIGURA_GRID()

'fec_lectura
'MAQ
'Minutos_produccion
'Diferencia
'Porcentaje

GridEX1.Columns("fec_Produccion").Width = 1400
GridEX1.Columns("fec_Produccion").Caption = "Fecha Produccion"

GridEX1.Columns("fec_lectura").Width = 1400
GridEX1.Columns("fec_lectura").Caption = "Fecha Lectura"



GridEX1.Columns("MAQ").Width = 690
GridEX1.Columns("MAQ").Caption = "MAQ"


GridEX1.Columns("Minutos_Produccion").Width = 1400
GridEX1.Columns("Minutos_Produccion").Caption = "Mints Prod"


GridEX1.Columns("Diferencia").Width = 1400
GridEX1.Columns("Diferencia").Caption = "Diferencia"

 
GridEX1.Columns("Porcentaje").Width = 1000
GridEX1.Columns("Porcentaje").Caption = "Var Porcen."

GridEX1.Columns("cod_ordtra").Width = 1000
GridEX1.Columns("cod_ordtra").Caption = "OT"

'GridEX1.Columns("Porcentaje").Format = "#00"

''Format(Month(DateAdd("m", -4, dtpAnoMes)), "00")), "0#")

'GridEX1.Columns("OC").Width = 990
'GridEX1.Columns("Maquina").Width = 660
'GridEX1.Columns("Maquina").Caption = "Maq"
'GridEX1.Columns("cod_tela").Width = 1005
'GridEX1.Columns("cod_tela").Caption = "Cod_Tela"
'GridEX1.Columns("Nombre").Width = 2730
'GridEX1.Columns("Nombre").Caption = "Nombre"
'GridEX1.Columns("codigo_rollo").Width = 885
'GridEX1.Columns("codigo_rollo").Caption = "Cod Rollo"
'GridEX1.Columns("kgs_producidos").Width = 780
'GridEX1.Columns("kgs_producidos").Caption = "Kgs Prod"
'GridEX1.Columns("Fec_Produccion").Width = 1095
'GridEX1.Columns("Fec_Produccion").Caption = "Fec Prod"
'GridEX1.Columns("Fec_Lectura").Format = "DD/MM/YYYY HH:MM:SS"
'GridEX1.Columns("Fec_Lectura").Width = 1620
'GridEX1.Columns("Fec_Lectura").Caption = "Fec Lectura"

GridEX1.Columns("Num_secuencia").Visible = False
GridEX1.Columns("Num_Rollo").Visible = False


    
    
End Sub
 
Private Sub DTAnoMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub
 
 

Private Sub Form_Load()
DTAnoMes.Value = Date
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub
 
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim sFecha As Date
Dim strSQL As String
On Error GoTo hand
 
Select Case ActionName
Case "MODIFICAR"
  Modifica
Case "GENERAR"
  If MsgBox("DESEA GENERAR LOS MINUTOS DE ESTE MES", vbYesNo, "AVISO") = vbYes Then
    sFecha = "01 " & Format(DTAnoMes, "MMM yyyy")
    sFecha = DateAdd("m", 1, sFecha)
    sFecha = DateAdd("d", -1, sFecha)
    strSQL = "tjo_encuentra_minutos_por_rollo_tejeduria '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    Screen.MousePointer = vbHourglass
    ExecuteCommandSQL cCONNECT, strSQL
    Screen.MousePointer = vbDefault
    MsgBox "MINUTOS GENERADOS SATISFACTORIAMENTE", vbInformation, "AVISO"
  End If
Case "MODFEC"
    If GridEX1.RowCount = 0 Then Exit Sub
    Load FrmModHoraProduccion
    FrmModHoraProduccion.scod_OrdTra = GridEX1.Value(GridEX1.Columns("cod_OrdTra").Index)
    FrmModHoraProduccion.sNum_Secuencia = CLng(GridEX1.Value(GridEX1.Columns("Num_Secuencia").Index))
    FrmModHoraProduccion.sNum_Rollo = GridEX1.Value(GridEX1.Columns("Num_Rollo").Index)
    FrmModHoraProduccion.Show 1
    If FrmModHoraProduccion.vOK = True Then
        Buscar
    End If
    Set FrmModHoraProduccion = Nothing
    
Case "IMPRIMIR"
 If GridEX1.RowCount = 0 Then Exit Sub
 
 ReporteX
 

Case "VEREFICIENCIA"
 Call ImprimirEficiencia
 
 Case "AJUSTETIEMPO"
 Call AjustarTiempo

Case "SALIR"
Unload Me
End Select
 
Exit Sub
hand:
    Screen.MousePointer = vbDefault
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub
 
 
 
 
Private Sub AjustarTiempo()
On Error GoTo errGrabar
strSQL = " EXEC tj_encuentra_rollos_con_tiempo_real_por_revisar_ano_mes_verificar '" & Year(DTAnoMes) & "','" & Month(DTAnoMes) & "','2'"
If MsgBox("DESEA AJUSTAR EL TIEMPO DE ESTE MES", vbYesNo, "AVISO") = vbYes Then
ExecuteCommandSQL cCONNECT, strSQL
Screen.MousePointer = vbDefault
MsgBox ("Se ajusto el tiempo exitosamente")
End If

Exit Sub
errGrabar:
    MsgBox err.Description, vbCritical, "Grabar"

End Sub
 
 
 
 
 Private Sub ImprimirEficiencia()

On Error GoTo ErrorImpresion

Dim Adors1 As New ADODB.Recordset
Dim oo As Object

Dim rutaLogo As String

 rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

       
 strSQL = " EXEC tj_encuentra_rollos_con_tiempo_real_por_revisar_ano_mes_verificar '" & Year(DTAnoMes) & "','" & Month(DTAnoMes) & "','1'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.workbooks.Open vRuta & "\Rpt_Eficiencia.XLT"
    oo.Visible = True
    oo.displayalerts = False
    oo.run "Reporte", Adors1, rutaLogo, Year(DTAnoMes), Month(DTAnoMes)
Set oo = Nothing
Exit Sub

ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte  " & err.Description, vbCritical, "Impresion"
End Sub

 
 
 
Sub ReporteX()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open vRuta & "\RptListadoRollosTiempoRealesxRevizar.xlt"
    oo.Visible = True
    oo.displayalerts = False
    oo.run "Reporte", strSQL, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte  " & err.Description, vbCritical, "Impresion"
End Sub
 
Sub Buscar()
 
Dim sFecha As Date
On Error GoTo hand
 
  sFecha = "01 " & Format(DTAnoMes, "MMM yyyy")
  sFecha = DateAdd("m", 1, sFecha)
  sFecha = DateAdd("d", -1, sFecha)
 
  'strSQL = "tjo_busca_rollos_tiempo_excesivo  '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'," & IIf(txtMinutos = "", 0, txtMinutos) & ",'" & Trim(txtCod_Maquina) & "'"
  strSQL = "tj_encuentra_rollos_con_tiempo_real_por_revisar_ano_mes '" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','" & txtPorcetaje.Text & "','" & Me.txtOT & "'"
  Screen.MousePointer = vbHourglass
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  CONFIGURA_GRID
  lvAno = Year(DTAnoMes)
  lvMes = Format(Month(DTAnoMes), "00")
  Screen.MousePointer = vbDefault
Exit Sub
hand:
    Screen.MousePointer = vbDefault
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub
 
Sub Modifica()
  If GridEX1.RowCount = 0 Then Exit Sub
  With frmActualizaMinutosRollos
    .lvCod_Ordtra = GridEX1.Value(GridEX1.Columns("cod_OrdTra").Index)
    .lvNum_Secuencia = GridEX1.Value(GridEX1.Columns("Num_Secuencia").Index)
    .lvNum_Rollo = GridEX1.Value(GridEX1.Columns("Num_Rollo").Index)
    .txtMinutos = GridEX1.Value(GridEX1.Columns("Minutos_Produccion").Index)
    .Show 1
    If .lvSW Then Buscar
  End With
End Sub
Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Buscar
End Sub

Private Sub GridEX1_DblClick()
Modifica
End Sub

Private Sub GridEX1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Modifica
End Sub



Private Sub txtCod_Maquina_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then BUSCAMAQUINA 1
End Sub

Private Sub txtDes_Maquina_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then BUSCAMAQUINA 2
End Sub

Private Sub txtMinutos_GotFocus()
  SendKeys "{home}+{end}"
End Sub

Private Sub txtMinutos_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  Call SoloNumeros(txtMinutos, KeyAscii, False, 0, 3)
End Sub

Private Sub BUSCAMAQUINA(Opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset
    strSQL = "SELECT Cod_Maquina_Tejeduria, Des_Maquina_Tejeduria FROM TX_MAQUINAS_TEJEDURIA WHERE "
    txtCod_Maquina = Trim(txtCod_Maquina)
    txtDes_Maquina = Trim(txtDes_Maquina)
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Maquina_Tejeduria like '%" & txtCod_Maquina & "%'"
    Case 2: strSQL = strSQL & "Des_Maquina_Tejeduria like '%" & txtDes_Maquina & "%'"
    End Select
    txtCod_Maquina = ""
    txtDes_Maquina = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        .DGridLista.Columns("Cod_Maquina_Tejeduria").Caption = "Codigo"
        .DGridLista.Columns("Cod_Maquina_Tejeduria").Width = 1000
        .DGridLista.Columns("Des_Maquina_Tejeduria").Caption = "Máquina"
        .DGridLista.Columns("Des_Maquina_Tejeduria").Width = 5000
        
        CODIGO = ".."
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If CODIGO <> "" And rstAux.RecordCount > 0 Then
            txtCod_Maquina = Trim(rstAux!Cod_Maquina_Tejeduria)
            txtDes_Maquina = Trim(rstAux!Des_Maquina_Tejeduria)
            FunctButt2.SetFocus
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Descuento (" & Opcion & ")"
End Sub


Private Sub txtOT_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Me.txtOT = Format(Me.txtOT, "00000")
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtPorcetaje_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub
