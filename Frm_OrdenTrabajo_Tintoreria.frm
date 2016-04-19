VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_OrdenTrabajo_Tintoreria 
   Caption         =   "Orden de Trabajo Tintorería"
   ClientHeight    =   6840
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   14010
   LinkTopic       =   "Form1"
   ScaleHeight     =   6840
   ScaleWidth      =   14010
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   120
      TabIndex        =   4
      Top             =   0
      Width           =   13815
      Begin VB.TextBox txtCod 
         Height          =   320
         Left            =   960
         MaxLength       =   6
         TabIndex        =   0
         Top             =   297
         Width           =   1095
      End
      Begin VB.TextBox txtDes 
         Height          =   320
         Left            =   2040
         MaxLength       =   55
         TabIndex        =   1
         Top             =   297
         Width           =   2295
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   9000
         TabIndex        =   5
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Maquina :"
         Height          =   195
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Width           =   705
      End
   End
   Begin VB.Frame Frame2 
      Height          =   5175
      Left            =   0
      TabIndex        =   2
      Top             =   960
      Width           =   13935
      Begin GridEX20.GridEX GridEX1 
         Height          =   4800
         Left            =   75
         TabIndex        =   3
         Top             =   240
         Width           =   13650
         _ExtentX        =   24077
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
         ImagePicture1   =   "Frm_OrdenTrabajo_Tintoreria.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "Frm_OrdenTrabajo_Tintoreria.frx":0352
         Column(2)       =   "Frm_OrdenTrabajo_Tintoreria.frx":041A
         FormatStylesCount=   8
         FormatStyle(1)  =   "Frm_OrdenTrabajo_Tintoreria.frx":04BE
         FormatStyle(2)  =   "Frm_OrdenTrabajo_Tintoreria.frx":05F6
         FormatStyle(3)  =   "Frm_OrdenTrabajo_Tintoreria.frx":06A6
         FormatStyle(4)  =   "Frm_OrdenTrabajo_Tintoreria.frx":075A
         FormatStyle(5)  =   "Frm_OrdenTrabajo_Tintoreria.frx":0832
         FormatStyle(6)  =   "Frm_OrdenTrabajo_Tintoreria.frx":08EA
         FormatStyle(7)  =   "Frm_OrdenTrabajo_Tintoreria.frx":09CA
         FormatStyle(8)  =   "Frm_OrdenTrabajo_Tintoreria.frx":0E82
         ImageCount      =   1
         ImagePicture(1) =   "Frm_OrdenTrabajo_Tintoreria.frx":12CE
         PrinterProperties=   "Frm_OrdenTrabajo_Tintoreria.frx":1620
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   540
      Left            =   2400
      TabIndex        =   7
      Top             =   6240
      Width           =   7890
      _ExtentX        =   13917
      _ExtentY        =   953
      Custom          =   $"Frm_OrdenTrabajo_Tintoreria.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   510
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   360
      Top             =   6480
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_OrdenTrabajo_Tintoreria"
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

GridEX1.Columns("Id_Ot").Width = 1200
GridEX1.Columns("Cod_Color").Width = 1000
GridEX1.Columns("Des_Color").Width = 3200
GridEX1.Columns("Cod_Maquina_Tinto").Width = 1500
GridEX1.Columns("des_maquina_tinto").Width = 3200
GridEX1.Columns("Cod_Usuario").Width = 1000
GridEX1.Columns("Fec_Creacion").Width = 2000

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
  
  With Frm_OrdenTrabajo_Tintoreria_Cab
    .txt_codmaquina.Text = txtCod.Text
    .txt_desmaquina.Text = txtDes.Text
    .txt_codmaquina.Enabled = False
    .txt_desmaquina.Enabled = False
    .lvNew = False
    .Show 1
    If .lvNew Then Buscar
  End With
  
Case "MODIFICAR"
  
  If GridEX1.RowCount = 0 Then Exit Sub
  With Frm_OrdenTrabajo_Tintoreria_Cab
    .Txt_NroOT.Text = GridEX1.Value(GridEX1.Columns("Id_Ot").Index)
    .Txt_NroOT.Enabled = False
    .txt_codmaquina = GridEX1.Value(GridEX1.Columns("Cod_Maquina_Tinto").Index)
    .txt_desmaquina = GridEX1.Value(GridEX1.Columns("Des_Maquina_Tinto").Index)
    .txtCod_Color = GridEX1.Value(GridEX1.Columns("Cod_Color").Index)
    .txtDes_Color = GridEX1.Value(GridEX1.Columns("Des_Color").Index)
       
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
Case "DETALLE"
    If GridEX1.RowCount = 0 Then Exit Sub
    If Me.txtCod.Text = "" Then MsgBox "Ingrese una maquina", vbCritical, ""
    With Frm_OrdenTrabajoDetalle
    .lbl_maquina = Trim(txtCod) + "-" + Trim(txtDes)
    .lbl_NroOT = GridEX1.Value(GridEX1.Columns("Id_Ot").Index)
    .lbl_cod_color = GridEX1.Value(GridEX1.Columns("Cod_Color").Index)
    .lbl_des_color = GridEX1.Value(GridEX1.Columns("Des_Color").Index)
    .lblCapacidad = DevuelveCampo("select Carga_Nominal from Vis_CargaNominalMaquina where Cod_Maquina_Tinto='" & Trim(txtCod) & "'", cCONNECT)
    .VerDatosGrillaTemporal
    .configura_grid_Temporal
    .CargarPartida
    
    .SumaKilosEditados
    
    .Show 1
    End With
Case "IMPRIMIR"
    Call IMPRIMIR
    
Case "SALIR"
 Unload Me
End Select

Exit Sub
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub

Sub Buscar()

Dim SFECHA As Date
On Error GoTo hand

  If txtCod = "" Then
    MsgBox "INGRESE UNA MAQUINA", vbInformation, "AVISO"
    txtCod = ""
    txtDes = ""
    txtCod.SetFocus
    Exit Sub
  End If
  
  strSQL = "Exec Sp_MuestraOtPartida '" & Trim(txtCod.Text) & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  configura_grid
  lvCod_Area = txtCod

  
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
    Call Buscar
    Descripcion = ""
    Codigo = ""
    
Exit Sub
hand:
    ErrorHandler err, "CmdStatus_Click"
End Sub

Private Sub txtDes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then BUSCAMAQUINA (2)
End Sub

Sub IMPRIMIR()
On Error GoTo ErrorImpresion
    Dim oo As Object
    Dim strSQL As String
    Dim Adors1 As New ADODB.Recordset
    Dim rutaLogo As String
    Dim impOt As String, impNroMaquina As String, impMaquina As String
    Dim impcodcolor As String, impNomcolor As String, impUsuario As String, impFechaCreacion As String
    
    impOt = GridEX1.Value(GridEX1.Columns("Id_Ot").Index)
    impNroMaquina = GridEX1.Value(GridEX1.Columns("Cod_Maquina_Tinto").Index)
    impMaquina = GridEX1.Value(GridEX1.Columns("Des_maquina_tinto").Index)
    impcodcolor = GridEX1.Value(GridEX1.Columns("Cod_Color").Index)
    impNomcolor = GridEX1.Value(GridEX1.Columns("Des_Color").Index)
    impUsuario = GridEX1.Value(GridEX1.Columns("Cod_Usuario").Index)
    impFechaCreacion = GridEX1.Value(GridEX1.Columns("Fec_Creacion").Index)
      
    
    
    strSQL = " EXEC Sp_ImprimeDetalleOT '" & GridEX1.Value(GridEX1.Columns("Id_Ot").Index) & "'"
    Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

    If Adors1.RecordCount > 0 Then
        Set oo = CreateObject("Excel.Application")
            oo.Workbooks.Open vRuta & "\ImVistaPreviaOTTintoreria.XLT"
            oo.Visible = True
            oo.DisplayAlerts = False
            oo.Run "Reporte", Adors1, Trim(impOt), Trim(impNroMaquina), Trim(impMaquina), Trim(impcodcolor), Trim(impNomcolor), Trim(impUsuario), impFechaCreacion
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


