VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMantSaldosIniFinCostosGastos 
   Caption         =   "Mantenimiento Saldos Iniciales/Finales Costos y Gastos"
   ClientHeight    =   6045
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11415
   LinkTopic       =   "Form1"
   ScaleHeight     =   6045
   ScaleWidth      =   11415
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraMPAdicional 
      Height          =   2595
      Left            =   2880
      TabIndex        =   6
      Top             =   1800
      Visible         =   0   'False
      Width           =   5805
      Begin VB.TextBox TxtOpen_Dolares 
         Height          =   285
         Left            =   4320
         TabIndex        =   14
         Text            =   "0"
         Top             =   1440
         Width           =   1335
      End
      Begin VB.TextBox TxtOpen_Soles 
         Height          =   285
         Left            =   1560
         TabIndex        =   10
         Text            =   "0"
         Top             =   1440
         Width           =   1335
      End
      Begin VB.TextBox TxtPeinado_Dolares 
         Height          =   285
         Left            =   4320
         TabIndex        =   13
         Text            =   "0"
         Top             =   1080
         Width           =   1335
      End
      Begin VB.TextBox TxtPeinado_Soles 
         Height          =   285
         Left            =   1560
         TabIndex        =   9
         Text            =   "0"
         Top             =   1080
         Width           =   1335
      End
      Begin VB.TextBox TxtCardado_Dolares 
         Height          =   285
         Left            =   4320
         TabIndex        =   12
         Text            =   "0"
         Top             =   720
         Width           =   1335
      End
      Begin VB.TextBox TxtCardado_Soles 
         Height          =   285
         Left            =   1560
         TabIndex        =   8
         Text            =   "0"
         Top             =   720
         Width           =   1335
      End
      Begin FunctionsButtons.FunctButt fnbMPAdicional 
         Height          =   510
         Left            =   1680
         TabIndex        =   15
         Top             =   1920
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmMantSaldosIniFinCostosGastos.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.TextBox txtimp_soles 
         Height          =   285
         Left            =   1560
         TabIndex        =   7
         Text            =   "0"
         Top             =   300
         Width           =   1335
      End
      Begin VB.TextBox txtimp_dolares 
         Height          =   285
         Left            =   4320
         TabIndex        =   11
         Text            =   "0"
         Top             =   300
         Width           =   1335
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Open ($/.) :"
         Height          =   195
         Left            =   3240
         TabIndex        =   23
         Top             =   1440
         Width           =   825
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Open (S/.) :"
         Height          =   195
         Left            =   120
         TabIndex        =   22
         Top             =   1440
         Width           =   840
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Peinado ($/.) :"
         Height          =   195
         Left            =   3240
         TabIndex        =   21
         Top             =   1080
         Width           =   1020
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Peinado (S/.) :"
         Height          =   195
         Left            =   120
         TabIndex        =   20
         Top             =   1080
         Width           =   1035
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Cardado ($/.) :"
         Height          =   195
         Left            =   3240
         TabIndex        =   19
         Top             =   720
         Width           =   1035
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Cardado (S/.) :"
         Height          =   195
         Left            =   120
         TabIndex        =   18
         Top             =   720
         Width           =   1050
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Soles :"
         Height          =   195
         Left            =   90
         TabIndex        =   17
         Top             =   345
         Width           =   480
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Dolares :"
         Height          =   195
         Left            =   3225
         TabIndex        =   16
         Top             =   345
         Width           =   630
      End
   End
   Begin VB.Frame fraPri 
      Height          =   555
      Left            =   60
      TabIndex        =   0
      Top             =   30
      Width           =   11295
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "&Buscar"
         Height          =   345
         Left            =   10170
         TabIndex        =   3
         Top             =   150
         Width           =   1065
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   960
         TabIndex        =   1
         Top             =   180
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   60030979
         CurrentDate     =   39775
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
         Height          =   195
         Left            =   90
         TabIndex        =   2
         Top             =   240
         Width           =   750
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4785
      Left            =   60
      TabIndex        =   4
      Top             =   630
      Width           =   11310
      _ExtentX        =   19950
      _ExtentY        =   8440
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmMantSaldosIniFinCostosGastos.frx":0097
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmMantSaldosIniFinCostosGastos.frx":03E9
      Column(2)       =   "frmMantSaldosIniFinCostosGastos.frx":04B1
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmMantSaldosIniFinCostosGastos.frx":0555
      FormatStyle(2)  =   "frmMantSaldosIniFinCostosGastos.frx":068D
      FormatStyle(3)  =   "frmMantSaldosIniFinCostosGastos.frx":073D
      FormatStyle(4)  =   "frmMantSaldosIniFinCostosGastos.frx":07F1
      FormatStyle(5)  =   "frmMantSaldosIniFinCostosGastos.frx":08C9
      FormatStyle(6)  =   "frmMantSaldosIniFinCostosGastos.frx":0981
      FormatStyle(7)  =   "frmMantSaldosIniFinCostosGastos.frx":0A61
      FormatStyle(8)  =   "frmMantSaldosIniFinCostosGastos.frx":0F19
      ImageCount      =   1
      ImagePicture(1) =   "frmMantSaldosIniFinCostosGastos.frx":1365
      PrinterProperties=   "frmMantSaldosIniFinCostosGastos.frx":16B7
   End
   Begin FunctionsButtons.FunctButt fnbOperacion 
      Height          =   510
      Left            =   3210
      TabIndex        =   5
      Top             =   5520
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   900
      Custom          =   $"frmMantSaldosIniFinCostosGastos.frx":188F
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   4590
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmMantSaldosIniFinCostosGastos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdBuscar_Click()
On Error GoTo lblError
    Dim STRSQL As String
    VB.Screen.MousePointer = vbHourglass
    STRSQL = "EXEC CO_MUESTRA_GASTOS_MO_HILADERIA_PROCESO_SOLES '" & Year(dtpAnoMes.Value) & "','" & Format(Month(dtpAnoMes.Value), "00") & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(STRSQL, cCONNECT)
    VB.Screen.MousePointer = 0
Exit Sub
lblError:
    VB.Screen.MousePointer = 0
    MsgBox err.Description, vbCritical, "Mensaje del Sistema"
End Sub

Private Sub fnbMPAdicional_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Call Guardar
   fraMPAdicional.Visible = False
   txtimp_soles.Text = 0
   txtimp_dolares.Text = 0
    
Case "CANCELAR"
   fraMPAdicional.Visible = False
   txtimp_soles.Text = 0
   txtimp_dolares.Text = 0
End Select
End Sub

Sub Guardar()
On Error GoTo lblError
    Dim STRSQL As String
    VB.Screen.MousePointer = vbHourglass
    STRSQL = "EXEC costos_HILANDERIA_Actualiza_valores_Mat_Prima_Adicional '" & Year(dtpAnoMes.Value) & "','" & Format(Month(dtpAnoMes.Value), "00") & "',"
    STRSQL = STRSQL & "" & txtimp_soles.Text & "," & txtimp_dolares.Text & "," & TxtCardado_Soles.Text & "," & TxtPeinado_Soles.Text & "," & TxtOpen_Soles.Text & "," & TxtCardado_Dolares.Text & "," & TxtPeinado_Dolares.Text & "," & TxtOpen_Dolares.Text & ""
        

    
    If MsgBox("¿Seguro que desea guardar los datos?", vbYesNo + vbQuestion, "Mensaje del Sistema") = vbNo Then Exit Sub

    ExecuteCommandSQL cCONNECT, STRSQL
    VB.Screen.MousePointer = 0
    MsgBox "Cambios realizados con éxito", vbInformation
Exit Sub
lblError:
    VB.Screen.MousePointer = 0
    MsgBox err.Description, vbCritical, "Mensaje del Sistema"
End Sub


Private Sub fnbOperacion_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    frmMantSaldosIniFinCostosGastosADD.strAccion = "I"
    frmMantSaldosIniFinCostosGastosADD.Lblanio.Caption = Year(dtpAnoMes.Value)
    frmMantSaldosIniFinCostosGastosADD.LblMes.Caption = Format(Month(dtpAnoMes.Value), "00")
    frmMantSaldosIniFinCostosGastosADD.Show vbModal
    Call CmdBuscar_Click
Case "MODIFICAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    frmMantSaldosIniFinCostosGastosADD.strAccion = "U"
    Call BuscaCombo1(GridEX1.Value(GridEX1.Columns("Cod_Proceso_Hilado").Index) & " " & GridEX1.Value(GridEX1.Columns("Descripcion").Index), 0, frmMantSaldosIniFinCostosGastosADD.cboProceso)
    
    frmMantSaldosIniFinCostosGastosADD.cboProceso.Enabled = False
    frmMantSaldosIniFinCostosGastosADD.Lblanio.Caption = Year(dtpAnoMes.Value)
    frmMantSaldosIniFinCostosGastosADD.LblMes.Caption = Format(Month(dtpAnoMes.Value), "00")
    
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_MO_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_MO_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_MO_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_MO_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_MO_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_MO_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_MO_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_MO_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_MOI_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_MOI_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_MOI_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_MOI_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_MOI_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_MOI_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_MOI_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_MOI_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_Energia_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_Energia_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_Energia_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_Energia_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_Energia_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_Energia_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_Energia_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_Energia_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_Depr_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_Depr_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_Depr_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_Depr_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_Depr_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_Depr_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_Depr_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_Depr_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_OI_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_OI_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_OI_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_OI_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_OI_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_OI_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_OI_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_OI_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_GF_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_GF_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_GF_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_GF_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_GF_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_GF_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_GF_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_GF_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_Envases_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_Envases_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_Envases_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_Envases_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_Envases_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_Envases_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_Envases_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_Envases_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_Suministros_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_Suministros_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_Suministros_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_Suministros_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_Suministros_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_Suministros_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_Suministros_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_Suministros_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_Repuestos_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_Repuestos_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_Repuestos_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_Repuestos_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_Repuestos_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_Repuestos_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_Repuestos_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_Repuestos_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_MatAux_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_MatAux_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Soles_MatAux_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Soles_MatAux_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_MatAux_Inicial.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_MatAux_Inicial").Index)
    frmMantSaldosIniFinCostosGastosADD.txtImporte_Dolares_MatAux_Final.Text = GridEX1.Value(GridEX1.Columns("Importe_Dolares_MatAux_Final").Index)
    frmMantSaldosIniFinCostosGastosADD.Show vbModal
    Call CmdBuscar_Click
Case "ACTMPADI"
    Dim STRSQL As String
    VB.Screen.MousePointer = vbHourglass
    STRSQL = "EXEC costos_hilanderia_muestra_valores_Mat_Prima_Adicional '" & Year(dtpAnoMes.Value) & "','" & Format(Month(dtpAnoMes.Value), "00") & "'"
    Dim adoRs As adodb.Recordset
    Set adoRs = CargarRecordSetDesconectado(STRSQL, cCONNECT)
    If Not (adoRs.EOF Or adoRs.BOF) Then
        If adoRs.RecordCount > 0 Then
            txtimp_soles.Text = adoRs!Imp_Soles
            txtimp_dolares.Text = adoRs!Imp_Dolares
        End If
    End If
    VB.Screen.MousePointer = 0

'costos_hilanderia_muestra_valores_Mat_Prima_Adicional
   fraMPAdicional.Visible = True
   txtimp_soles.SetFocus
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub Form_Load()
Dim oFrm As New Frm_Toolbar
oFrm.CambiarContenedor Me
Set oFrm = Nothing

dtpAnoMes.Value = Date
End Sub

Private Sub TxtCardado_Dolares_Change()

End Sub

Private Sub TxtCardado_Dolares_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub TxtCardado_Soles_Change()

End Sub

Private Sub TxtCardado_Soles_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtimp_dolares_Change()

End Sub

Private Sub txtimp_dolares_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtimp_soles_Change()

End Sub

Private Sub txtimp_soles_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub TxtOpen_Dolares_Change()

End Sub

Private Sub TxtOpen_Dolares_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub TxtOpen_Soles_Change()

End Sub

Private Sub TxtOpen_Soles_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub TxtPeinado_Dolares_Change()

End Sub

Private Sub TxtPeinado_Dolares_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub TxtPeinado_Soles_Change()

End Sub

Private Sub TxtPeinado_Soles_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}"
    End If
End Sub
