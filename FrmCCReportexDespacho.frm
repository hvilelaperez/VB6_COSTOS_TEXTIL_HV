VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmCCReportexDespacho 
   Caption         =   "Segundas x Rango Fecha Despacho"
   ClientHeight    =   2700
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6915
   LinkTopic       =   "Form1"
   ScaleHeight     =   2700
   ScaleWidth      =   6915
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraEstiloCliente 
      Height          =   615
      Left            =   2280
      TabIndex        =   31
      Top             =   0
      Visible         =   0   'False
      Width           =   4575
      Begin VB.TextBox TxtCodEst_Cli 
         Height          =   285
         Left            =   2400
         TabIndex        =   38
         Top             =   200
         Width           =   1275
      End
      Begin VB.TextBox TxtDes_TemCli 
         Height          =   285
         Left            =   840
         TabIndex        =   36
         Top             =   1680
         Width           =   3600
      End
      Begin VB.TextBox Txtcod_TemCli 
         Height          =   285
         Left            =   120
         TabIndex        =   35
         Top             =   1680
         Width           =   675
      End
      Begin VB.TextBox TxtNom_Cliente_Est 
         Height          =   285
         Left            =   840
         TabIndex        =   33
         Top             =   1080
         Width           =   3600
      End
      Begin VB.TextBox TxtCod_Cliente_Est 
         Height          =   285
         Left            =   120
         TabIndex        =   32
         Top             =   1080
         Width           =   675
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Estilo Cliente"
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
         Left            =   720
         TabIndex        =   39
         Top             =   240
         Width           =   1125
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Temporada"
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
         Left            =   120
         TabIndex        =   37
         Top             =   1440
         Width           =   960
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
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
         Left            =   120
         TabIndex        =   34
         Top             =   840
         Width           =   600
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
      Height          =   2055
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   2175
      Begin VB.OptionButton OptEstCli 
         Caption         =   "Estilo Cliente"
         Height          =   330
         Left            =   240
         TabIndex        =   30
         Top             =   1680
         Width           =   1815
      End
      Begin VB.OptionButton OptRelacion 
         Caption         =   "Relacion de Pedidos"
         Height          =   255
         Left            =   240
         TabIndex        =   21
         Top             =   1320
         Width           =   1815
      End
      Begin VB.OptionButton OptCliente 
         Caption         =   "Por Cliente"
         Height          =   255
         Left            =   240
         TabIndex        =   16
         Top             =   960
         Width           =   1815
      End
      Begin VB.OptionButton OptNP 
         Caption         =   "Por OP"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   630
         Width           =   855
      End
      Begin VB.OptionButton OptFechas 
         Caption         =   "Fecha de Despacho"
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   300
         Value           =   -1  'True
         Width           =   1815
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2280
      TabIndex        =   5
      Top             =   2160
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmCCReportexDespacho.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame FraRelacion 
      Caption         =   "Relacion Pedidos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1425
      Left            =   2280
      TabIndex        =   22
      Top             =   0
      Visible         =   0   'False
      Width           =   4545
      Begin VB.ListBox lstOps 
         Height          =   840
         ItemData        =   "FrmCCReportexDespacho.frx":0090
         Left            =   2280
         List            =   "FrmCCReportexDespacho.frx":0092
         TabIndex        =   24
         Top             =   240
         Width           =   1995
      End
      Begin VB.TextBox TxtNp 
         Height          =   285
         Left            =   480
         TabIndex        =   23
         Top             =   240
         Width           =   990
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "NP"
         Height          =   195
         Left            =   120
         TabIndex        =   27
         Top             =   285
         Width           =   225
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   ">>"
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
         Left            =   1800
         TabIndex        =   26
         Top             =   285
         Width           =   225
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "(Doble Click en Np para sacar de Lista)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   165
         Left            =   1680
         TabIndex        =   25
         Top             =   1155
         Width           =   2670
      End
   End
   Begin VB.Frame FraCliente 
      Height          =   1327
      Left            =   2280
      TabIndex        =   17
      Top             =   120
      Visible         =   0   'False
      Width           =   4575
      Begin MSComCtl2.DTPicker DTPFecMin 
         Height          =   255
         Left            =   2160
         TabIndex        =   28
         Top             =   840
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   450
         _Version        =   393216
         Format          =   58654721
         CurrentDate     =   38358
      End
      Begin VB.TextBox TxtCod_Cliente 
         Height          =   285
         Left            =   120
         TabIndex        =   19
         Top             =   480
         Width           =   675
      End
      Begin VB.TextBox TxtNom_Cliente 
         Height          =   285
         Left            =   840
         TabIndex        =   18
         Top             =   480
         Width           =   3600
      End
      Begin VB.Label Label5 
         Caption         =   "Fecha Minima Despacho "
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   930
         Width           =   1935
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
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
         Left            =   120
         TabIndex        =   20
         Top             =   240
         Width           =   600
      End
   End
   Begin VB.Frame FraNP 
      Height          =   975
      Left            =   2280
      TabIndex        =   9
      Top             =   360
      Visible         =   0   'False
      Width           =   4575
      Begin VB.TextBox TxtCod_OrdPro 
         Height          =   285
         Left            =   720
         TabIndex        =   12
         Top             =   615
         Width           =   705
      End
      Begin VB.TextBox TxtNom_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1440
         TabIndex        =   11
         Top             =   210
         Width           =   3000
      End
      Begin VB.TextBox TxtCod_Fabrica 
         Height          =   285
         Left            =   720
         TabIndex        =   10
         Top             =   210
         Width           =   705
      End
      Begin VB.Label lblDes_EstPro 
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1440
         TabIndex        =   15
         Top             =   615
         Width           =   3015
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "NP"
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   720
         Width           =   225
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   345
         Width           =   525
      End
   End
   Begin VB.Frame FraFechas 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   2280
      TabIndex        =   0
      Top             =   360
      Width           =   4575
      Begin MSComCtl2.DTPicker DTPFec_Ini 
         Height          =   255
         Left            =   1920
         TabIndex        =   1
         Top             =   240
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   450
         _Version        =   393216
         Format          =   58654721
         CurrentDate     =   38266
      End
      Begin MSComCtl2.DTPicker DTPFec_Fin 
         Height          =   255
         Left            =   1920
         TabIndex        =   2
         Top             =   600
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   450
         _Version        =   393216
         Format          =   58654721
         CurrentDate     =   38266
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Final"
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
         Left            =   600
         TabIndex        =   4
         Top             =   670
         Width           =   855
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fec. Inicial"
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
         Left            =   600
         TabIndex        =   3
         Top             =   330
         Width           =   960
      End
   End
End
Attribute VB_Name = "FrmCCReportexDespacho"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public codigo, Descripcion, tipoAdd As String
Dim rstAux As New ADODB.Recordset
Dim sOpcion As String
Dim sCod_Cliente As String
Dim sNPs As String

Private Sub Form_Load()
DTPFec_Ini.Value = Date
DTPFec_Fin.Value = Date
DTPFecMin.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    If OptFechas Then
        sOpcion = 1
    ElseIf OptNP Then
        sOpcion = 2
    ElseIf optcliente Then
        sOpcion = 3
    ElseIf OptRelacion Then
        Call lst_nps
        sNPs = DevuelveCampo("exec cc_quita_nps_repetidas_de_seleccion '" & sNPs & "'", cCONNECT)
        sOpcion = 4
    ElseIf OptEstCli Then
        sOpcion = 5
    End If
    
    If sOpcion = "1" Then
        If DTPFec_Ini.Value > DTPFec_Fin.Value Then
            MsgBox "Fecha Inicio debe ser menor a Fecha Fin", vbCritical
            DTPFec_Ini.SetFocus
            Exit Sub
        End If
        If DTPFec_Fin.Value - DTPFec_Ini.Value > 31 Then
            MsgBox "Rango no puede ser mayor a Un mes", vbCritical
            DTPFec_Fin.SetFocus
            Exit Sub
        End If
    End If
    
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub


Sub Reporte()
Dim oo As Object, lvSql As String, sRuta_Logo As String
On Error GoTo errReporte

sCod_Cliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente ='" & Trim(TxtCod_Cliente.Text) & "'", cCONNECT)

strSQL = "cf_muestra_nps_por_rango_Despacho '" & Format(DTPFec_Ini.Value, "dd/mm/yyyy") & "','" & Format(DTPFec_Fin.Value, "dd/mm/yyyy") & "','" & _
            sOpcion & "','" & Txtcod_Fabrica.Text & "','" & txtCod_OrdPro.Text & "','" & sCod_Cliente & "','" & sNPs & "','" & Format(DTPFecMin, "dd/mm/yyyy") & "','" & TxtCodEst_Cli.Text & "'"

sRuta_Logo = DevuelveCampo("SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

Set oo = CreateObject("excel.application")
oo.workbooks.Open vRuta & "\RptSegundasxDespacho.XLT"
oo.Visible = True
oo.displayalerts = False
oo.run "reporte", strSQL, Format(DTPFec_Ini.Value, "dd/mm/yyyy"), Format(DTPFec_Fin.Value, "dd/mm/yyyy"), cCONNECT, Trim(Txtcod_Fabrica.Text), Trim(txtNom_Fabrica.Text), txtCod_OrdPro.Text, sOpcion, sCod_Cliente, sNPs, Format(DTPFecMin, "dd/mm/yyyy"), TxtCodEst_Cli, sRuta_Logo
Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Private Sub lstOps_DblClick()
lstOps.RemoveItem lstOps.ListIndex
End Sub

Private Sub optcliente_Click()
If OptFechas Then
    FraFechas.Visible = True
    FraNP.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf OptNP Then
    FraNP.Visible = True
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf optcliente Then
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = True
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf OptRelacion Then
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = True
    FraEstiloCliente.Visible = False
Else
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = True
End If
End Sub

Private Sub OptEstCli_Click()
If OptFechas Then
    FraFechas.Visible = True
    FraNP.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf OptNP Then
    FraNP.Visible = True
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf optcliente Then
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = True
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf OptRelacion Then
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = True
    FraEstiloCliente.Visible = False
Else
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = True
End If

End Sub

Private Sub OptFechas_Click()
If OptFechas Then
    FraFechas.Visible = True
    FraNP.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf OptNP Then
    FraNP.Visible = True
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf optcliente Then
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = True
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf OptRelacion Then
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = True
    FraEstiloCliente.Visible = False
Else
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = True
End If
End Sub

Private Sub Option1_Click()

End Sub

Private Sub OptNP_Click()
If OptFechas Then
    FraFechas.Visible = True
    FraNP.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf OptNP Then
    FraNP.Visible = True
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf optcliente Then
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = True
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf OptRelacion Then
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = True
    FraEstiloCliente.Visible = False
Else
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = True
End If
End Sub

Private Sub OptRelacion_Click()
If OptFechas Then
    FraFechas.Visible = True
    FraNP.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf OptNP Then
    FraNP.Visible = True
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf optcliente Then
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = True
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = False
ElseIf OptRelacion Then
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = True
    FraEstiloCliente.Visible = False
Else
    FraNP.Visible = False
    FraFechas.Visible = False
    fraCliente.Visible = False
    FraRelacion.Visible = False
    FraEstiloCliente.Visible = True
End If
End Sub

Private Sub TxtCod_Cliente_Est_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    TxtCod_Cliente_Est.Text = UCase(TxtCod_Cliente_Est.Text)
    BuscaCliente_Est 1
    txtCod_TemCli.SetFocus
End If
End Sub

Private Sub TxtCod_Cliente_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    TxtCod_Cliente.Text = UCase(TxtCod_Cliente.Text)
    BuscaCliente 1
    FunctButt1.SetFocus
End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    BuscaFabrica 1
    txtCod_OrdPro.SetFocus
End If
End Sub

Private Sub txtCod_OrdPro_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    lblDes_EstPro.Tag = ""
    lblDes_EstPro = ""
    
    txtCod_OrdPro = Format(txtCod_OrdPro, "00000")
    
    strSQL = "SELECT a.Cod_Fabrica, a.Cod_OrdPro, a.Cod_EstPro, " & _
             "b.Des_EstPro " & _
             "FROM   ES_ORDPRO a, ES_ESTPRO b " & _
             "WHERE  a.Cod_Fabrica = '" & Txtcod_Fabrica & "' " & _
             "AND    a.Cod_OrdPro = '" & txtCod_OrdPro & "' " & _
             "AND    a.Cod_EstPro = b.Cod_EstPro "
             
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then
        lblDes_EstPro.Tag = !Cod_EstPro
        lblDes_EstPro = !Des_EstPro
        FunctButt1.SetFocus
    End If
    .Close
    End With
    Set rstAux = Nothing
    KeyAscii = 0
End If
End Sub

Private Sub txtCod_TemCli_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BuscaTemporada(1)
End If
End Sub

Private Sub TxtCodEst_Cli_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    FunctButt1.SetFocus
    'Call BuscaEstCli(2)
End If
End Sub

Private Sub TxtDes_TemCli_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BuscaTemporada(2)
End If
End Sub

Private Sub TxtNom_Cliente_Est_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BuscaCliente_Est(2)
End If
End Sub

Private Sub TxtNom_Cliente_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BuscaCliente(2)
End If
End Sub

Private Sub txtNom_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    BuscaFabrica 2
    SendKeys "{TAB}"
End If
End Sub

Public Sub BuscaFabrica(Opcion As Integer)
On Error GoTo fin
Dim iCol As Long
    
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    txtNom_Fabrica = Trim(txtNom_Fabrica)
    strSQL = "SELECT Cod_Fabrica, Nom_Fabrica FROM TG_FABRICA WHERE "
    
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Nom_Fabrica like '%" & txtNom_Fabrica & "%'"
    End Select
    strSQL = strSQL & " ORDER BY Cod_Fabrica"
    
    Txtcod_Fabrica = ""
    txtNom_Fabrica = ""
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Selccionar Version"
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Cod_Fabrica").Caption = "Version"
        .DGridLista.Columns("Cod_Fabrica").Width = 700
        .DGridLista.Columns("Nom_Fabrica").Caption = "Nombre"
        .DGridLista.Columns("Nom_Fabrica").Width = 5000
        For iCol = 3 To .DGridLista.Columns.Count
            .DGridLista.Columns(iCol).Visible = False
        Next iCol
        
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            Txtcod_Fabrica = Trim(rstAux!Cod_Fabrica)
            txtNom_Fabrica = Trim(rstAux!Nom_Fabrica)
        End If
    End With
    codigo = "": Descripcion = ""
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Busca Fabrica (" & Opcion & ")"
End Sub


Public Sub BuscaCliente(Opcion As Integer)
On Error GoTo fin
Dim iCol As Long
    
    If Opcion = 1 Then
        strSQL = "SELECT Abr_Cliente, Nom_Cliente FROM TG_CLIENTE WHERE ABR_CLIENTE LIKE '%" & Trim(TxtCod_Cliente.Text) & "%' order by abr_cliente"
    Else
        strSQL = "SELECT Abr_Cliente, Nom_Cliente FROM TG_CLIENTE WHERE nom_CLIENTE LIKE '%" & Trim(txtNom_Cliente.Text) & "%' order by nom_cliente"
    End If
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Seleccionar Cliente"
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Abr_Cliente").Caption = "Cliente"
        .DGridLista.Columns("Nom_Cliente").Caption = "Descripcion"
        .DGridLista.Columns("Abr_Cliente").Width = 750
        .DGridLista.Columns("Nom_Cliente").Width = 5000
        
        If rstAux.RecordCount > 1 Then
            .Show vbModal
        Else
            codigo = .DGridLista.Value(.DGridLista.Columns("Abr_Cliente").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("Nom_Cliente").Index)
        End If
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod_Cliente = Trim(rstAux!Abr_cliente)
            txtNom_Cliente = Trim(rstAux!Nom_Cliente)
        End If
    End With
    codigo = "": Descripcion = ""
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Busca Cliente (" & Opcion & ")"
End Sub


Private Sub TxtNp_GotFocus()
SelectionText TxtNp
End Sub

Private Sub TxtNp_KeyPress(KeyAscii As Integer)
Dim i As Integer
If KeyAscii = vbKeyReturn Then
        If IsNumeric(TxtNp.Text) And Len(RTrim(TxtNp.Text)) > 0 Then
            TxtNp.Text = LPad(TxtNp, 5, "0")
        End If
        
        If Not ExisteCampo("cod_ordpro", "es_ordpro", Trim(TxtNp.Text), cCONNECT) Then
            Aviso "Np Inválida o Inexistente ", 2
            SelectionText TxtNp
            Exit Sub
        Else
'            For i = 0 To lstOps.ListCount - 1
'                lstOps.ListIndex = i
'                sNPs = lstOps.Text
'                If Trim(TxtNp) = sNPs Then
'                    MsgBox "NP ya seleccionada", vbInformation
'                    TxtNp.SetFocus
'                    Exit Sub
'                End If
'            Next
            lstOps.AddItem TxtNp
            TxtNp.Text = ""
            TxtNp.SetFocus
        End If
End If
End Sub

Sub lst_nps()
Dim i As Integer
    If lstOps.ListCount <= 0 Then
        Aviso "Debe seleccionar " & Me.OptRelacion.Caption, 1
        Exit Sub
    End If
     
    sNPs = ""
    For i = 0 To lstOps.ListCount - 1
        lstOps.ListIndex = i
        sNPs = sNPs & lstOps.Text
        If i <> lstOps.ListCount - 1 Then
            sNPs = sNPs & ","
        End If
    Next
End Sub


Public Sub BuscaCliente_Est(Opcion As Integer)
On Error GoTo fin
Dim iCol As Long
    
    If Opcion = 1 Then
        strSQL = "SELECT Abr_Cliente, Nom_Cliente FROM TG_CLIENTE WHERE ABR_CLIENTE LIKE '%" & Trim(TxtCod_Cliente_Est.Text) & "%' order by abr_cliente"
    Else
        strSQL = "SELECT Abr_Cliente, Nom_Cliente FROM TG_CLIENTE WHERE nom_CLIENTE LIKE '%" & Trim(TxtNom_Cliente_Est.Text) & "%' order by nom_cliente"
    End If
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Seleccionar Cliente"
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Abr_Cliente").Caption = "Cliente"
        .DGridLista.Columns("Nom_Cliente").Caption = "Descripcion"
        .DGridLista.Columns("Abr_Cliente").Width = 750
        .DGridLista.Columns("Nom_Cliente").Width = 5000
        
        If rstAux.RecordCount > 1 Then
            .Show vbModal
        Else
            codigo = .DGridLista.Value(.DGridLista.Columns("Abr_Cliente").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("Nom_Cliente").Index)
        End If
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod_Cliente_Est = Trim(rstAux!Abr_cliente)
            TxtNom_Cliente_Est = Trim(rstAux!Nom_Cliente)
        End If
    End With
    codigo = "": Descripcion = ""
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Busca Cliente (" & Opcion & ")"
End Sub

Public Sub BuscaTemporada(Opcion As Integer)
On Error GoTo fin
Dim iCol As Long

    sCod_Cliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente = '" & TxtCod_Cliente_Est.Text & "'", cCONNECT)
    
    If Opcion = 1 Then
        strSQL = "SELECT cod_temcli as Codigo, nom_TemCli as Descripcion from tg_temcli where cod_cliente ='" & sCod_Cliente & "' and cod_temcli like '%" & Trim(txtCod_TemCli.Text) & "%' order by cod_temcli"
    Else
        strSQL = "SELECT cod_temcli as Codigo, nom_TemCli as Descripcion from tg_temcli where cod_cliente ='" & sCod_Cliente & "' and nom_temcli like '%" & Trim(TxtDes_TemCli.Text) & "%' order by nom_temcli"
    End If
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Seleccionar Temporada"
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Codigo").Width = 750
        .DGridLista.Columns("Descripcion").Width = 5000
        
        If rstAux.RecordCount > 1 Then
            .Show vbModal
        Else
            codigo = .DGridLista.Value(.DGridLista.Columns("codigo").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("Descripcion").Index)
        End If
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            txtCod_TemCli = Trim(rstAux!codigo)
            TxtDes_TemCli = Trim(rstAux!Descripcion)
        End If
    End With
    codigo = "": Descripcion = ""
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Busca Temporada (" & Opcion & ")"
End Sub


Public Sub BuscaEstCli(Opcion As Integer)
On Error GoTo fin
Dim iCol As Long

    sCod_Cliente = DevuelveCampo("select cod_cliente from tg_cliente where abr_cliente = '" & TxtCod_Cliente_Est.Text & "'", cCONNECT)
    
    strSQL = "SELECT Cod_EstCli as Codigo, Des_EstCli as Descripcion from tg_estclitem where cod_cliente ='" & sCod_Cliente & "' and cod_temcli = '" & Trim(txtCod_TemCli.Text) & "' and cod_estcli like '%" & Trim(TxtCodEst_Cli) & "%' order by cod_estcli"
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Seleccionar Estilo Cliente"
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Codigo").Width = 750
        .DGridLista.Columns("Descripcion").Width = 5000
        
        If rstAux.RecordCount > 1 Then
            .Show vbModal
        Else
            codigo = .DGridLista.Value(.DGridLista.Columns("codigo").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("Descripcion").Index)
        End If
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCodEst_Cli = Trim(rstAux!codigo)
            'TxtDes_TemCli = Trim(rstAux!Descripcion)
        End If
    End With
    codigo = "": Descripcion = ""
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Busca Estilo Cliente (" & Opcion & ")"
End Sub


