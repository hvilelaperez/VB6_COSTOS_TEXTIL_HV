VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_Costo_Promedio_Mensual 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mantenimiento de Costo Promedio Mensual"
   ClientHeight    =   6945
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11280
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6945
   ScaleWidth      =   11280
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Fra_EstampadoDig 
      Caption         =   "Estampado Digital"
      Enabled         =   0   'False
      Height          =   975
      Left            =   0
      TabIndex        =   51
      Top             =   3720
      Visible         =   0   'False
      Width           =   11175
      Begin VB.TextBox TXT_MATERIALES_DIRECTOS_SOLES_ED 
         Height          =   330
         Left            =   9720
         TabIndex        =   60
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_MATERIALES_DIRECTOS_PP_ED 
         Height          =   330
         Left            =   8400
         TabIndex        =   59
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_MATERIALES_DIRECTOS_KG_ED 
         Height          =   330
         Left            =   7080
         TabIndex        =   58
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TxtAno_Ed 
         Height          =   330
         Left            =   120
         TabIndex        =   52
         Top             =   480
         Width           =   800
      End
      Begin VB.TextBox TxtMes_Ed 
         Height          =   330
         Left            =   930
         TabIndex        =   53
         Top             =   480
         Width           =   800
      End
      Begin VB.TextBox TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_ED 
         Height          =   330
         Left            =   5760
         TabIndex        =   57
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_MANO_DE_OBRA_INDIRECTA_SOLES_ED 
         Height          =   330
         Left            =   4440
         TabIndex        =   56
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_MANO_DE_OBRA_DIRECTA_SOLES_ED 
         Height          =   330
         Left            =   3120
         TabIndex        =   55
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_MATERIALES_INDIRECTOS_SOLES_ED 
         Height          =   330
         Left            =   1800
         TabIndex        =   54
         Top             =   480
         Width           =   1300
      End
      Begin VB.Label Label55 
         Alignment       =   2  'Center
         Caption         =   "Materiales Directos Soles"
         Height          =   375
         Left            =   9720
         TabIndex        =   82
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label54 
         Alignment       =   2  'Center
         Caption         =   "Materiales Directos PP"
         Height          =   375
         Left            =   8400
         TabIndex        =   81
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label53 
         Alignment       =   2  'Center
         Caption         =   "Materiales Directos Kg"
         Height          =   375
         Left            =   7080
         TabIndex        =   79
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label52 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         Height          =   195
         Left            =   360
         TabIndex        =   77
         Top             =   240
         Width           =   285
      End
      Begin VB.Label Label51 
         AutoSize        =   -1  'True
         Caption         =   "Mes"
         Height          =   195
         Left            =   1065
         TabIndex        =   76
         Top             =   240
         Width           =   300
      End
      Begin VB.Label Label50 
         Alignment       =   2  'Center
         Caption         =   "Costos Indirectos De Fab. Soles"
         Height          =   375
         Left            =   5760
         TabIndex        =   74
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label48 
         Alignment       =   2  'Center
         Caption         =   "Mano Obra Indirecta Soles"
         Height          =   375
         Left            =   4440
         TabIndex        =   72
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label46 
         Alignment       =   2  'Center
         Caption         =   "Mano Obra Directa Soles"
         Height          =   375
         Left            =   3120
         TabIndex        =   70
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label44 
         Alignment       =   2  'Center
         Caption         =   "Materiales Indirectos Soles"
         Height          =   375
         Left            =   1800
         TabIndex        =   68
         Top             =   120
         Width           =   1335
      End
   End
   Begin VB.Frame Fra_Acabado 
      Caption         =   "Acabado"
      Enabled         =   0   'False
      Height          =   975
      Left            =   0
      TabIndex        =   44
      Top             =   4080
      Visible         =   0   'False
      Width           =   7215
      Begin VB.TextBox TXT_MATERIALES_INDIRECTOS_SOLES_AC 
         Height          =   330
         Left            =   1800
         TabIndex        =   63
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_MANO_DE_OBRA_DIRECTA_SOLES_AC 
         Height          =   330
         Left            =   3120
         TabIndex        =   64
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_MANO_DE_OBRA_INDIRECTA_SOLES_AC 
         Height          =   330
         Left            =   4440
         TabIndex        =   65
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_AC 
         Height          =   330
         Left            =   5760
         TabIndex        =   66
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TxtMes_Ac 
         Height          =   330
         Left            =   930
         TabIndex        =   62
         Top             =   480
         Width           =   800
      End
      Begin VB.TextBox TxtAno_Ac 
         Height          =   330
         Left            =   120
         TabIndex        =   61
         Top             =   480
         Width           =   800
      End
      Begin VB.Label Label41 
         Alignment       =   2  'Center
         Caption         =   "Materiales Indirectos Soles"
         Height          =   375
         Left            =   1800
         TabIndex        =   50
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label39 
         Alignment       =   2  'Center
         Caption         =   "Mano Obra Directa Soles"
         Height          =   375
         Left            =   3120
         TabIndex        =   49
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label37 
         Alignment       =   2  'Center
         Caption         =   "Mano Obra Indirecta Soles"
         Height          =   375
         Left            =   4440
         TabIndex        =   48
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label35 
         Alignment       =   2  'Center
         Caption         =   "Costos Indirectos De Fab. Soles"
         Height          =   375
         Left            =   5760
         TabIndex        =   47
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label34 
         AutoSize        =   -1  'True
         Caption         =   "Mes"
         Height          =   195
         Left            =   1065
         TabIndex        =   46
         Top             =   240
         Width           =   300
      End
      Begin VB.Label Label33 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         Height          =   195
         Left            =   360
         TabIndex        =   45
         Top             =   240
         Width           =   285
      End
   End
   Begin VB.Frame Fra_Lavado 
      Caption         =   "Lavandería"
      Enabled         =   0   'False
      Height          =   975
      Left            =   120
      TabIndex        =   31
      Top             =   4680
      Visible         =   0   'False
      Width           =   7215
      Begin VB.TextBox TxtAno_Lv 
         Height          =   330
         Left            =   120
         TabIndex        =   38
         Top             =   480
         Width           =   800
      End
      Begin VB.TextBox TxtMes_Lv 
         Height          =   330
         Left            =   930
         TabIndex        =   39
         Top             =   480
         Width           =   800
      End
      Begin VB.TextBox TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_LV 
         Height          =   330
         Left            =   5760
         TabIndex        =   32
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_MANO_DE_OBRA_INDIRECTA_SOLES_LV 
         Height          =   330
         Left            =   4440
         TabIndex        =   43
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_MANO_DE_OBRA_DIRECTA_SOLES_LV 
         Height          =   330
         Left            =   3120
         TabIndex        =   41
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_MATERIALES_INDIRECTOS_SOLES_LV 
         Height          =   330
         Left            =   1800
         TabIndex        =   40
         Top             =   480
         Width           =   1300
      End
      Begin VB.Label Label32 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         Height          =   195
         Left            =   360
         TabIndex        =   42
         Top             =   240
         Width           =   285
      End
      Begin VB.Label Label31 
         AutoSize        =   -1  'True
         Caption         =   "Mes"
         Height          =   195
         Left            =   1065
         TabIndex        =   37
         Top             =   240
         Width           =   300
      End
      Begin VB.Label Label30 
         Alignment       =   2  'Center
         Caption         =   "Costos Indirectos De Fab. Soles"
         Height          =   375
         Left            =   5760
         TabIndex        =   36
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label28 
         Alignment       =   2  'Center
         Caption         =   "Mano Obra Indirecta Soles"
         Height          =   375
         Left            =   4440
         TabIndex        =   35
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label26 
         Alignment       =   2  'Center
         Caption         =   "Mano Obra Directa Soles"
         Height          =   375
         Left            =   3120
         TabIndex        =   34
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label24 
         Alignment       =   2  'Center
         Caption         =   "Materiales Indirectos Soles"
         Height          =   375
         Left            =   1800
         TabIndex        =   33
         Top             =   120
         Width           =   1335
      End
   End
   Begin VB.Frame Fra_Tintoreria 
      Caption         =   "Tintorería"
      Enabled         =   0   'False
      Height          =   975
      Left            =   0
      TabIndex        =   23
      Top             =   4440
      Visible         =   0   'False
      Width           =   8535
      Begin VB.TextBox TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_TI 
         Height          =   330
         Left            =   7080
         TabIndex        =   80
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_MANO_DE_OBRA_INDIRECTA_SOLES_TI 
         Height          =   330
         Left            =   5760
         TabIndex        =   78
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_MANO_DE_OBRA_DIRECTA_SOLES_TI 
         Height          =   330
         Left            =   4440
         TabIndex        =   75
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_MATERIALES_INDIRECTOS_SOLES_TI 
         Height          =   330
         Left            =   3120
         TabIndex        =   73
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TXT_QUIMICOS_INDIRECTOS_SOLES_TI 
         Height          =   330
         Left            =   1800
         TabIndex        =   71
         Top             =   480
         Width           =   1300
      End
      Begin VB.TextBox TxtAno_Ti 
         Height          =   330
         Left            =   120
         TabIndex        =   67
         Top             =   480
         Width           =   800
      End
      Begin VB.TextBox TxtMes_Ti 
         Height          =   330
         Left            =   930
         TabIndex        =   69
         Top             =   480
         Width           =   800
      End
      Begin VB.Label Label22 
         Alignment       =   2  'Center
         Caption         =   "Costos Indirectos De Fab. Soles"
         Height          =   375
         Left            =   7080
         TabIndex        =   30
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label20 
         Alignment       =   2  'Center
         Caption         =   "Mano Obra Indirecta Soles"
         Height          =   375
         Left            =   5760
         TabIndex        =   29
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label18 
         Alignment       =   2  'Center
         Caption         =   "Mano Obra Directa Soles"
         Height          =   375
         Left            =   4440
         TabIndex        =   28
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label16 
         Alignment       =   2  'Center
         Caption         =   "Materiales Indirectos Soles"
         Height          =   375
         Left            =   3120
         TabIndex        =   27
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         Caption         =   "Quimicos Indirectos Soles"
         Height          =   375
         Left            =   1800
         TabIndex        =   26
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         Height          =   195
         Left            =   360
         TabIndex        =   25
         Top             =   240
         Width           =   285
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Mes"
         Height          =   195
         Left            =   1065
         TabIndex        =   24
         Top             =   240
         Width           =   300
      End
   End
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   11175
      Begin VB.ComboBox Combo1 
         Height          =   315
         ItemData        =   "Frm_Costo_Promedio_Mensual.frx":0000
         Left            =   1080
         List            =   "Frm_Costo_Promedio_Mensual.frx":0013
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   360
         Width           =   2895
      End
      Begin VB.TextBox txt_BAno 
         Height          =   285
         Left            =   5280
         MaxLength       =   4
         TabIndex        =   0
         Top             =   360
         Width           =   1095
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   6840
         TabIndex        =   1
         Top             =   240
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label9 
         Caption         =   "Área :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   21
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Año :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4440
         TabIndex        =   10
         Top             =   360
         Width           =   1215
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4335
      Left            =   0
      TabIndex        =   11
      Top             =   840
      Width           =   11175
      _ExtentX        =   19711
      _ExtentY        =   7646
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_Costo_Promedio_Mensual.frx":0056
      Column(2)       =   "Frm_Costo_Promedio_Mensual.frx":0172
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_Costo_Promedio_Mensual.frx":0216
      FormatStyle(2)  =   "Frm_Costo_Promedio_Mensual.frx":034E
      FormatStyle(3)  =   "Frm_Costo_Promedio_Mensual.frx":03FE
      FormatStyle(4)  =   "Frm_Costo_Promedio_Mensual.frx":04B2
      FormatStyle(5)  =   "Frm_Costo_Promedio_Mensual.frx":058A
      FormatStyle(6)  =   "Frm_Costo_Promedio_Mensual.frx":0642
      ImageCount      =   0
      PrinterProperties=   "Frm_Costo_Promedio_Mensual.frx":0722
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   1560
      TabIndex        =   12
      Top             =   6360
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   900
      Custom          =   $"Frm_Costo_Promedio_Mensual.frx":08FA
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame2 
      Caption         =   "Tejido"
      Enabled         =   0   'False
      Height          =   1005
      Left            =   0
      TabIndex        =   13
      Top             =   5400
      Visible         =   0   'False
      Width           =   8415
      Begin VB.TextBox TxtCosto_MS 
         Height          =   330
         Left            =   1725
         TabIndex        =   4
         Top             =   585
         Width           =   1300
      End
      Begin VB.TextBox TxtCosto_PC 
         Height          =   330
         Left            =   7035
         TabIndex        =   9
         Top             =   600
         Width           =   1300
      End
      Begin VB.TextBox TxtCosto_IF 
         Height          =   330
         Left            =   5760
         TabIndex        =   7
         Top             =   600
         Width           =   1300
      End
      Begin VB.TextBox TxtCosto_MOI 
         Height          =   330
         Left            =   4440
         TabIndex        =   6
         Top             =   585
         Width           =   1300
      End
      Begin VB.TextBox TxtCosto_MOD 
         Height          =   330
         Left            =   3060
         TabIndex        =   5
         Top             =   585
         Width           =   1300
      End
      Begin VB.TextBox TxtMes 
         Height          =   330
         Left            =   900
         TabIndex        =   3
         Top             =   600
         Width           =   800
      End
      Begin VB.TextBox TxtAno 
         Height          =   330
         Left            =   90
         TabIndex        =   2
         Top             =   585
         Width           =   800
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         Caption         =   "Costo Quimicos Indirectos"
         Height          =   420
         Left            =   7035
         TabIndex        =   20
         Top             =   135
         Width           =   1300
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         Caption         =   "Costo Indirecto Fabricacion"
         Height          =   420
         Left            =   5715
         TabIndex        =   19
         Top             =   135
         Width           =   1300
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   "Costo Mano Obra Indirecta"
         Height          =   420
         Left            =   4380
         TabIndex        =   18
         Top             =   135
         Width           =   1300
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         Caption         =   "Costo Mano Obra Directa"
         Height          =   420
         Left            =   3060
         TabIndex        =   17
         Top             =   135
         Width           =   1300
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "Costo Material Suministro"
         Height          =   420
         Left            =   1725
         TabIndex        =   16
         Top             =   135
         Width           =   1300
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Mes"
         Height          =   195
         Left            =   1035
         TabIndex        =   15
         Top             =   210
         Width           =   300
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         Height          =   195
         Left            =   330
         TabIndex        =   14
         Top             =   210
         Width           =   285
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Costo_Promedio_Mensual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Combo1_Click()
If Combo1.ListIndex = 0 Then
  Frame2.Visible = True
  Fra_Tintoreria.Visible = False
  Fra_Lavado.Visible = False
  Fra_EstampadoDig.Visible = False
  Fra_Acabado.Visible = False
ElseIf Combo1.ListIndex = 1 Then
  Fra_Tintoreria.Visible = True
  Frame2.Visible = False
  Fra_Lavado.Visible = False
  Fra_EstampadoDig.Visible = False
  Fra_Acabado.Visible = False
ElseIf Combo1.ListIndex = 2 Then
  Fra_Lavado.Visible = True
  Frame2.Visible = False
  Fra_Tintoreria.Visible = False
  Fra_EstampadoDig.Visible = False
  Fra_Acabado.Visible = False
ElseIf Combo1.ListIndex = 3 Then
  Fra_EstampadoDig.Visible = True
  Frame2.Visible = False
  Fra_Tintoreria.Visible = False
  Fra_Lavado.Visible = False
  Fra_Acabado.Visible = False
ElseIf Combo1.ListIndex = 4 Then
  Fra_Acabado.Visible = True
  Frame2.Visible = False
  Fra_Tintoreria.Visible = False
  Fra_Lavado.Visible = False
  Fra_EstampadoDig.Visible = False
End If
CARGAR
End Sub

Private Sub Form_Load()
Dim sSeguridad As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
FunctButt3.FunctionsUser = sSeguridad
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim strSQL As String
Select Case ActionName
       Case "BUSCAR"
            If Me.Combo1.Text = "" Then
              MsgBox "Debe seleccionar un Área", vbInformation, "Mensaje del Sistema"
              Exit Sub
            End If
            If Me.txt_BAno.Text = "" Then
              MsgBox "Debe Ingresar el Año", vbInformation, "Mensaje del Sistema"
              Exit Sub
            End If
            CARGAR
End Select
End Sub
Sub CARGAR()
On Error GoTo Fall
Dim strSQL As String
strSQL = "Costos_Promedio_Mensual_Mostrar '" & Trim(Me.txt_BAno.Text) & "','" & Trim(Me.Combo1.Text) & "'"
Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.ColumnHeaderHeight = 480
GridEX1.Columns("Ano").Width = 800
GridEX1.Columns("Ano").TextAlignment = jgexAlignCenter
GridEX1.Columns("Mes").Width = 800
GridEX1.Columns("Mes").TextAlignment = jgexAlignCenter
GridEX1.Columns("Area").Width = 1300
GridEX1.Columns("Area").TextAlignment = jgexAlignCenter
GridEX1.Columns("Ano").Caption = "Año"
GridEX1.Columns("Mes").Caption = "Mes"
GridEX1.Columns("Area").Caption = "Área"
If Combo1.ListIndex = 0 Then
  GridEX1.Columns("Costo_Material_Suministro").Width = 1300
  GridEX1.Columns("Costo_Material_Suministro").TextAlignment = jgexAlignCenter
  GridEX1.Columns("Costo_Mano_Obra_Directa").Width = 1300
  GridEX1.Columns("Costo_Mano_Obra_Directa").TextAlignment = jgexAlignCenter
  GridEX1.Columns("Costo_Mano_Obra_Indirecta").Width = 1300
  GridEX1.Columns("Costo_Mano_Obra_Indirecta").TextAlignment = jgexAlignCenter
  GridEX1.Columns("Costo_Indirecto_Fabricacion").Width = 1300
  GridEX1.Columns("Costo_Indirecto_Fabricacion").TextAlignment = jgexAlignCenter
  GridEX1.Columns("costo_quimico_indirecto").Width = 1300
  GridEX1.Columns("costo_quimico_indirecto").TextAlignment = jgexAlignCenter
  GridEX1.Columns("Costo_Conversion").Width = 1300
  GridEX1.Columns("Costo_Conversion").TextAlignment = jgexAlignCenter
  GridEX1.Columns("Costo_Material_Suministro").Caption = "Costo Material Suministro"
  GridEX1.Columns("Costo_Mano_Obra_Directa").Caption = "Costo Mano Obra Directa"
  GridEX1.Columns("Costo_Mano_Obra_Indirecta").Caption = "Costo Mano Obra Indirecta"
  GridEX1.Columns("Costo_Indirecto_Fabricacion").Caption = "Costo Indirecto Fabricacion"
  GridEX1.Columns("costo_quimico_indirecto").Caption = "Costo Quimico Indirecto"
  GridEX1.Columns("Costo_Conversion").Caption = "Costo Conversión"
Else
  GridEX1.Columns("QUIMICOS_INDIRECTOS_SOLES").Width = 1300
  GridEX1.Columns("QUIMICOS_INDIRECTOS_SOLES").TextAlignment = jgexAlignCenter
  GridEX1.Columns("MATERIALES_INDIRECTOS_SOLES").Width = 1300
  GridEX1.Columns("MATERIALES_INDIRECTOS_SOLES").TextAlignment = jgexAlignCenter
  GridEX1.Columns("MANO_DE_OBRA_DIRECTA_SOLES").Width = 1300
  GridEX1.Columns("MANO_DE_OBRA_DIRECTA_SOLES").TextAlignment = jgexAlignCenter
  GridEX1.Columns("MANO_DE_OBRA_INDIRECTA_SOLES").Width = 1300
  GridEX1.Columns("MANO_DE_OBRA_INDIRECTA_SOLES").TextAlignment = jgexAlignCenter
  GridEX1.Columns("COSTOS_INDIRECTOS_DE_FABRICACION_SOLES").Width = 1300
  GridEX1.Columns("COSTOS_INDIRECTOS_DE_FABRICACION_SOLES").TextAlignment = jgexAlignCenter
  GridEX1.Columns("MATERIALES_DIRECTOS_KG").Width = 1300
  GridEX1.Columns("MATERIALES_DIRECTOS_KG").TextAlignment = jgexAlignCenter
  GridEX1.Columns("MATERIALES_DIRECTOS_PP").Width = 1300
  GridEX1.Columns("MATERIALES_DIRECTOS_PP").TextAlignment = jgexAlignCenter
  GridEX1.Columns("MATERIALES_DIRECTOS_SOLES").Width = 1300
  GridEX1.Columns("MATERIALES_DIRECTOS_SOLES").TextAlignment = jgexAlignCenter
End If
Exit Sub
Fall:
ErrorHandler err, "CARGA_GRID"
End Sub

Sub limpiar()
TxtAno.Text = ""
TxtMes.Text = ""
TxtCosto_MS.Text = "0.00"
TxtCosto_MOD.Text = "0.00"
TxtCosto_MOI.Text = "0.00"
TxtCosto_IF.Text = "0.00"
TxtCosto_PC.Text = "0.00"
TxtAno_Ed.Text = ""
TxtMes_Ed.Text = ""
TXT_MATERIALES_INDIRECTOS_SOLES_ED.Text = "0.00"
TXT_MANO_DE_OBRA_DIRECTA_SOLES_ED.Text = "0.00"
TXT_MANO_DE_OBRA_INDIRECTA_SOLES_ED.Text = "0.00"
TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_ED.Text = "0.00"
TXT_MATERIALES_DIRECTOS_KG_ED.Text = "0.00"
TXT_MATERIALES_DIRECTOS_PP_ED.Text = "0.00"
TXT_MATERIALES_DIRECTOS_SOLES_ED.Text = "0.00"
TxtAno_Ac.Text = ""
TxtMes_Ac.Text = ""
TXT_MATERIALES_INDIRECTOS_SOLES_AC.Text = "0.00"
TXT_MANO_DE_OBRA_DIRECTA_SOLES_AC.Text = "0.00"
TXT_MANO_DE_OBRA_INDIRECTA_SOLES_AC.Text = "0.00"
TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_AC.Text = "0.00"
TxtAno_Lv.Text = ""
TxtMes_Lv.Text = ""
TXT_MATERIALES_INDIRECTOS_SOLES_LV.Text = "0.00"
TXT_MANO_DE_OBRA_DIRECTA_SOLES_LV.Text = "0.00"
TXT_MANO_DE_OBRA_INDIRECTA_SOLES_LV.Text = "0.00"
TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_LV.Text = "0.00"
TxtAno_Ti.Text = ""
TxtMes_Ti.Text = ""
TXT_QUIMICOS_INDIRECTOS_SOLES_TI.Text = "0.00"
TXT_MATERIALES_INDIRECTOS_SOLES_TI.Text = "0.00"
TXT_MANO_DE_OBRA_DIRECTA_SOLES_TI.Text = "0.00"
TXT_MANO_DE_OBRA_INDIRECTA_SOLES_TI.Text = "0.00"
TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_TI.Text = "0.00"
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
       Case "NUEVO"
            Combo1.Enabled = True
            If Combo1.ListIndex = 0 Then
              TxtAno.Enabled = True
              TxtMes.Enabled = True
              Frame2.Enabled = True
              TxtAno.SetFocus
              Fra_Tintoreria.Enabled = False
              Fra_Lavado.Enabled = False
              Me.Fra_EstampadoDig.Enabled = False
              Fra_Acabado.Enabled = False
            ElseIf Combo1.ListIndex = 1 Then
              TxtAno_Ti.Enabled = True
              TxtMes_Ti.Enabled = True
              Fra_Tintoreria.Enabled = True
              TxtAno_Ti.SetFocus
              Frame2.Enabled = False
              Fra_Lavado.Enabled = False
              Fra_EstampadoDig.Enabled = False
              Fra_Acabado.Enabled = False
            ElseIf Combo1.ListIndex = 2 Then
              TxtAno_Lv.Enabled = True
              TxtMes_Lv.Enabled = True
              Fra_Lavado.Enabled = True
              TxtAno_Lv.SetFocus
              Frame2.Enabled = False
              Fra_Tintoreria.Enabled = False
              Fra_EstampadoDig.Enabled = False
              Fra_Acabado.Enabled = False
            ElseIf Combo1.ListIndex = 3 Then
              TxtAno_Ed.Enabled = True
              TxtMes_Ed.Enabled = True
              Fra_EstampadoDig.Enabled = True
              TxtAno_Ed.SetFocus
              Frame2.Enabled = False
              Fra_Tintoreria.Enabled = False
              Fra_Lavado.Enabled = False
              Fra_Acabado.Enabled = False
            ElseIf Combo1.ListIndex = 4 Then
              TxtAno_Ac.Enabled = True
              TxtMes_Ac.Enabled = True
              Fra_Acabado.Enabled = True
              TxtAno_Ac.SetFocus
              Frame2.Enabled = False
              Fra_Tintoreria.Enabled = False
              Fra_Lavado.Enabled = False
              Fra_EstampadoDig.Enabled = False
            End If
            limpiar
            FunctButt3.Tag = "A"
       Case "MODIFICAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Combo1.Enabled = False
            If Combo1.ListIndex = 0 Then
              Frame2.Enabled = True
              TxtAno.Enabled = False
              TxtMes.Enabled = False
              TxtCosto_MS.SetFocus
            ElseIf Combo1.ListIndex = 1 Then
              Fra_Tintoreria.Enabled = True
              TxtAno_Ti.Enabled = False
              TxtMes_Ti.Enabled = False
              TXT_QUIMICOS_INDIRECTOS_SOLES_TI.SetFocus
            ElseIf Combo1.ListIndex = 2 Then
              Fra_Lavado.Enabled = True
              TxtAno_Lv.Enabled = False
              TxtMes_Lv.Enabled = False
              TXT_MATERIALES_INDIRECTOS_SOLES_LV.SetFocus
            ElseIf Combo1.ListIndex = 3 Then
              Fra_EstampadoDig.Enabled = True
              TxtAno_Ed.Enabled = False
              TxtMes_Ed.Enabled = False
              TXT_MATERIALES_INDIRECTOS_SOLES_ED.SetFocus
            ElseIf Combo1.ListIndex = 4 Then
              Fra_Acabado.Enabled = True
              TxtAno_Ac.Enabled = False
              TxtMes_Ac.Enabled = False
              TXT_MATERIALES_INDIRECTOS_SOLES_AC.SetFocus
            End If
            FunctButt3.Tag = "M"
            Call CARGA_DATOS
       Case "ELIMINAR"
            If MsgBox("Esta seguro(a) de eliminar el registro?", vbQuestion + vbYesNo, "Pregunta") = vbYes Then
              If GridEX1.RowCount = 0 Then Exit Sub
              If ELIMINAR_PROMEDIO_MENSUAL(GridEX1.Value(GridEX1.Columns("Ano").Index), GridEX1.Value(GridEX1.Columns("Mes").Index), Combo1.Text) Then
                Call CARGAR
              End If
            End If
       Case "GRABAR"
            If VALIDA_DATOS Then
              If GRABAR_PROMEDIO_MENSUAL(FunctButt3.Tag, Combo1.Text) Then
                FunctButt3.Tag = ""
                If Combo1.ListIndex = 0 Then
                  Frame2.Enabled = False
                  TxtAno.Enabled = True
                  TxtMes.Enabled = True
                ElseIf Combo1.ListIndex = 1 Then
                  Fra_Tintoreria.Enabled = False
                  TxtAno_Ti.Enabled = True
                  TxtMes_Ti.Enabled = True
                ElseIf Combo1.ListIndex = 2 Then
                  Fra_Lavado.Enabled = False
                  TxtAno_Lv.Enabled = True
                  TxtMes_Lv.Enabled = True
                ElseIf Combo1.ListIndex = 3 Then
                  Fra_EstampadoDig.Enabled = False
                  TxtAno_Ed.Enabled = True
                  TxtMes_Ed.Enabled = True
                ElseIf Combo1.ListIndex = 4 Then
                  Fra_Acabado.Enabled = False
                  TxtAno_Ac.Enabled = True
                  TxtMes_Ac.Enabled = True
                End If
                Combo1.Enabled = True
              End If
              Call CARGAR
              Call limpiar
            End If
       Case "CANCELAR"
'                Frame2.Enabled = False
'                TxtAno.Enabled = True
'                TxtMes.Enabled = True
                If Combo1.ListIndex = 0 Then
                  Frame2.Enabled = False
                  TxtAno.Enabled = True
                  TxtMes.Enabled = True
                 ElseIf Combo1.ListIndex = 1 Then
                  Fra_Tintoreria.Enabled = False
                  TxtAno_Ti.Enabled = True
                  TxtMes_Ti.Enabled = True
                 ElseIf Combo1.ListIndex = 2 Then
                  Fra_Lavado.Enabled = False
                  TxtAno_Lv.Enabled = True
                  TxtMes_Lv.Enabled = True
                 ElseIf Combo1.ListIndex = 3 Then
                  Fra_EstampadoDig.Enabled = False
                  TxtAno_Ed.Enabled = True
                  TxtMes_Ed.Enabled = True
                 ElseIf Combo1.ListIndex = 4 Then
                  Fra_Acabado.Enabled = False
                  TxtAno_Ac.Enabled = True
                  TxtMes_Ac.Enabled = True
                 End If
                                
                Combo1.Enabled = True
                FunctButt3.Tag = "M"
                Call limpiar
        Case "SALIR"
                Unload Me
    End Select
End Sub

Function GRABAR_PROMEDIO_MENSUAL(ByVal sOpcion As String, ByVal sCod_Almacen As String) As Boolean
On Error GoTo hand
GRABAR_PROMEDIO_MENSUAL = True
Dim strSQL As String
If Trim(TxtCosto_MS.Text) = "" Then TxtCosto_MS.Text = 0
If Trim(TxtCosto_MOD.Text) = "" Then TxtCosto_MOD.Text = 0
If Trim(TxtCosto_MOI.Text) = "" Then TxtCosto_MOI.Text = 0
If Trim(TxtCosto_IF.Text) = "" Then TxtCosto_IF.Text = 0
If Trim(TxtCosto_PC.Text) = "" Then TxtCosto_PC.Text = 0

If Trim(TXT_QUIMICOS_INDIRECTOS_SOLES_TI.Text) = "" Then TXT_QUIMICOS_INDIRECTOS_SOLES_TI.Text = 0
If Trim(TXT_MATERIALES_INDIRECTOS_SOLES_TI.Text) = "" Then TXT_MATERIALES_INDIRECTOS_SOLES_TI.Text = 0
If Trim(TXT_MANO_DE_OBRA_DIRECTA_SOLES_TI.Text) = "" Then TXT_MANO_DE_OBRA_DIRECTA_SOLES_TI.Text = 0
If Trim(TXT_MANO_DE_OBRA_INDIRECTA_SOLES_TI.Text) = "" Then TXT_MANO_DE_OBRA_INDIRECTA_SOLES_TI.Text = 0
If Trim(TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_TI.Text) = "" Then TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_TI.Text = 0

If Trim(TXT_MATERIALES_INDIRECTOS_SOLES_LV.Text) = "" Then TXT_MATERIALES_INDIRECTOS_SOLES_LV.Text = 0
If Trim(TXT_MANO_DE_OBRA_DIRECTA_SOLES_LV.Text) = "" Then TXT_MANO_DE_OBRA_DIRECTA_SOLES_LV.Text = 0
If Trim(TXT_MANO_DE_OBRA_INDIRECTA_SOLES_LV.Text) = "" Then TXT_MANO_DE_OBRA_INDIRECTA_SOLES_LV.Text = 0
If Trim(TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_LV.Text) = "" Then TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_LV.Text = 0

If Trim(TXT_MATERIALES_INDIRECTOS_SOLES_ED.Text) = "" Then TXT_MATERIALES_INDIRECTOS_SOLES_ED.Text = 0
If Trim(TXT_MANO_DE_OBRA_DIRECTA_SOLES_ED.Text) = "" Then TXT_MANO_DE_OBRA_DIRECTA_SOLES_ED.Text = 0
If Trim(TXT_MANO_DE_OBRA_INDIRECTA_SOLES_ED.Text) = "" Then TXT_MANO_DE_OBRA_INDIRECTA_SOLES_ED.Text = 0
If Trim(TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_ED.Text) = "" Then TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_ED.Text = 0
If Trim(TXT_MATERIALES_DIRECTOS_KG_ED.Text) = "" Then TXT_MATERIALES_DIRECTOS_KG_ED.Text = 0
If Trim(TXT_MATERIALES_DIRECTOS_PP_ED.Text) = "" Then TXT_MATERIALES_DIRECTOS_PP_ED.Text = 0
If Trim(TXT_MATERIALES_DIRECTOS_SOLES_ED.Text) = "" Then TXT_MATERIALES_DIRECTOS_SOLES_ED.Text = 0

If Trim(TXT_MATERIALES_INDIRECTOS_SOLES_AC.Text) = "" Then TXT_MATERIALES_INDIRECTOS_SOLES_AC.Text = 0
If Trim(TXT_MANO_DE_OBRA_DIRECTA_SOLES_AC.Text) = "" Then TXT_MANO_DE_OBRA_DIRECTA_SOLES_AC.Text = 0
If Trim(TXT_MANO_DE_OBRA_INDIRECTA_SOLES_AC.Text) = "" Then TXT_MANO_DE_OBRA_INDIRECTA_SOLES_AC.Text = 0
If Trim(TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_AC.Text) = "" Then TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_AC.Text = 0

If Combo1.ListIndex = 0 Then
  strSQL = "EXEC Costos_Promedio_Mensual_INSUPD '" & sOpcion & "','" & TxtAno.Text & "','" & TxtMes.Text & "','" & _
           TxtCosto_MS.Text & "','" & TxtCosto_MOD.Text & "','" & TxtCosto_MOI.Text & "','" & TxtCosto_IF.Text & "','" & _
            TxtCosto_PC.Text & "','" & sCod_Almacen & "'"
ElseIf Combo1.ListIndex = 1 Then
  strSQL = "EXEC Costos_Promedio_Mensual_INSUPD '" & sOpcion & "','" & TxtAno_Ti.Text & "','" & TxtMes_Ti.Text & "','0','0','0','0','0','" & sCod_Almacen & "','0','0','" & TXT_QUIMICOS_INDIRECTOS_SOLES_TI.Text & "','0','" & _
            TXT_MATERIALES_INDIRECTOS_SOLES_TI.Text & "','0','" & TXT_MANO_DE_OBRA_DIRECTA_SOLES_TI.Text & "','0','" & TXT_MANO_DE_OBRA_INDIRECTA_SOLES_TI.Text & "','0','" & _
            TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_TI.Text & "'"
ElseIf Combo1.ListIndex = 2 Then
  strSQL = "EXEC Costos_Promedio_Mensual_INSUPD '" & sOpcion & "','" & _
            TxtAno_Lv.Text & "','" & TxtMes_Lv.Text & "','0','0','0','0','0','" & sCod_Almacen & "','0','0','0','0','" & TXT_MATERIALES_INDIRECTOS_SOLES_LV.Text & "','0','" & _
            TXT_MANO_DE_OBRA_DIRECTA_SOLES_LV.Text & "','0','" & TXT_MANO_DE_OBRA_INDIRECTA_SOLES_LV.Text & "','0','" & TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_LV.Text & "'"
ElseIf Combo1.ListIndex = 3 Then
  strSQL = "EXEC Costos_Promedio_Mensual_INSUPD '" & sOpcion & "','" & _
            TxtAno_Ed.Text & "','" & TxtMes_Ed.Text & "','0','0','0','0','0','" & sCod_Almacen & "','0','0','0','0','" & _
            TXT_MATERIALES_INDIRECTOS_SOLES_ED.Text & "','0','" & TXT_MANO_DE_OBRA_DIRECTA_SOLES_ED.Text & "','0','" & _
            TXT_MANO_DE_OBRA_INDIRECTA_SOLES_ED.Text & "','0','" & TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_ED.Text & "','" & _
            TXT_MATERIALES_DIRECTOS_KG_ED.Text & "','" & TXT_MATERIALES_DIRECTOS_PP_ED.Text & "','" & TXT_MATERIALES_DIRECTOS_SOLES_ED.Text & "'"
ElseIf Combo1.ListIndex = 4 Then
  strSQL = "EXEC Costos_Promedio_Mensual_INSUPD '" & sOpcion & "','" & _
            TxtAno_Ac.Text & "','" & TxtMes_Ac.Text & "','0','0','0','0','0','" & sCod_Almacen & "','0','0','0','0','" & _
            TXT_MATERIALES_INDIRECTOS_SOLES_AC.Text & "','0','" & _
            TXT_MANO_DE_OBRA_DIRECTA_SOLES_AC.Text & "','0','" & _
            TXT_MANO_DE_OBRA_INDIRECTA_SOLES_AC.Text & "','0','" & _
            TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_AC.Text & "'"
End If
Call ExecuteSQL(cCONNECT, strSQL)
Dim amensaje As New clsMessages
amensaje.Codigo = MESSAGECODE.kMESSAGE_INF_DATA_SAVE
Informa "", amensaje
Exit Function
hand:
GRABAR_PROMEDIO_MENSUAL = False
ErrorHandler err, "Costo Promedio Mensual"
End Function


Function ELIMINAR_PROMEDIO_MENSUAL(ByVal sAno As String, ByVal sMes As String, ByVal sCod_Almacen As String) As Boolean
On Error GoTo hand
    ELIMINAR_PROMEDIO_MENSUAL = True
    Dim strSQL As String
    strSQL = "EXEC Costos_Promedio_Mensual_DEL '" & _
        sAno & "','" & _
        sMes & "','" & sCod_Almacen & "'"
    Call ExecuteSQL(cCONNECT, strSQL)
    
        Dim amensaje As New clsMessages
        amensaje.Codigo = MESSAGECODE.kMESSAGE_INF_DATA_DELETE
        Informa "", amensaje
   
Exit Function
hand:
    ELIMINAR_PROMEDIO_MENSUAL = False
    ErrorHandler err, "Costo Promedio Mensual"
End Function

Function VALIDA_DATOS() As Boolean

    VALIDA_DATOS = True
    
    If Me.Combo1.ListIndex = 0 Then
        If Trim(TxtAno.Text) = "" Then
            MsgBox "Ingrese Año...", vbCritical, "Valida Costo Promedio Mensual"
            VALIDA_DATOS = False
            Exit Function
        End If
    
        If Trim(TxtMes.Text) = "" Then
            MsgBox "Ingrese Mes...", vbCritical, "Valida Costo Promedio Mensual"
            VALIDA_DATOS = False
            Exit Function
        End If
    ElseIf Me.Combo1.ListIndex = 1 Then
        If Trim(TxtAno_Ti.Text) = "" Then
            MsgBox "Ingrese Año...", vbCritical, "Valida Costo Promedio Mensual"
            VALIDA_DATOS = False
            Exit Function
        End If
    
        If Trim(TxtMes_Ti.Text) = "" Then
            MsgBox "Ingrese Mes...", vbCritical, "Valida Costo Promedio Mensual"
            VALIDA_DATOS = False
            Exit Function
        End If
        
    ElseIf Me.Combo1.ListIndex = 2 Then
        If Trim(TxtAno_Lv.Text) = "" Then
            MsgBox "Ingrese Año...", vbCritical, "Valida Costo Promedio Mensual"
            VALIDA_DATOS = False
            Exit Function
        End If
    
        If Trim(TxtMes_Lv.Text) = "" Then
            MsgBox "Ingrese Mes...", vbCritical, "Valida Costo Promedio Mensual"
            VALIDA_DATOS = False
            Exit Function
        End If
        
    ElseIf Me.Combo1.ListIndex = 3 Then
        If Trim(TxtAno_Ed.Text) = "" Then
            MsgBox "Ingrese Año...", vbCritical, "Valida Costo Promedio Mensual"
            VALIDA_DATOS = False
            Exit Function
        End If
    
        If Trim(TxtMes_Ed.Text) = "" Then
            MsgBox "Ingrese Mes...", vbCritical, "Valida Costo Promedio Mensual"
            VALIDA_DATOS = False
            Exit Function
        End If
        
    ElseIf Me.Combo1.ListIndex = 4 Then
        If Trim(TxtAno_Ac.Text) = "" Then
            MsgBox "Ingrese Año...", vbCritical, "Valida Costo Promedio Mensual"
            VALIDA_DATOS = False
            Exit Function
        End If
    
        If Trim(TxtMes_Ac.Text) = "" Then
            MsgBox "Ingrese Mes...", vbCritical, "Valida Costo Promedio Mensual"
            VALIDA_DATOS = False
            Exit Function
        End If
    
    End If
    
    If Trim(Combo1.Text) = "" Then
        MsgBox "Seleccione una área...", vbCritical, "Valida Costo Promedio Mensual"
        VALIDA_DATOS = False
        Exit Function
    End If
End Function

Sub CARGA_DATOS()
    If GridEX1.RowCount = 0 Then Exit Sub
    
    If Combo1.ListIndex = 0 Then
        TxtAno.Text = GridEX1.Value(GridEX1.Columns("Ano").Index)
        TxtMes.Text = GridEX1.Value(GridEX1.Columns("Mes").Index)
        TxtCosto_MS.Text = GridEX1.Value(GridEX1.Columns("Costo_Material_Suministro").Index)
        TxtCosto_MOD.Text = GridEX1.Value(GridEX1.Columns("Costo_Mano_Obra_Directa").Index)
        TxtCosto_MOI.Text = GridEX1.Value(GridEX1.Columns("Costo_Mano_Obra_Indirecta").Index)
        TxtCosto_IF.Text = GridEX1.Value(GridEX1.Columns("Costo_Indirecto_Fabricacion").Index)
        TxtCosto_PC.Text = GridEX1.Value(GridEX1.Columns("costo_quimico_indirecto").Index)
    ElseIf Combo1.ListIndex = 1 Then
    
        TxtAno_Ti.Text = GridEX1.Value(GridEX1.Columns("Ano").Index)
        TxtMes_Ti.Text = GridEX1.Value(GridEX1.Columns("Mes").Index)
        
        
        TXT_QUIMICOS_INDIRECTOS_SOLES_TI.Text = GridEX1.Value(GridEX1.Columns("QUIMICOS_INDIRECTOS_SOLES").Index)
        
        TXT_MATERIALES_INDIRECTOS_SOLES_TI.Text = GridEX1.Value(GridEX1.Columns("MATERIALES_INDIRECTOS_SOLES").Index)
        
        TXT_MANO_DE_OBRA_DIRECTA_SOLES_TI.Text = GridEX1.Value(GridEX1.Columns("MANO_DE_OBRA_DIRECTA_SOLES").Index)
        
        TXT_MANO_DE_OBRA_INDIRECTA_SOLES_TI.Text = GridEX1.Value(GridEX1.Columns("MANO_DE_OBRA_INDIRECTA_SOLES").Index)
        
        TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_TI.Text = GridEX1.Value(GridEX1.Columns("COSTOS_INDIRECTOS_DE_FABRICACION_SOLES").Index)
        
    ElseIf Combo1.ListIndex = 2 Then
    
        TxtAno_Lv.Text = GridEX1.Value(GridEX1.Columns("Ano").Index)
        TxtMes_Lv.Text = GridEX1.Value(GridEX1.Columns("Mes").Index)
        
        TXT_MATERIALES_INDIRECTOS_SOLES_LV.Text = GridEX1.Value(GridEX1.Columns("MATERIALES_INDIRECTOS_SOLES").Index)
        TXT_MANO_DE_OBRA_DIRECTA_SOLES_LV.Text = GridEX1.Value(GridEX1.Columns("MANO_DE_OBRA_DIRECTA_SOLES").Index)
        TXT_MANO_DE_OBRA_INDIRECTA_SOLES_LV.Text = GridEX1.Value(GridEX1.Columns("MANO_DE_OBRA_INDIRECTA_SOLES").Index)
        TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_LV.Text = GridEX1.Value(GridEX1.Columns("COSTOS_INDIRECTOS_DE_FABRICACION_SOLES").Index)
        
    ElseIf Combo1.ListIndex = 3 Then
        TxtAno_Ed.Text = GridEX1.Value(GridEX1.Columns("Ano").Index)
        TxtMes_Ed.Text = GridEX1.Value(GridEX1.Columns("Mes").Index)
        
        TXT_MATERIALES_INDIRECTOS_SOLES_ED.Text = GridEX1.Value(GridEX1.Columns("MATERIALES_INDIRECTOS_SOLES").Index)
        
        TXT_MANO_DE_OBRA_DIRECTA_SOLES_ED.Text = GridEX1.Value(GridEX1.Columns("MANO_DE_OBRA_DIRECTA_SOLES").Index)
        
        TXT_MANO_DE_OBRA_INDIRECTA_SOLES_ED.Text = GridEX1.Value(GridEX1.Columns("MANO_DE_OBRA_INDIRECTA_SOLES").Index)
        
        TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_ED.Text = GridEX1.Value(GridEX1.Columns("COSTOS_INDIRECTOS_DE_FABRICACION_SOLES").Index)
        TXT_MATERIALES_DIRECTOS_KG_ED.Text = GridEX1.Value(GridEX1.Columns("MATERIALES_DIRECTOS_KG").Index)
        TXT_MATERIALES_DIRECTOS_PP_ED.Text = GridEX1.Value(GridEX1.Columns("MATERIALES_DIRECTOS_PP").Index)
        TXT_MATERIALES_DIRECTOS_SOLES_ED.Text = GridEX1.Value(GridEX1.Columns("MATERIALES_DIRECTOS_SOLES").Index)
        
    ElseIf Combo1.ListIndex = 4 Then
        TxtAno_Ac.Text = GridEX1.Value(GridEX1.Columns("Ano").Index)
        TxtMes_Ac.Text = GridEX1.Value(GridEX1.Columns("Mes").Index)
        
        TXT_MATERIALES_INDIRECTOS_SOLES_AC.Text = GridEX1.Value(GridEX1.Columns("MATERIALES_INDIRECTOS_SOLES").Index)
        TXT_MANO_DE_OBRA_DIRECTA_SOLES_AC.Text = GridEX1.Value(GridEX1.Columns("MANO_DE_OBRA_DIRECTA_SOLES").Index)
        TXT_MANO_DE_OBRA_INDIRECTA_SOLES_AC.Text = GridEX1.Value(GridEX1.Columns("MANO_DE_OBRA_INDIRECTA_SOLES").Index)
        TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_AC.Text = GridEX1.Value(GridEX1.Columns("COSTOS_INDIRECTOS_DE_FABRICACION_SOLES").Index)
    
    End If
End Sub


Sub MarcaGet(cObjeto As Object)
    cObjeto.SelStart = 0
    cObjeto.SelLength = Len(cObjeto)
End Sub

Private Sub txt_BAno_GotFocus()
    Call MarcaGet(txt_BAno)
End Sub

Private Sub txt_BAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    Else
        Call SoloNumeros(txt_BAno, KeyAscii, True, 0, 4)
    End If
End Sub

Private Sub TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_AC_GotFocus()
Call MarcaGet(TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_AC)
End Sub

Private Sub TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_AC_KeyPress(KeyAscii As Integer)
        Call SoloNumeros(TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_AC, KeyAscii, True, 2, 15)
End Sub

Private Sub TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_ED_GotFocus()
Call MarcaGet(TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_ED)
End Sub

Private Sub TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_ED_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  TXT_MATERIALES_DIRECTOS_KG_ED.SetFocus
Else
  Call SoloNumeros(TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_ED, KeyAscii, True, 2, 15)
End If
End Sub

Private Sub TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_LV_GotFocus()
Call MarcaGet(TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_LV)
End Sub

Private Sub TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_LV_KeyPress(KeyAscii As Integer)
Call SoloNumeros(TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_LV, KeyAscii, True, 2, 15)
End Sub

Private Sub TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_TI_GotFocus()
Call MarcaGet(TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_TI)
End Sub

Private Sub TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_TI_KeyPress(KeyAscii As Integer)
Call SoloNumeros(TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_TI, KeyAscii, True, 2, 15)
End Sub

Private Sub TXT_MANO_DE_OBRA_DIRECTA_SOLES_AC_GotFocus()
Call MarcaGet(TXT_MANO_DE_OBRA_DIRECTA_SOLES_AC)
End Sub

Private Sub TXT_MANO_DE_OBRA_DIRECTA_SOLES_AC_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  TXT_MANO_DE_OBRA_INDIRECTA_SOLES_AC.SetFocus
Else
        Call SoloNumeros(TXT_MANO_DE_OBRA_DIRECTA_SOLES_AC, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TXT_MANO_DE_OBRA_DIRECTA_SOLES_ED_GotFocus()
Call MarcaGet(TXT_MANO_DE_OBRA_DIRECTA_SOLES_ED)
End Sub

Private Sub TXT_MANO_DE_OBRA_DIRECTA_SOLES_ED_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_MANO_DE_OBRA_INDIRECTA_SOLES_ED.SetFocus
    Else
        Call SoloNumeros(TXT_MANO_DE_OBRA_DIRECTA_SOLES_ED, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TXT_MANO_DE_OBRA_DIRECTA_SOLES_LV_GotFocus()
Call MarcaGet(TXT_MANO_DE_OBRA_DIRECTA_SOLES_LV)
End Sub

Private Sub TXT_MANO_DE_OBRA_DIRECTA_SOLES_LV_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_MANO_DE_OBRA_INDIRECTA_SOLES_LV.SetFocus
    Else
        Call SoloNumeros(TXT_MANO_DE_OBRA_DIRECTA_SOLES_LV, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TXT_MANO_DE_OBRA_DIRECTA_SOLES_TI_GotFocus()
Call MarcaGet(TXT_MANO_DE_OBRA_DIRECTA_SOLES_TI)
End Sub

Private Sub TXT_MANO_DE_OBRA_DIRECTA_SOLES_TI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_MANO_DE_OBRA_INDIRECTA_SOLES_TI.SetFocus
    Else
        Call SoloNumeros(TXT_MANO_DE_OBRA_DIRECTA_SOLES_TI, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TXT_MANO_DE_OBRA_INDIRECTA_SOLES_AC_GotFocus()
Call MarcaGet(TXT_MANO_DE_OBRA_INDIRECTA_SOLES_AC)
End Sub

Private Sub TXT_MANO_DE_OBRA_INDIRECTA_SOLES_AC_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_AC.SetFocus
    Else
        Call SoloNumeros(TXT_MANO_DE_OBRA_INDIRECTA_SOLES_AC, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TXT_MANO_DE_OBRA_INDIRECTA_SOLES_ED_GotFocus()
Call MarcaGet(TXT_MANO_DE_OBRA_INDIRECTA_SOLES_ED)
End Sub

Private Sub TXT_MANO_DE_OBRA_INDIRECTA_SOLES_ED_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_ED.SetFocus
    Else
        Call SoloNumeros(TXT_MANO_DE_OBRA_INDIRECTA_SOLES_ED, KeyAscii, True, 2, 15)
    End If
End Sub


Private Sub TXT_MANO_DE_OBRA_INDIRECTA_SOLES_LV_GotFocus()
Call MarcaGet(TXT_MANO_DE_OBRA_INDIRECTA_SOLES_LV)
End Sub

Private Sub TXT_MANO_DE_OBRA_INDIRECTA_SOLES_LV_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_LV.SetFocus
        
    Else
        Call SoloNumeros(TXT_MANO_DE_OBRA_INDIRECTA_SOLES_LV, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TXT_MANO_DE_OBRA_INDIRECTA_SOLES_TI_GotFocus()
Call MarcaGet(TXT_MANO_DE_OBRA_INDIRECTA_SOLES_TI)
End Sub

Private Sub TXT_MANO_DE_OBRA_INDIRECTA_SOLES_TI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_COSTOS_INDIRECTOS_DE_FABRICACION_SOLES_TI.SetFocus
    Else
        Call SoloNumeros(TXT_MANO_DE_OBRA_INDIRECTA_SOLES_TI, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TXT_MATERIALES_DIRECTOS_KG_ED_GotFocus()
Call MarcaGet(TXT_MATERIALES_DIRECTOS_KG_ED)
End Sub

Private Sub TXT_MATERIALES_DIRECTOS_KG_ED_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_MATERIALES_DIRECTOS_PP_ED.SetFocus
    Else
        Call SoloNumeros(TXT_MATERIALES_DIRECTOS_KG_ED, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TXT_MATERIALES_DIRECTOS_PP_ED_GotFocus()
Call MarcaGet(TXT_MATERIALES_DIRECTOS_PP_ED)
End Sub

Private Sub TXT_MATERIALES_DIRECTOS_PP_ED_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_MATERIALES_DIRECTOS_SOLES_ED.SetFocus
    Else
        Call SoloNumeros(TXT_MATERIALES_DIRECTOS_PP_ED, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TXT_MATERIALES_DIRECTOS_SOLES_ED_GotFocus()
Call MarcaGet(TXT_MATERIALES_DIRECTOS_SOLES_ED)
End Sub

Private Sub TXT_MATERIALES_DIRECTOS_SOLES_ED_KeyPress(KeyAscii As Integer)

     Call SoloNumeros(TXT_MATERIALES_DIRECTOS_SOLES_ED, KeyAscii, True, 2, 15)
    
End Sub

Private Sub TXT_MATERIALES_INDIRECTOS_SOLES_AC_GotFocus()
Call MarcaGet(TXT_MATERIALES_INDIRECTOS_SOLES_AC)
End Sub

Private Sub TXT_MATERIALES_INDIRECTOS_SOLES_AC_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_MANO_DE_OBRA_DIRECTA_SOLES_AC.SetFocus
    Else
        Call SoloNumeros(TXT_MATERIALES_INDIRECTOS_SOLES_AC, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TXT_MATERIALES_INDIRECTOS_SOLES_ED_GotFocus()
Call MarcaGet(TXT_MATERIALES_INDIRECTOS_SOLES_ED)
End Sub

Private Sub TXT_MATERIALES_INDIRECTOS_SOLES_ED_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_MANO_DE_OBRA_DIRECTA_SOLES_ED.SetFocus
    Else
        Call SoloNumeros(TXT_MATERIALES_INDIRECTOS_SOLES_ED, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TXT_MATERIALES_INDIRECTOS_SOLES_LV_GotFocus()
Call MarcaGet(TXT_MATERIALES_INDIRECTOS_SOLES_LV)
End Sub

Private Sub TXT_MATERIALES_INDIRECTOS_SOLES_LV_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_MANO_DE_OBRA_DIRECTA_SOLES_LV.SetFocus
        
    Else
        Call SoloNumeros(TXT_MATERIALES_INDIRECTOS_SOLES_LV, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TXT_MATERIALES_INDIRECTOS_SOLES_TI_GotFocus()
Call MarcaGet(TXT_MATERIALES_INDIRECTOS_SOLES_TI)
End Sub

Private Sub TXT_MATERIALES_INDIRECTOS_SOLES_TI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_MANO_DE_OBRA_DIRECTA_SOLES_TI.SetFocus
    Else
        Call SoloNumeros(TXT_MATERIALES_INDIRECTOS_SOLES_TI, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TXT_QUIMICOS_INDIRECTOS_SOLES_TI_GotFocus()
Call MarcaGet(TXT_QUIMICOS_INDIRECTOS_SOLES_TI)
End Sub

Private Sub TXT_QUIMICOS_INDIRECTOS_SOLES_TI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_MATERIALES_INDIRECTOS_SOLES_TI.SetFocus
    Else
        Call SoloNumeros(TXT_QUIMICOS_INDIRECTOS_SOLES_TI, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TxtAno_Ac_GotFocus()
Call MarcaGet(TxtAno_Ac)
End Sub

Private Sub TxtAno_Ac_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtMes_Ac.SetFocus
    Else
        Call SoloNumeros(TxtAno_Ac, KeyAscii, True, 0, 4)
    End If
End Sub

Private Sub TxtAno_Ed_GotFocus()
Call MarcaGet(TxtAno_Ed)
End Sub

Private Sub TxtAno_Ed_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtMes_Ed.SetFocus
    Else
        Call SoloNumeros(TxtAno_Ed, KeyAscii, True, 0, 4)
    End If
End Sub

Private Sub TxtAno_GotFocus()
Call MarcaGet(TxtAno)
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtMes.SetFocus
    Else
        Call SoloNumeros(TxtAno, KeyAscii, True, 0, 4)
    End If
End Sub

Private Sub TxtAno_Lv_GotFocus()
Call MarcaGet(TxtAno_Lv)
End Sub

Private Sub TxtAno_Lv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtMes_Lv.SetFocus
    Else
        Call SoloNumeros(TxtAno_Lv, KeyAscii, True, 0, 4)
    End If
End Sub

Private Sub TxtAno_Ti_GotFocus()
Call MarcaGet(TxtAno_Ti)
End Sub

Private Sub TxtAno_Ti_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtMes_Ti.SetFocus
    Else
        Call SoloNumeros(TxtAno_Ti, KeyAscii, True, 0, 4)
    End If
End Sub

Private Sub TxtMes_Ac_GotFocus()
Call MarcaGet(TxtMes_Ac)
End Sub

Private Sub TxtMes_Ac_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_MATERIALES_INDIRECTOS_SOLES_AC.SetFocus
    Else
        Call SoloNumeros(TxtMes_Ac, KeyAscii, True, 0, 2)
    End If
End Sub

Private Sub TxtMes_Ed_GotFocus()
Call MarcaGet(TxtMes_Ed)
End Sub

Private Sub TxtMes_Ed_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_MATERIALES_INDIRECTOS_SOLES_ED.SetFocus
    Else
        Call SoloNumeros(TxtMes_Ed, KeyAscii, True, 0, 2)
    End If
End Sub

Private Sub TxtMes_GotFocus()
Call MarcaGet(TxtMes)
End Sub

Private Sub txtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtCosto_MS.SetFocus
    Else
        Call SoloNumeros(TxtMes, KeyAscii, True, 0, 2)
    End If
End Sub
Private Sub TxtCosto_MS_GotFocus()
    Call MarcaGet(TxtCosto_MS)
End Sub

Private Sub TxtCosto_MS_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtCosto_MOD.SetFocus
    Else
        Call SoloNumeros(TxtCosto_MS, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TxtCosto_MOD_GotFocus()
    Call MarcaGet(TxtCosto_MOD)
End Sub

Private Sub TxtCosto_MOD_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtCosto_MOI.SetFocus
    Else
        Call SoloNumeros(TxtCosto_MOD, KeyAscii, True, 2, 15)
    End If
End Sub
Private Sub TxtCosto_MOI_GotFocus()
    Call MarcaGet(TxtCosto_MOI)
End Sub

Private Sub TxtCosto_MOI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtCosto_IF.SetFocus
    Else
        Call SoloNumeros(TxtCosto_MOI, KeyAscii, True, 2, 15)
    End If
End Sub
Private Sub TxtCosto_IF_GotFocus()
    Call MarcaGet(TxtCosto_IF)
End Sub

Private Sub TxtCosto_IF_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtCosto_PC.SetFocus
    Else
        Call SoloNumeros(TxtCosto_IF, KeyAscii, True, 2, 15)
    End If
End Sub

Private Sub TxtCosto_PC_GotFocus()
    Call MarcaGet(TxtCosto_PC)
End Sub

Private Sub TxtCosto_PC_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt3.SetFocus
    Else
        Call SoloNumeros(TxtCosto_PC, KeyAscii, True, 2, 15)
    End If

End Sub

Sub Informa(ByVal Mens As String, Optional ByVal amensaje As clsMessages)
If Mens <> "" Then
    Dim rpta As Byte
    rpta = MsgBox(Mens, vbInformation, "Informa")
    Exit Sub
End If
Dim amess(4)
LoadMessage amess, amensaje.Codigo
amensaje.ShowMesage (iLanguage)
End Sub

Private Sub TxtMes_Lv_GotFocus()
Call MarcaGet(TxtMes_Lv)
End Sub

Private Sub TxtMes_Lv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_MATERIALES_INDIRECTOS_SOLES_LV.SetFocus
    Else
        Call SoloNumeros(TxtMes_Lv, KeyAscii, True, 0, 2)
    End If
End Sub

Private Sub TxtMes_Ti_GotFocus()
Call MarcaGet(TxtMes_Ti)
End Sub

Private Sub TxtMes_Ti_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TXT_QUIMICOS_INDIRECTOS_SOLES_TI.SetFocus
    Else
        Call SoloNumeros(TxtMes_Ti, KeyAscii, True, 0, 2)
    End If
End Sub
