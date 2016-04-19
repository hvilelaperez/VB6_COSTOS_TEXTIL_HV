VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmConsistencias_MO_Servicios 
   Caption         =   "Consistencias Confecciones - MO / Servicios"
   ClientHeight    =   3495
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6900
   LinkTopic       =   "Form1"
   ScaleHeight     =   3495
   ScaleWidth      =   6900
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2070
      TabIndex        =   5
      Top             =   2835
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~IMPRIMIR~True~True~&Imprimir~0~0~1~~0~False~False~&Imprimir~~1~0~SALIR~True~True~&Salir~0~0~2~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   2625
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6825
      Begin VB.OptionButton OptGuias 
         Caption         =   "Guias Confección valorizadas con Facturas  otro mes"
         Height          =   570
         Left            =   1560
         TabIndex        =   6
         Top             =   1755
         Width           =   4635
      End
      Begin VB.OptionButton OptServicio 
         Caption         =   "Servicios de Confeccion"
         Height          =   255
         Left            =   1560
         TabIndex        =   4
         Top             =   1455
         Width           =   2055
      End
      Begin VB.OptionButton OptMO 
         Caption         =   "Mano de Obra"
         Height          =   255
         Left            =   1545
         TabIndex        =   3
         Top             =   1080
         Value           =   -1  'True
         Width           =   1455
      End
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   2895
         TabIndex        =   1
         Top             =   315
         Width           =   2010
         _ExtentX        =   3545
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "MM / yyyy"
         Format          =   23855107
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Mes/Año :"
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
         Left            =   1590
         TabIndex        =   2
         Top             =   405
         Width           =   900
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   1440
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmConsistencias_MO_Servicios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub Form_Load()
DTAnoMes.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Reporte()
Dim oo As Object, lvSql As String
On Error GoTo errReporte

vRuta = App.Path
Set oo = CreateObject("excel.application")
If Me.OptMO Then
    strSQL = "costos_muestra_facts_cotton_bel_mano_obra_confecciones '" & Format(DTAnoMes.Value, "YYYY") & "','" & Format(DTAnoMes.Value, "MM") & "'"
    oo.Workbooks.Open vRuta & "\RptFacturasCottonBel.XLT"
End If

If Me.OptServicio Then
    strSQL = "costos_muestra_valorizado_almacenes_servicios_confeccion '" & Format(DTAnoMes.Value, "YYYY") & "','" & Format(DTAnoMes.Value, "MM") & "'"
    oo.Workbooks.Open vRuta & "\RptFacturasServicioConfec.XLT"
End If

If Me.OptGuias Then
    strSQL = "Costos_Encuentra_Guias_Asigndas_Meses_Distintas_Confecciones '" & Format(DTAnoMes.Value, "YYYY") & "','" & Format(DTAnoMes.Value, "MM") & "'"
    oo.Workbooks.Open vRuta & "\RptGuiasConfeccionValorizadoFacturasOtrosMes.XLT"
End If


    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", strSQL, cCONNECT, Format(DTAnoMes.Value, "MM") & "/" & Format(DTAnoMes.Value, "YYYY")
    Set oo = Nothing
    Exit Sub
errReporte:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
Exit Sub
End Sub
