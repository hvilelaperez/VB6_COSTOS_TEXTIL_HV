VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmComp_Transf_Almac_26_30 
   Caption         =   "Comparación de Transferencia"
   ClientHeight    =   6945
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7230
   LinkTopic       =   "Form1"
   ScaleHeight     =   6945
   ScaleWidth      =   7230
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2400
      TabIndex        =   6
      Top             =   6360
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~IMPRIMIR~True~True~&Imprimir~0~0~1~~0~False~False~&Imprimir~~1~0~SALIR~True~True~&Salir~1~0~3~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4935
      Left            =   240
      TabIndex        =   5
      Top             =   1200
      Width           =   6735
      _ExtentX        =   11880
      _ExtentY        =   8705
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmComp_Transf_Almac_26_30.frx":0000
      Column(2)       =   "FrmComp_Transf_Almac_26_30.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmComp_Transf_Almac_26_30.frx":016C
      FormatStyle(2)  =   "FrmComp_Transf_Almac_26_30.frx":02A4
      FormatStyle(3)  =   "FrmComp_Transf_Almac_26_30.frx":0354
      FormatStyle(4)  =   "FrmComp_Transf_Almac_26_30.frx":0408
      FormatStyle(5)  =   "FrmComp_Transf_Almac_26_30.frx":04E0
      FormatStyle(6)  =   "FrmComp_Transf_Almac_26_30.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmComp_Transf_Almac_26_30.frx":0678
   End
   Begin VB.CommandButton CmdBuscar 
      Caption         =   "Buscar"
      Height          =   495
      Left            =   5880
      TabIndex        =   4
      Top             =   600
      Width           =   1095
   End
   Begin VB.TextBox TxtMes 
      Height          =   285
      Left            =   3480
      TabIndex        =   3
      Top             =   720
      Width           =   855
   End
   Begin VB.TextBox TxtAnio 
      Height          =   285
      Left            =   840
      TabIndex        =   0
      Top             =   720
      Width           =   855
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Caption         =   "Comparación de Transferencia Almacén 26 - 30"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   720
      TabIndex        =   7
      Top             =   120
      Width           =   5535
   End
   Begin VB.Label Label2 
      Caption         =   "Mes : "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2880
      TabIndex        =   2
      Top             =   720
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "Año : "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   720
      Width           =   495
   End
End
Attribute VB_Name = "FrmComp_Transf_Almac_26_30"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub cargar()
    Dim strSQL As String
    
    TxtMes.Text = Format(TxtMes.Text, "00")
    strSQL = "COSTOS_REVISA_TRANSFERENCIA_FIBRA_26_30 '" & TxtAnio & "','" & TxtMes.Text & "'"
    
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

End Sub

Private Sub CmdBuscar_Click()
    cargar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Reporte()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    
    TxtMes.Text = Format(TxtMes.Text, "00")
    strSQL = "COSTOS_REVISA_TRANSFERENCIA_FIBRA_26_30 '" & TxtAnio & "','" & TxtMes.Text & "'"

    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptCOSTOS_REVISA_TRANSFERENCIA_FIBRA_26_30.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    
    
    oo.Run "reporte", sRutaLogo, oRs, "AÑO : " & TxtAnio & "   MES : " & Fecha(TxtMes) & ""
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub TxtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then TxtMes.SetFocus
    Call SoloNumeros(TxtAnio, KeyAscii, False, 0, 4)
    
End Sub


Private Sub TxtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then TxtMes.Text = Format(TxtMes.Text, "00"): CmdBuscar.SetFocus
    Call SoloNumeros(TxtMes, KeyAscii, False, 0, 2)
End Sub
