VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmCostoServicioPostTenidoAnoMes 
   Caption         =   "Servicios Post- Teñido Ano Mes"
   ClientHeight    =   2295
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6420
   LinkTopic       =   "Form1"
   ScaleHeight     =   2295
   ScaleWidth      =   6420
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   60
      TabIndex        =   0
      Top             =   180
      Width           =   6255
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   360
         Width           =   4095
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   2160
         TabIndex        =   2
         Top             =   840
         Width           =   855
      End
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   3600
         MaxLength       =   2
         TabIndex        =   1
         Top             =   840
         Width           =   615
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         Height          =   195
         Index           =   2
         Left            =   600
         TabIndex        =   6
         Top             =   405
         Width           =   660
      End
      Begin VB.Label Label2 
         Caption         =   "Ano :"
         Height          =   255
         Left            =   1440
         TabIndex        =   5
         Top             =   840
         Width           =   735
      End
      Begin VB.Label Label3 
         Caption         =   "Mes:"
         Height          =   255
         Left            =   3120
         TabIndex        =   4
         Top             =   840
         Width           =   495
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   2100
      TabIndex        =   7
      Top             =   1680
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmCostoServicioPostTenidoAnoMes.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   510
      Top             =   1650
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmCostoServicioPostTenidoAnoMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboAlmacen_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then SendKeys "{TAB}"
    SelectionText Me.txtAno
End Sub
Private Sub FillAlmacen()
Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT Cod_Almacen, Nom_Almacen FROM TX_ALMACEN " & _
             "WHERE  Tip_Item = 'T' " & _
             "AND    Tip_Presentacion = 'C' " & _
             "AND    ISNULL(Flg_Pre_Tenido, 'N') = 'N'"
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    cboAlmacen.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            cboAlmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
            .MoveNext
        Loop
        .Close
    End With
    If cboAlmacen.ListCount > 0 Then cboAlmacen.ListIndex = 0
    Set rstAux = Nothing
End Sub

Private Sub Form_Load()
    FillAlmacen
    Me.txtAno = Year(Date)
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "SALIR"
        Unload Me
End Select
End Sub

Sub Reporte()

Dim rs As New ADODB.Recordset
Dim oo As Object
Dim dEmpresa As String
On Error GoTo ErrorImpresion

    dEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptServicioPostTejidoAnoMes.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", cboAlmacen, txtAno, txtMes, cCONNECT, dEmpresa
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        Me.txtMes.SetFocus
        SelectionText Me.txtMes
End If
End Sub

Private Sub txtMes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        txtMes = Format(Me.txtMes, "00")
        Me.FunctButt3.SetFocus
End If
End Sub


