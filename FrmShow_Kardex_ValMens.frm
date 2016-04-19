VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmShow_Kardex_ValMens 
   Caption         =   "Kardex Valorizado Mensual"
   ClientHeight    =   2430
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4245
   LinkTopic       =   "Form1"
   ScaleHeight     =   2430
   ScaleWidth      =   4245
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   2415
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   4200
      Begin VB.ComboBox CmbAlmacen 
         Height          =   315
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   240
         Width           =   2475
      End
      Begin VB.Frame fraItem 
         Height          =   645
         Left            =   300
         TabIndex        =   1
         Top             =   600
         Width           =   3600
         Begin MSComCtl2.DTPicker DtDesde 
            Height          =   315
            Left            =   840
            TabIndex        =   2
            Top             =   240
            Width           =   1830
            _ExtentX        =   3228
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "yyyy MMM"
            Format          =   58851331
            CurrentDate     =   37273
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Desde:"
            Height          =   195
            Index           =   0
            Left            =   150
            TabIndex        =   3
            Top             =   240
            Width           =   510
         End
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   525
         Left            =   480
         TabIndex        =   5
         Top             =   1560
         Width           =   3120
         _ExtentX        =   5503
         _ExtentY        =   926
         Custom          =   $"FrmShow_Kardex_ValMens.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1500
         ControlHeigth   =   500
         ControlSeparator=   80
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         Height          =   195
         Index           =   2
         Left            =   330
         TabIndex        =   6
         Top             =   285
         Width           =   660
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3960
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmShow_Kardex_ValMens"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rstAux As ADODB.Recordset
Dim strSQL As String
Dim bFillingAlm As Boolean

Private Sub Form_Load()
    DtDesde.Value = Date
    FillAlmacen
End Sub

Private Sub CmbAlmacen_Click()
    If bFillingAlm Then Exit Sub
    
    strSQL = "Cod_Almacen = '" & Left(CmbAlmacen, 2) & "'"
    
'    If Left(CmbAlmacen, 2) <> "01" Then
'        FraAvios.Visible = False
'    Else
'        FraAvios.Visible = True
'    End If
'    With rstAux
'        If .RecordCount > 0 Then .MoveFirst
'        .Find strSQL
'        If Not .EOF Then
'            If Len(!FecCierre) = 10 Then DtDesde = !FecCierre
'        End If
'    End With
End Sub

Private Sub FillAlmacen()
On Error GoTo Fin
    bFillingAlm = True
    strSQL = "SELECT Cod_Almacen, Nom_Almacen FROM tx_almacen ORDER BY cod_almacen"
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then .MoveFirst
    CmbAlmacen.Clear
    Do Until .EOF
        CmbAlmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
        .MoveNext
    Loop
    End With
    bFillingAlm = False
    If CmbAlmacen.ListCount > 0 Then CmbAlmacen.ListIndex = 0
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cargar Almacenes"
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
Dim Adors As New ADODB.Recordset
Dim uu As Object
Dim vAlmacen As String
Dim vAno As String
Dim vMes As String
Dim sEmpresa As String
On Error GoTo Fall
    
vAlmacen = Left(Me.CmbAlmacen.Text, 2)
vAno = Format(Me.DtDesde, "yyyy")
vMes = Format(Me.DtDesde, "MM")

Set uu = CreateObject("excel.application")
strSQL = "SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
sEmpresa = DevuelveCampo(strSQL, cCONNECT)
If vAlmacen = "25" Then
    strSQL = "costos_kardex_detallado_almacen_tela_cruda_tinto '" & vAlmacen & "','" & vAno & "','" & vMes & "'"
    Set Adors = CargarRecordSetDesconectado(strSQL, cCONNECT)
    uu.workbooks.Open vRuta & "\RptKardexValorMensual_TC.XLT"
ElseIf vAlmacen = "38" Then
    strSQL = "costos_kardex_detallado_almacen_tela_acabada_tinto '" & vAlmacen & "','" & vAno & "','" & vMes & "'"
    Set Adors = CargarRecordSetDesconectado(strSQL, cCONNECT)
    uu.workbooks.Open vRuta & "\RptKardexValorMensual_TA.XLT"
End If
uu.Visible = True
uu.displayAlerts = False
uu.run "Reporte", sEmpresa, Adors, Mid(Me.CmbAlmacen.Text, 4, 50), vAno & "-" & vMes
Set Adors = Nothing
Set uu = Nothing
Exit Sub
Fall:
    Set Adors = Nothing
    Set uu = Nothing
    errores err.Description
End Sub
