VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRepSalValHiTen 
   Caption         =   "Reporte Mensual Salidas Valorizadas Hilo Teñido"
   ClientHeight    =   1695
   ClientLeft      =   1575
   ClientTop       =   1035
   ClientWidth     =   5130
   LinkTopic       =   "Form1"
   ScaleHeight     =   1695
   ScaleWidth      =   5130
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1200
      TabIndex        =   2
      Top             =   1080
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmRepSalValHiTen.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   5055
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   120
         Width           =   3615
      End
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   1320
         TabIndex        =   1
         Top             =   480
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
         Format          =   16515075
         CurrentDate     =   37987
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         Height          =   195
         Index           =   2
         Left            =   240
         TabIndex        =   5
         Top             =   195
         Width           =   660
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Mes/Año :"
         Height          =   195
         Left            =   240
         TabIndex        =   4
         Top             =   600
         Width           =   750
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
Attribute VB_Name = "FrmRepSalValHiTen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub Form_Load()
  DTAnoMes.Value = Date
  FillAlmacen
End Sub

Private Sub FillAlmacen()
Dim rstAux As ADODB.Recordset, strSQL As String
    
    strSQL = "TH_MUESTRA_ALMACENES_TINTO_TEÑIDO"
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

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Reporte()
Dim oo As Object, lvSql As String, Rs As New ADODB.Recordset
Dim sEmpresa As String
On Error GoTo errReporte
    
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")
    
    strSQL = "costos_reporta_salidas_valorizadas_almacen_hilo_tenido '" & Mid(Me.cboAlmacen.Text, 1, 2) & "','" & Format(DTAnoMes.Value, "YYYY") & "','" & Format(DTAnoMes.Value, "MM") & "'"
    
    Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    If Rs.BOF Or Rs.EOF Then
      MsgBox "No hay Registro ha imprimir", vbInformation, "AVISO"
      Exit Sub
    End If
    
    oo.Workbooks.Open vRuta & "\rptListSalValHilados.XLT"

    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Rs, "ALMACEN " & Mid(Me.cboAlmacen.Text, 3) & "   " & Format(DTAnoMes.Value, "MM") & " - " & Format(DTAnoMes.Value, "YYYY"), sEmpresa
    Set oo = Nothing
    Exit Sub
errReporte:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
Exit Sub
End Sub
