VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmDetEnv_RecServHil 
   Caption         =   "Detalle Envío Recepción"
   ClientHeight    =   2790
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   2790
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtOrigen 
      Height          =   285
      Left            =   1320
      TabIndex        =   3
      Top             =   1560
      Width           =   3135
   End
   Begin VB.TextBox TxtCodOrigen 
      Height          =   285
      Left            =   840
      MaxLength       =   1
      TabIndex        =   2
      Top             =   1560
      Width           =   495
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   300
      Left            =   840
      TabIndex        =   0
      Top             =   960
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   529
      _Version        =   393216
      Format          =   58654721
      CurrentDate     =   40827
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1080
      TabIndex        =   4
      Top             =   2160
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
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   300
      Left            =   3000
      TabIndex        =   1
      Top             =   960
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   529
      _Version        =   393216
      Format          =   58654721
      CurrentDate     =   40827
   End
   Begin VB.Label Label4 
      Caption         =   "Origen"
      Height          =   255
      Left            =   240
      TabIndex        =   8
      Top             =   1560
      Width           =   615
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   4200
      Top             =   1680
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Caption         =   "Detalle Envio Recepción Servicios de Hilatura"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   720
      TabIndex        =   7
      Top             =   120
      Width           =   3495
   End
   Begin VB.Label Label2 
      Caption         =   "Hasta"
      Height          =   255
      Left            =   2400
      TabIndex        =   6
      Top             =   1020
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "Desde"
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   1020
      Width           =   615
   End
End
Attribute VB_Name = "FrmDetEnv_RecServHil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public codigo As String
Public descripcion  As String



Private Sub DTPicker1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = "13" Then
        DTPicker2.SetFocus
    End If
End Sub



Private Sub DTPicker2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = "13" Then
        TxtCodOrigen.SetFocus
    End If
End Sub

Private Sub Form_Load()
DTPicker1.Value = Date
DTPicker2.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
            Reporte
       
    Case "SALIR"
            Unload Me
End Select
End Sub

Public Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String


rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
  
If Trim(TxtCodOrigen.Text) = "" Then
    strSQL = " EXEC costos_detalle_movimientos_servicios_hilatura '" & DTPicker1.Value & "','" & DTPicker2.Value & "',''"
Else
    strSQL = " EXEC costos_detalle_movimientos_servicios_hilatura '" & DTPicker1.Value & "','" & DTPicker2.Value & "','" & TxtCodOrigen.Text & "'"
End If


Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\RptDetalleEnvio_RecepServHilatura.XLT"
    oo.Visible = True
    oo.displayalerts = False
    oo.Run "Reporte", Adors1, rutaLogo, DTPicker1.Value, DTPicker2.Value
Set oo = Nothing
 
Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub



Private Sub TxtCodOrigen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call BuscaOrigen(1)
End Sub

Private Sub TxtOrigen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call BuscaOrigen(2)
End Sub

Private Sub BuscaOrigen(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    Select Case Opcion
        Case 1: strSQL = "SELECT Cod_origen, descripcion FROM HI_ORIGEN_HILADO where Cod_ORIGEN like '%" & TxtCodOrigen & "%'"
        Case 2:  strSQL = "SELECT Cod_origen, descripcion FROM HI_ORIGEN_HILADO where descripcion like '%" & TxtOrigen & "%'"
    End Select
    
    TxtCodOrigen = "": TxtOrigen = ""
    With frmBusqGeneral3
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar Origen"
        .Cargar_Datos
        codigo = "": descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("Cod_origen").Index)
            descripcion = .DGridLista.Value(.DGridLista.Columns("descripcion").Index)
        End If
        
        If codigo <> "" Then
            TxtCodOrigen = RTrim(codigo)
            TxtOrigen = RTrim(descripcion)
        End If
    End With
    '''txtPOrcentaje.SetFocus
    FunctButt1.SetFocus
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub



