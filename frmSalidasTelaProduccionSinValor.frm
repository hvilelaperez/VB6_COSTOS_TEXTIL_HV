VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmSalidasTelaProduccionSinValor 
   Caption         =   "Salidas Tela a Producción sin Valor"
   ClientHeight    =   2685
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6660
   LinkTopic       =   "Form1"
   ScaleHeight     =   2685
   ScaleWidth      =   6660
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboAlmacen 
      Height          =   315
      Left            =   2265
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   555
      Width           =   3330
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2235
      TabIndex        =   3
      Top             =   1710
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~IMPRIMIR~True~True~&Imprimir~0~0~1~~0~False~False~&Imprimir~~1~0~CANCELAR~True~True~&Cancelar~1~0~3~~0~False~False~&Cancelar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MSComCtl2.DTPicker dtpAnoMes 
      Height          =   285
      Left            =   2280
      TabIndex        =   4
      Top             =   1035
      Width           =   1365
      _ExtentX        =   2408
      _ExtentY        =   503
      _Version        =   393216
      CustomFormat    =   "MMM yyyy"
      Format          =   62193667
      CurrentDate     =   39146
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   330
      Top             =   1905
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label2 
      Caption         =   "Fecha"
      Height          =   300
      Left            =   990
      TabIndex        =   2
      Top             =   1080
      Width           =   885
   End
   Begin VB.Label Label1 
      Caption         =   "Almacen"
      Height          =   210
      Left            =   1005
      TabIndex        =   1
      Top             =   615
      Width           =   1155
   End
End
Attribute VB_Name = "frmSalidasTelaProduccionSinValor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    dtpAnoMes = Date
   ' cboTipoCierre.ListIndex = 0
    FillAlmacen
End Sub


Private Sub FillAlmacen()
On Error GoTo Fin
    bFillingAlm = True
    'strSQL = "SELECT Cod_Almacen, Nom_Almacen, '28/' + ISNULL(Mes_Cierre " & _
             "+ '/' + Ano_Cierre, '') FecCierre, Tip_Item, Tip_Presentacion " & _
             "FROM LG_ALMACEN WHERE Tip_Item IN('I', 'H', 'T')"
    Strsql = "TI_MUESTRA_ALMACENES_PARA_CIERRE"
    Set rstAux = CargarRecordSetDesconectado(Strsql, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then .MoveFirst
    cboAlmacen.Clear
    Do Until .EOF
        cboAlmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
        .MoveNext
    Loop
    End With
    bFillingAlm = False
    If cboAlmacen.ListCount > 0 Then cboAlmacen.ListIndex = 0
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cargar Almacenes"
End Sub

 

'strSQL = "Ventas_Emision_Registro_Mensual '" & Year(dtpAnoMes) & "','" & Format(Month(dtpAnoMes), "00") & "','" & origen & "'"
 




Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "CANCELAR"
            Unload Me
        
    End Select
End Sub

Sub Reporte()
Dim Strsql As String
 
On Error GoTo Errox
 
Dim oo As Object
Dim Ruta As String
Ruta = ""

Ruta = vRuta & "\RptSalidasTelaProduccionSinValor.XLT"
Strsql = " exec  costos_encuentra_salidas_tela_por_np_sin_valor '" & Left(cboAlmacen, 2) & "', '" & Year(dtpAnoMes) & "','" & Format(Month(dtpAnoMes), "00") & "'"
Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "reporte", Strsql, Trim(cboAlmacen.Text), cCONNECT
Set oo = Nothing
Exit Sub

Errox:
    ErrorHandler err, "Reporte"

End Sub
