VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmDetalleMensualAviosXArea 
   Caption         =   "Reporte Detalle Mensual - Avios por Area"
   ClientHeight    =   2190
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6060
   LinkTopic       =   "Form1"
   ScaleHeight     =   2190
   ScaleWidth      =   6060
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1455
      Left            =   240
      TabIndex        =   6
      Top             =   0
      Visible         =   0   'False
      Width           =   5295
      Begin VB.TextBox txtCod_CC 
         Height          =   285
         Left            =   1080
         TabIndex        =   8
         Top             =   360
         Width           =   750
      End
      Begin VB.TextBox txtDes_CC 
         Height          =   285
         Left            =   1845
         TabIndex        =   7
         Top             =   360
         Width           =   3270
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   1080
         TabIndex        =   10
         Top             =   720
         Width           =   3735
         _ExtentX        =   6588
         _ExtentY        =   900
         Custom          =   $"FrmDetalleMensualAviosXArea.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label2 
         Caption         =   "Centro de Costos:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   120
         TabIndex        =   9
         Top             =   270
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   233
      TabIndex        =   1
      Top             =   0
      Width           =   5175
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   3120
         TabIndex        =   0
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   1560
         TabIndex        =   3
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año: "
         Height          =   195
         Left            =   1080
         TabIndex        =   5
         Top             =   600
         Width           =   375
      End
      Begin VB.Label Label3 
         Caption         =   "Mes: "
         Height          =   255
         Left            =   2640
         TabIndex        =   4
         Top             =   600
         Width           =   375
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   360
      TabIndex        =   2
      Top             =   1560
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   900
      Custom          =   $"FrmDetalleMensualAviosXArea.frx":00EC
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
      Top             =   1560
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmDetalleMensualAviosXArea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Codigo As String
Public Descripcion As String
Dim strSQL As String
Dim rstAux As ADODB.Recordset

Private Sub Form_Load()
txtAno.Text = Format(Date, "yyyy")
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        If Trim(txtAno.Text) = "" Or Trim(txtmes.Text) = "" Then
            MsgBox "Debe de ingresar el año y el mes"
            Exit Sub
        End If
            Reporte
       
    Case "DETALLE"
        If Trim(txtAno.Text) = "" Or Trim(txtmes.Text) = "" Then
            MsgBox "Debe de ingresar el año y el mes"
            Exit Sub
        End If
            Frame2.Visible = True
            txtCod_CC.Text = ""
            txtDes_CC.Text = ""
            txtCod_CC.SetFocus
            
    Case "IMPAGUJA"
        If Trim(txtAno.Text) = "" Or Trim(txtmes.Text) = "" Then
            MsgBox "Debe de ingresar el año y el mes"
            Exit Sub
        End If
            ReporteAgujas
        
    Case "SALIR"
        Unload Me
End Select
End Sub

 Public Sub REPORTE_DETALLE()
     On Error GoTo ErrorImpresion
     Dim oo As Object
     Dim sOpcion As String
    Dim Adors1 As New ADODB.Recordset
    Dim rutaLogo As String
    Dim varCod_Fabrica As String
    
    rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
      
    strSQL = " EXEC COSTOS_MUESTRA_DETALLE_MOVISTKITEM_Ano_Mes_TipoMov_CenCost '01','" & txtAno.Text & "','" & txtmes.Text & "','" & txtCod_CC.Text & "'"
    
    Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Set oo = CreateObject("Excel.Application")
        oo.Workbooks.Open vRuta & "\RptDetalleMensualAviosXArea_CC.XLT"
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "Reporte", Adors1, rutaLogo, txtAno & " / " & txtmes, txtDes_CC.Text
    Set oo = Nothing
     
    Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

 Public Sub Reporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 Dim sOpcion As String
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
Dim varCod_Fabrica As String

rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
  
strSQL = " EXEC costos_detalle_centros_costos_avios_area_mensual '01','" & txtAno.Text & "','" & txtmes.Text & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\RptDetalleMensualAviosXArea.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAno, txtmes
Set oo = Nothing
 
Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub


Public Sub ReporteAgujas()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim sOpcion As String
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
Dim varCod_Fabrica As String

rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
  
strSQL = " EXEC costos_detalle_centros_costos_avios_area_mensual '01','" & txtAno.Text & "','" & txtmes.Text & "','1','AG'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\RptDetalleMensualAviosXAreaDet.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAno, txtmes
Set oo = Nothing
 
Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub


Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        REPORTE_DETALLE
        Frame2.Visible = False
    
    Case "IMPAGUJADET"
        REPORTE_DETALLE_AGUJAS
        Frame2.Visible = False
        
    Case "SALIR"
        Frame2.Visible = False
End Select
End Sub


Public Sub BuscaCC()
On Error GoTo Fin
    
    strSQL = "tg_muestra_centros_costos_manufactura "
    txtCod_CC = Trim(txtCod_CC)
    txtDes_CC = Trim(txtDes_CC)
    
    txtCod_CC = ""
    txtDes_CC = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        .DGridLista.Columns("codigo").Width = 1000
        .DGridLista.Columns("Descripcion").Width = 5000
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount >= 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            txtCod_CC = Trim(rstAux!Codigo)
            txtDes_CC = Trim(rstAux!Descripcion)
        End If
  
            
        End With
    Unload frmBusqGeneral
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
    On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    
    MsgBox err.Description, vbCritical + vbOKOnly, _
    "Busqueda de CC "
End Sub


Private Sub txtCod_CC_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaCC
        FunctButt2.SetFocus
       End If

End Sub

Private Sub txtMes_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
   FunctButt1.SetFocus
 End If

End Sub


 Public Sub REPORTE_DETALLE_AGUJAS()
     On Error GoTo ErrorImpresion
     Dim oo As Object
     Dim sOpcion As String
    Dim Adors1 As New ADODB.Recordset
    Dim rutaLogo As String
    Dim varCod_Fabrica As String
    
    rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
      
    strSQL = " EXEC COSTOS_MUESTRA_DETALLE_MOVISTKITEM_Ano_Mes_TipoMov_CenCost '01','" & txtAno.Text & "','" & txtmes.Text & "','" & txtCod_CC.Text & "','AG'"
    
    Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Set oo = CreateObject("Excel.Application")
        oo.Workbooks.Open vRuta & "\RptDetalleMensualAviosXArea_CC_Det.XLT"
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "Reporte", Adors1, rutaLogo, txtAno & " / " & txtmes, txtDes_CC.Text
    Set oo = Nothing
     
    Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

