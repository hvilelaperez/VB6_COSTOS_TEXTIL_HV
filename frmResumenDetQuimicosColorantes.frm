VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmResumenDetQuimicosColorantes 
   Caption         =   "Detalle Mensual Quimicos y Colorantes"
   ClientHeight    =   2970
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6480
   LinkTopic       =   "Form1"
   ScaleHeight     =   2970
   ScaleWidth      =   6480
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1455
      Left            =   480
      TabIndex        =   7
      Top             =   720
      Visible         =   0   'False
      Width           =   5535
      Begin VB.TextBox txtDes_CC 
         Height          =   285
         Left            =   1845
         TabIndex        =   9
         Top             =   360
         Width           =   3270
      End
      Begin VB.TextBox txtCod_CC 
         Height          =   285
         Left            =   1080
         TabIndex        =   8
         Top             =   360
         Width           =   750
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   1560
         TabIndex        =   10
         Top             =   720
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmResumenDetQuimicosColorantes.frx":0000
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
         TabIndex        =   11
         Top             =   270
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   600
      TabIndex        =   2
      Top             =   840
      Width           =   5295
      Begin VB.TextBox txtmes 
         Height          =   330
         Left            =   3360
         MaxLength       =   2
         TabIndex        =   1
         Top             =   360
         Width           =   735
      End
      Begin VB.TextBox txtAno 
         Height          =   330
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   0
         Top             =   360
         Width           =   690
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Mes :"
         Height          =   195
         Left            =   2640
         TabIndex        =   5
         Top             =   435
         Width           =   390
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   1200
         TabIndex        =   4
         Top             =   435
         Width           =   330
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1440
      TabIndex        =   3
      Top             =   2280
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmResumenDetQuimicosColorantes.frx":0090
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label1 
      Caption         =   "Detalle Mensual de Quimicos y Colorantes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   720
      TabIndex        =   6
      Top             =   240
      Width           =   5175
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   480
      Top             =   2280
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmResumenDetQuimicosColorantes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Codigo As String
Public Descripcion As String
Dim strSQL As String
Dim rstAux As ADODB.Recordset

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
        
    Case "SALIR"
        Unload Me
End Select
End Sub


Sub Reporte()

Dim oo As Object
Dim sRuta_Logo As String
 
Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\RptDetalleMensualQuimicosColorantes.XLT"
oo.Visible = True
oo.DisplayAlerts = False

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)


strSQL = "costos_detalle_centros_costos_qyc_area_mensual '51','" & txtAno.Text & "','" & txtmes.Text & "'"
oo.Visible = True
oo.DisplayAlerts = False
oo.Run "reporte", strSQL, cCONNECT, rutaLogo, txtAno.Text, txtmes.Text

Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub



Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        REPORTE_DETALLE
        Frame2.Visible = False
       
    Case "SALIR"
        Frame2.Visible = False
End Select

End Sub


Public Sub REPORTE_DETALLE()
    
    If txtCod_CC.Text = "" Then
         MsgBox "Debe ingresar el Centro de Costo"
            Exit Sub
    End If

     On Error GoTo ErrorImpresion
     Dim oo As Object
     Dim sOpcion As String
    Dim Adors1 As New ADODB.Recordset
    Dim rutaLogo As String
    Dim varCod_Fabrica As String
    
    rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
      
    strSQL = " EXEC COSTOS_MUESTRA_DETALLE_MOVISTKITEM_Ano_Mes_TipoMov_CenCost '51','" & txtAno.Text & "','" & txtmes.Text & "','" & txtCod_CC.Text & "'"
    
    Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    Set oo = CreateObject("Excel.Application")
        oo.Workbooks.Open vRuta & "\RptDetalleMensualQuimicosColorantesxCentroCosto.XLT"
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

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtmes.SetFocus
    End If
    SoloNumeros txtAno, KeyAscii
End Sub

Public Sub BuscaCC()
On Error GoTo Fin
    
    strSQL = "tX_muestra_centros_costos_manufactura "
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

Private Sub txtmes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
    SoloNumeros txtmes, KeyAscii
End Sub
