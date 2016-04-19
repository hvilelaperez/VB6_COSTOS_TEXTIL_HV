VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmRevisionAnualCentroCosto 
   Caption         =   "Revision Anual Por Centro de Costo"
   ClientHeight    =   3750
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7875
   LinkTopic       =   "Form1"
   ScaleHeight     =   3750
   ScaleWidth      =   7875
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   600
      TabIndex        =   4
      Top             =   840
      Width           =   6255
      Begin VB.TextBox txtCentro 
         Height          =   285
         Left            =   1800
         TabIndex        =   1
         Top             =   1200
         Width           =   735
      End
      Begin VB.TextBox txtDesCentro 
         Height          =   285
         Left            =   2640
         TabIndex        =   6
         Top             =   1200
         Width           =   2685
      End
      Begin VB.TextBox txtAnio 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   0
         Top             =   720
         Width           =   765
      End
      Begin VB.Label Label4 
         Caption         =   "Centro de Costo:"
         Height          =   255
         Left            =   360
         TabIndex        =   7
         Top             =   1200
         Width           =   1455
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   360
         TabIndex        =   5
         Top             =   810
         Width           =   300
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2400
      TabIndex        =   2
      Top             =   3000
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmRevisionAnualCentroCosto.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   3120
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      Caption         =   "Revision Contabilidad - Anual por Centro de Costo"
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
      TabIndex        =   3
      Top             =   360
      Width           =   6135
   End
End
Attribute VB_Name = "FrmRevisionAnualCentroCosto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo As String, Descripcion As String
Dim sTipo As String



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call reporte
Case "SALIR"
    Unload Me
End Select
End Sub




Private Sub txtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtCentro.SetFocus
    End If
    SoloNumeros txtAnio, KeyAscii
End Sub

Private Sub txtCentro_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
    If txtCentro.Text = "" Then
       cmdBusCentroCosto_Click
       FunctButt1.SetFocus
    Else
    txtDesCentro.Text = DevuelveCampo("SELECT DISTINCT Des_CenCosto FROM CN_CentroCostos WHERE Cod_CenCosto = '" & txtCentro.Text & "'", cCONNECT)
    FunctButt1.SetFocus
    End If
  End If
End Sub

Sub reporte()

If txtAnio.Text = "" Then
MsgBox "Ingrese el Año ", vbExclamation, "mensaje"
Exit Sub
End If

If txtCentro.Text = "" Then
MsgBox "Ingrese el Centro de Costo ", vbExclamation, "mensaje"
Exit Sub
End If



Dim oo As Object
Dim sRuta_Logo As String
 
Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\RptRevisionAnualCentroCosto.XLT"
oo.Visible = True
oo.DisplayAlerts = False

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)


strSQL = "COSTOS_REVISA_COSTOS_CONTABILIDAD_POR_CENTRO_DE_COSTO '" & txtAnio.Text & "','" & txtCentro.Text & "','N'"
oo.Visible = True
oo.DisplayAlerts = False
oo.Run "reporte", strSQL, cCONNECT, rutaLogo

Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub



Private Sub cmdBusCentroCosto_Click()
    Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = " select DISTINCT Cod_CenCosto, Des_CenCosto  FROM  dbo.CN_CentroCostos"
    oTipo.Cargar_Datos
    oTipo.Show 1
    If Codigo <> "" Then
        txtCentro.Text = Codigo
        txtCentro.Enabled = True
        txtDesCentro.Text = Descripcion
        txtDesCentro.Enabled = True
        Codigo = ""
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub

