VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmStockProcesoValorizado 
   Caption         =   "STOCKS EN PROCESO VALORIZADO TEXTILES"
   ClientHeight    =   4890
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8295
   LinkTopic       =   "Form1"
   ScaleHeight     =   4890
   ScaleWidth      =   8295
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   360
      TabIndex        =   10
      Top             =   720
      Width           =   7335
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   1320
         MaxLength       =   4
         TabIndex        =   0
         Top             =   360
         Width           =   735
      End
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   3120
         MaxLength       =   2
         TabIndex        =   1
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label3 
         Caption         =   "Mes: "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2520
         TabIndex        =   12
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Año: "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   360
         TabIndex        =   11
         Top             =   360
         Width           =   420
      End
   End
   Begin VB.Frame Frame3 
      Height          =   2055
      Left            =   360
      TabIndex        =   3
      Top             =   1920
      Width           =   7335
      Begin VB.OptionButton optHilanderia 
         Caption         =   "Hilanderia"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
      Begin VB.OptionButton optTejeduria 
         Caption         =   "Tejeduria"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   8
         Top             =   720
         Width           =   1695
      End
      Begin VB.OptionButton optTintoreria 
         Caption         =   "Tintoreria"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   7
         Top             =   1200
         Width           =   2535
      End
      Begin VB.Frame fraTejeduria 
         Height          =   1575
         Left            =   3240
         TabIndex        =   4
         Top             =   240
         Visible         =   0   'False
         Width           =   3615
         Begin VB.OptionButton optServicio 
            Caption         =   "Servicios"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   6
            Top             =   360
            Value           =   -1  'True
            Width           =   1695
         End
         Begin VB.OptionButton optPropia 
            Caption         =   "Propia"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   240
            TabIndex        =   5
            Top             =   840
            Width           =   1695
         End
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2760
      TabIndex        =   2
      Top             =   4200
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmStockProcesoValorizado.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label1 
      Caption         =   "STOCKS EN PROCESO VALORIZADO TEXTILES"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1920
      TabIndex        =   13
      Top             =   240
      Width           =   5055
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   7920
      Top             =   5640
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmStockProcesoValorizado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String



Private Sub Form_Load()
txtAno.Text = Format(Date, "yyyy")
txtMes.Text = Format(Date, "MM")

End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"



If txtAno.Text = "" Then
MsgBox "Ingrese Año", vbExclamation, "Mensaje"
txtAno.SetFocus
Exit Sub
End If


If txtMes.Text = "" Then
MsgBox "Ingrese Mes", vbExclamation, "Mensaje"
txtMes.SetFocus
Exit Sub
End If

Reporte
Case "SALIR"
  Unload Me
End Select
End Sub

Private Sub optHilanderia_Click()
fraTejeduria.Visible = False
End Sub

Private Sub optTejeduria_Click()
fraTejeduria.Visible = True
End Sub

Private Sub optTintoreria_Click()
fraTejeduria.Visible = False
End Sub



Private Sub txtAno_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
   txtMes.SetFocus
 Else

   Call SoloNumeros(txtAno, KeyAscii)
 End If
End Sub


Private Sub txtMes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    FunctButt1.SetFocus
  Else
  Call SoloNumeros(txtMes, KeyAscii)
 End If
End Sub




Sub Reporte()
On Error GoTo errReporte
Dim oo As Object
Dim sRuta_Logo As String
Dim sector As String
Dim sAlmacen As String
Dim strSQL As String
Dim xlt As String
 
If optHilanderia.Value = True Then
        sector = "Hilanderia"
        strSQL = "COSTOS_MENSUALES_EN_SERVICIO_HILATURA_MENSUAL  '" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "'"
        xlt = "\RptStkValProcesoHil.XLT"

End If

If optTejeduria.Value = True Then
    
    If OptServicio.Value = True Then
        sector = "Tejeduria - Servicios"
        strSQL = "COSTOS_MENSUALES_EN_SERVICIO_TEJEDURIA_MENSUAL '" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "'"
        xlt = "\RptStkValProcesoTejServ.XLT"
    End If
    
    
    If optPropia.Value = True Then
        sector = "Tejeduria - Propia"
        strSQL = "COSTOS_MENSUALES_EN_TEJEDURIA_PROPIA_MENSUAL '" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "'"
        xlt = "\RptStkValProcesoTejPropia.XLT"
    End If

End If

If optTintoreria.Value = True Then
        sector = "Tintoreria"
        strSQL = "COSTOS_MENSUALES_EN_TINTORERIA_PROCESO_MENSUAL  '" & Trim(txtAno.Text) & "','" & Trim(txtMes.Text) & "'"
        xlt = "\RptStkValProcesoTinto.XLT"

End If

 
 
Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & xlt
oo.Visible = True
oo.DisplayAlerts = False

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

oo.Visible = True
oo.DisplayAlerts = False
oo.Run "reporte", strSQL, cCONNECT, rutaLogo, sector, txtAno, txtMes

Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub


