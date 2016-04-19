VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmTransferOps 
   Caption         =   "Transferencias de OPS"
   ClientHeight    =   2340
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6615
   LinkTopic       =   "Form1"
   ScaleHeight     =   2340
   ScaleWidth      =   6615
   StartUpPosition =   2  'CenterScreen
   Begin VB.OptionButton optOPDestino 
      Caption         =   "O/P Destino"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   16
      Top             =   1080
      Width           =   1455
   End
   Begin VB.OptionButton optAnoMes 
      Caption         =   "Año/Mes"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   120
      TabIndex        =   15
      Top             =   360
      Value           =   -1  'True
      Width           =   1095
   End
   Begin VB.OptionButton optOPOrigen 
      Caption         =   "O/P Origen"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   120
      TabIndex        =   14
      Top             =   720
      Width           =   1215
   End
   Begin VB.Frame fraAnoMes 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000B&
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   1920
      TabIndex        =   11
      Top             =   120
      Width           =   3495
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   720
         MaxLength       =   4
         TabIndex        =   0
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   2280
         MaxLength       =   2
         TabIndex        =   1
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label3 
         Caption         =   "Mes: "
         Height          =   255
         Left            =   1800
         TabIndex        =   13
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año: "
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Width           =   375
      End
   End
   Begin VB.Frame fraOP 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000B&
      Caption         =   "O/P"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   870
      Left            =   1920
      TabIndex        =   8
      Top             =   720
      Visible         =   0   'False
      Width           =   3915
      Begin VB.CommandButton cmdBuscaFabrica 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1515
         TabIndex        =   4
         Top             =   195
         Width           =   300
      End
      Begin VB.TextBox txtNom_Fabrica 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1815
         TabIndex        =   3
         Top             =   210
         Width           =   2010
      End
      Begin VB.TextBox txtAbr_Fabrica 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   840
         TabIndex        =   2
         Top             =   195
         Width           =   675
      End
      Begin VB.TextBox txtDes_estpro 
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1530
         TabIndex        =   6
         Top             =   495
         Width           =   2295
      End
      Begin VB.TextBox txtCod_Ordpro 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   840
         TabIndex        =   5
         Top             =   495
         Width           =   675
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "FABRICA"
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
         Left            =   135
         TabIndex        =   10
         Top             =   232
         Width           =   675
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "O/P"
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
         Left            =   135
         TabIndex        =   9
         Top             =   525
         Width           =   255
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2520
      TabIndex        =   7
      Top             =   1680
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmTransferOps.frx":0000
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
      Top             =   1800
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmTransferOps"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public strSQL As String
Public Codigo As String
Public Descripcion As String
Public sOpcion As String

Private Sub cmdBuscaFabrica_Click()
 Call Me.BUSCA_FABRICA(3)
End Sub

Private Sub Form_Load()
txtAno.Text = Format(Date, "yyyy")
txtMes.Text = Format(Date, "MM")

If optAnoMes.Value = True Then
optAnoMes.Visible = True
End If
End Sub




Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
    ImprimirReporte
        
    Case "CANCELAR"
        Unload Me
End Select
End Sub

Private Sub optAnoMes_Click()
fraAnoMes.Visible = True
fraOP.Visible = False
limpiar
txtAno.SetFocus
End Sub



Private Sub optOPDestino_Click()
fraAnoMes.Visible = False
fraOP.Visible = True
limpiar
txtAbr_Fabrica.SetFocus
End Sub

Private Sub optOPOrigen_Click()
fraAnoMes.Visible = False
fraOP.Visible = True
limpiar
txtAbr_Fabrica.SetFocus
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
   txtMes.SetFocus
 Else

   Call SoloNumeros(txtAno, KeyAscii)
 End If
End Sub

Private Sub TxtMes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    FunctButt1.SetFocus
  Else
  Call SoloNumeros(txtMes, KeyAscii)
 End If
End Sub

Private Sub txtAbr_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtAbr_Fabrica.Text) = "" Then
            Call Me.BUSCA_FABRICA(3)
        Else
            Call Me.BUSCA_FABRICA(1)
        End If
    End If
End Sub


Public Sub BUSCA_FABRICA(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Abr_Fabrica = '" & Trim(Me.txtAbr_Fabrica.Text) & "' ORDER BY Abr_Fabrica"
                    Me.txtNom_Fabrica.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral3
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Abr_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Nom_Fabrica LIKE '%" & Trim(Me.txtNom_Fabrica.Text) & "%' ORDER BY Abr_Fabrica"
                    Else
                        oTipo.sQuery = "SELECT Abr_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA ORDER BY Abr_Fabrica"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtAbr_Fabrica.Text = Trim(Codigo)
                        Me.txtNom_Fabrica.Text = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    Me.txtCod_Ordpro.SetFocus
End Sub


Public Sub BUSCA_OP(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT cod_estpro FROM ES_ORDPRO WHERE COD_ORDPRO='" & Trim(Me.txtCod_Ordpro.Text) & "'"
                    strSQL = DevuelveCampo(strSQL, cCONNECT)
                    strSQL = "SELECT Des_estpro FROM ES_ESTPRO WHERE COD_ESTPRO = '" & strSQL & "'"
                    Me.txtDes_estpro.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    If Trim(txtDes_estpro.Text) <> "" Then
                    FunctButt1.SetFocus
                    End If
                    
    End Select
   
End Sub

Private Sub txtNom_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtNom_Fabrica.Text) = "" Then
            Call Me.BUSCA_FABRICA(3)
        Else
            Call Me.BUSCA_FABRICA(2)
        End If
    End If
End Sub


Private Sub txtCod_Ordpro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtCod_Ordpro = Right("00000" & Trim(txtCod_Ordpro.Text), 5)
        Call Me.BUSCA_OP(1)
    End If
End Sub


 Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim cod_fabrica As String
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
cod_fabrica = DevuelveCampo("SELECT Cod_Fabrica  FROM dbo.TG_Fabrica WHERE Abr_Fabrica='" & txtAbr_Fabrica.Text & "'", cCONNECT)


If optAnoMes.Value = True Then
sOpcion = "1"
ElseIf optOPOrigen.Value = True Then
sOpcion = "2"
Else
sOpcion = "3"
End If

strSQL = " EXEC CF_MUESTRA_TRANSFERENCIA_OPS '" & sOpcion & "','" & txtAno.Text & "','" & txtMes.Text & "','" & cod_fabrica & "','" & txtCod_Ordpro.Text & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Transferencia_OPS.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo
    ', txtAno.Text, txtMes.Text
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

Sub limpiar()
txtAbr_Fabrica.Text = ""
txtNom_Fabrica.Text = ""
txtCod_Ordpro.Text = ""
txtDes_estpro.Text = ""
txtMes.Text = ""
txtAno.Text = ""
txtAno.Text = Format(Date, "yyyy")
txtMes.Text = Format(Date, "MM")
End Sub
