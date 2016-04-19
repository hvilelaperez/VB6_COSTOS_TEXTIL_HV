VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmAperturaSemanas 
   Caption         =   "Apertura Semanas por Sector"
   ClientHeight    =   5340
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7980
   LinkTopic       =   "Form1"
   ScaleHeight     =   5340
   ScaleWidth      =   7980
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraDatos 
      Height          =   1815
      Left            =   2033
      TabIndex        =   9
      Top             =   1575
      Visible         =   0   'False
      Width           =   3915
      Begin VB.TextBox txtSemana 
         Height          =   300
         Left            =   3030
         TabIndex        =   13
         Top             =   195
         Width           =   750
      End
      Begin VB.TextBox txtAnhioSem 
         Height          =   285
         Left            =   750
         TabIndex        =   12
         Top             =   195
         Width           =   690
      End
      Begin VB.CommandButton cmdSalir 
         Caption         =   "&Salir"
         Height          =   510
         Left            =   2055
         TabIndex        =   11
         Top             =   960
         Width           =   1185
      End
      Begin VB.CommandButton cmdImprimir 
         Caption         =   "&Imprimir"
         Height          =   510
         Left            =   645
         TabIndex        =   10
         Top             =   960
         Width           =   1200
      End
      Begin VB.Label lblAnosemana 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   240
         Left            =   150
         TabIndex        =   16
         Top             =   585
         Width           =   3645
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Semana :"
         Height          =   195
         Left            =   2085
         TabIndex        =   15
         Top             =   270
         Width           =   675
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   135
         TabIndex        =   14
         Top             =   255
         Width           =   330
      End
   End
   Begin VB.Frame fraSemana 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   45
      TabIndex        =   4
      Top             =   0
      Width           =   7860
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "Buscar"
         Height          =   495
         Left            =   6630
         TabIndex        =   1
         Top             =   270
         Width           =   1065
      End
      Begin VB.TextBox txtCod_Area 
         Height          =   285
         Left            =   855
         TabIndex        =   0
         Top             =   270
         Width           =   630
      End
      Begin VB.CommandButton cmdBuscaFabrica 
         Caption         =   "..."
         Height          =   330
         Left            =   1500
         TabIndex        =   5
         Top             =   255
         Width           =   330
      End
      Begin VB.Label lblUltAnoSemCerrada 
         Caption         =   "Ultimo Año/Sem Cerrado"
         Height          =   570
         Left            =   1920
         TabIndex        =   8
         Top             =   255
         Width           =   1155
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Area"
         Height          =   195
         Left            =   225
         TabIndex        =   7
         Top             =   330
         Width           =   330
      End
      Begin VB.Label lblAreas 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   3225
         TabIndex        =   6
         Top             =   270
         Width           =   3270
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   2460
      TabIndex        =   3
      Top             =   4650
      Width           =   3060
      _ExtentX        =   5398
      _ExtentY        =   1005
      Custom          =   $"frmAperturaSemanas.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1450
      ControlHeigth   =   550
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3450
      Left            =   60
      TabIndex        =   2
      Top             =   1020
      Width           =   7830
      _ExtentX        =   13811
      _ExtentY        =   6085
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmAperturaSemanas.frx":0096
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmAperturaSemanas.frx":03E8
      Column(2)       =   "frmAperturaSemanas.frx":04B0
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmAperturaSemanas.frx":0554
      FormatStyle(2)  =   "frmAperturaSemanas.frx":068C
      FormatStyle(3)  =   "frmAperturaSemanas.frx":073C
      FormatStyle(4)  =   "frmAperturaSemanas.frx":07F0
      FormatStyle(5)  =   "frmAperturaSemanas.frx":08C8
      FormatStyle(6)  =   "frmAperturaSemanas.frx":0980
      FormatStyle(7)  =   "frmAperturaSemanas.frx":0A60
      FormatStyle(8)  =   "frmAperturaSemanas.frx":0F18
      ImageCount      =   1
      ImagePicture(1) =   "frmAperturaSemanas.frx":1364
      PrinterProperties=   "frmAperturaSemanas.frx":16B6
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   195
      Top             =   4770
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmAperturaSemanas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public codigo As String
Public Descripcion As String

Private Sub cmdBuscar_Click()
    Buscar
End Sub

Private Sub Buscar()
On Error GoTo hand
Dim strSQL As String

  VB.Screen.MousePointer = vbHourglass
  
  strSQL = "COSTOS_MUESTRA_Semanas_Abiertas_por_Area '" & txtCod_Area.Text & "'"
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  CONFIGURA_GRID
  
  VB.Screen.MousePointer = 0
  
Exit Sub
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub


Private Sub CONFIGURA_GRID()
GridEX1.Columns("Ano").Caption = "Año"
GridEX1.Columns("Semana").Caption = "Semana"

GridEX1.Columns("Ano").Width = 1500
GridEX1.Columns("Semana").Width = 5000

End Sub


Private Sub cmdImprimir_Click()
    Grabar
End Sub

Private Sub cmdSalir_Click()
    Me.fraDatos.Visible = False
End Sub

Private Sub Form_Load()
    txtAnhioSem.Text = Year(Date)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONARSEMANAS"
            Me.fraDatos.Visible = True
            Me.txtAnhioSem.SetFocus
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtSemana.SetFocus
    Else
        Call SoloNumeros(Me.txtAnhioSem, KeyAscii, False, 0, 4)
    End If
End Sub

Private Sub txtCod_Area_Change()
    Me.GridEX1.ClearFields
End Sub

Private Sub txtCod_Area_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCod_Area.Text) = "" Then
            Call BUSCA_AREAS(3)
        Else
            Call BUSCA_AREAS(1)
            Me.cmdBuscar.SetFocus
        End If
    End If
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtSemana.Text) = "" Then
            Call Me.BUSCA_SEMANA(3)
        Else
            Call Me.BUSCA_SEMANA(1)
            Me.cmdImprimir.SetFocus
        End If
    End If
End Sub




Public Sub BUSCA_SEMANA(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                    Me.lblAnosemana.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oparent = Me
                    
                    If Tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.txtSemana.Text = Trim(codigo)
                        Me.lblAnosemana.Caption = Trim(Descripcion)
                        codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    'Me.FunctButt1.SetFocus
End Sub

Public Sub BUSCA_AREAS(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 2, 3:
            Dim oTipo As New frmBusqGeneral
            Dim rs As New ADODB.Recordset
            Set oTipo.oparent = Me
            
            oTipo.sQuery = "COSTOS_MUESTRA_AREAS '" & txtCod_Area & "'"
            
            oTipo.CARGAR_DATOS
            oTipo.Show 1
            If codigo <> "" Then
                Me.txtCod_Area.Text = Trim(codigo)
                Me.lblAreas.Caption = Trim(Descripcion)
                codigo = "": Descripcion = ""
            End If
            Set oTipo = Nothing
            Set rs = Nothing
    End Select
    'Me.FunctButt1.SetFocus
End Sub

Private Sub Grabar()
On Error GoTo errx

Dim sSql As String
sSql = "COSTOS_MAN_Tg_Semanas_Abiertas_por_Area 'I','" & txtCod_Area.Text & "','" & txtAnhioSem.Text & "','" & txtSemana & "'"
ExecuteCommandSQL cCONNECT, sSql
Me.fraDatos.Visible = False
Buscar


Exit Sub
errx:
    errores err.Number
End Sub



