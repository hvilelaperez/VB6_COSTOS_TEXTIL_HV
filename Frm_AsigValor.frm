VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_AsigValor 
   Caption         =   "Asignacion Valorizacion Movs Almacen Avios-Textiles"
   ClientHeight    =   2760
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6045
   LinkTopic       =   "Form1"
   ScaleHeight     =   2760
   ScaleWidth      =   6045
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1680
      TabIndex        =   5
      Top             =   2160
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_AsigValor.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   360
      TabIndex        =   0
      Top             =   120
      Width           =   5295
      Begin VB.TextBox txt_valor 
         Height          =   285
         Left            =   1860
         TabIndex        =   4
         Text            =   "0"
         Top             =   1440
         Width           =   975
      End
      Begin VB.TextBox txt_ano 
         Height          =   315
         Left            =   1860
         MaxLength       =   4
         TabIndex        =   2
         Top             =   840
         Width           =   735
      End
      Begin VB.TextBox txt_mes 
         Height          =   315
         Left            =   2580
         MaxLength       =   2
         TabIndex        =   3
         Top             =   840
         Width           =   495
      End
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   1860
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   2490
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Valor:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   900
         TabIndex        =   8
         Top             =   1440
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Año / Mes:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   450
         TabIndex        =   7
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Almacen:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   600
         TabIndex        =   6
         Top             =   300
         Width           =   1035
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   960
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_AsigValor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String, rstAux As ADODB.Recordset

Private Sub FillAlmacen()
On Error GoTo Fin
    bFillingAlm = True
    strSQL = "select Cod_Almacen , Nom_Almacen from lg_almacen "
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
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

Private Sub Form_Load()
FillAlmacen
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        Reporte_Imp
    Case "SALIR"
        Unload Me
End Select
End Sub

Private Sub txt_ano_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(Me.txt_ano, KeyAscii, False, 0, 4)
End Sub

Private Sub txt_mes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then txt_mes.Text = LPad(txt_mes, 2, "0"): SendKeys "{TAB}"
Call SoloNumeros(Me.txt_mes, KeyAscii, False, 0, 2)
End Sub

Sub Reporte_Imp()
    Dim oRs As New Recordset
    Dim sPeriodo As String
    Dim sTitulo As String
    Dim sValor As String
    On Error GoTo SALTO_ERROR
    

    sTitulo = "ALMACEN :" & Me.cboAlmacen.Text & "AÑO : " & txt_ano.Text & " MES: " & txt_mes.Text
    sValor = Trim(Me.txt_valor.Text)

    strSQL = "EXEC costos_revisa_asignacion_valorizacion_movs_almacen '" & Left(cboAlmacen, 2) & "','" & txt_ano.Text & "','" & txt_mes.Text & "','" & Trim(txt_valor.Text) & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos bajo los" & vbNewLine & "criterios indicados......", vbExclamation
        Exit Sub
    End If
    Dim oo As Object
    Dim sRutaLogo As String

    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.workbooks.Open vRuta & "\RptAsigna_Valor.XLT"
    oo.Visible = True
    oo.displayalerts = False
    oo.run "reporte", sRutaLogo, oRs, sTitulo, sValor
    Set oo = Nothing
    
    Exit Sub
SALTO_ERROR:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub txt_valor_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
Call SoloNumeros(Me.txt_valor, KeyAscii, True, 2, 10)
End Sub
