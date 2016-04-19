VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form Frm_movguia 
   Caption         =   "Guias Tintoreria Pendientes a Valorizar"
   ClientHeight    =   7125
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11565
   LinkTopic       =   "Form1"
   ScaleHeight     =   7125
   ScaleWidth      =   11565
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4560
      TabIndex        =   6
      Top             =   6480
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_movguia.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5535
      Left            =   0
      TabIndex        =   5
      Top             =   960
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   9763
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_movguia.frx":0090
      Column(2)       =   "Frm_movguia.frx":0158
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_movguia.frx":01FC
      FormatStyle(2)  =   "Frm_movguia.frx":0334
      FormatStyle(3)  =   "Frm_movguia.frx":03E4
      FormatStyle(4)  =   "Frm_movguia.frx":0498
      FormatStyle(5)  =   "Frm_movguia.frx":0570
      FormatStyle(6)  =   "Frm_movguia.frx":0628
      ImageCount      =   0
      PrinterProperties=   "Frm_movguia.frx":0708
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   11535
      Begin VB.CommandButton Cmd_Buscar 
         Caption         =   "&Buscar"
         Height          =   495
         Left            =   10320
         TabIndex        =   2
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox Txt_año 
         Height          =   285
         Left            =   4080
         MaxLength       =   4
         TabIndex        =   0
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox txt_Mes 
         Height          =   285
         Left            =   5520
         MaxLength       =   2
         TabIndex        =   1
         Top             =   240
         Width           =   615
      End
      Begin VB.ComboBox CboAlmacen 
         Height          =   315
         Left            =   1080
         TabIndex        =   3
         Top             =   240
         Width           =   2415
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3600
         TabIndex        =   9
         Top             =   285
         Width           =   465
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Mes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   5040
         TabIndex        =   8
         Top             =   285
         Width           =   480
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   240
         Width           =   615
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   480
      Top             =   5520
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_movguia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()

End Sub

Private Sub Cmd_Buscar_Click()
    CARGA_GRID
End Sub
Public Sub CARGA_GRID()
Dim strSQL As String
On Error GoTo err_Carga

strSQL = "exec ti_muestra_guias_por_valorizar_tinto_post '" & Left(CboAlmacen, 3) & "','" & Txt_año & "','" & txt_Mes & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Partida").Width = 900
GridEX1.Columns("Partida").Caption = "Partida"

GridEX1.Columns("Tela").Width = 2500
GridEX1.Columns("Tela").Caption = "Tela"


GridEX1.Columns("Num_MovStk").Width = 900
GridEX1.Columns("Num_MovStk").Caption = "MovStk"

GridEX1.Columns("ser_guia").Width = 800
GridEX1.Columns("ser_guia").Caption = "Serie"

GridEX1.Columns("numero_guia").Width = 900
GridEX1.Columns("numero_guia").Caption = "Numero"

GridEX1.Columns("Cod_Calidad").Width = 500
GridEX1.Columns("Cod_Calidad").Caption = "Calidad"

GridEX1.Columns("Cod_Talla").Width = 500
GridEX1.Columns("Cod_Talla").Caption = "Talla"


GridEX1.Columns("Numero_Rollos").Width = 900
GridEX1.Columns("Numero_Rollos").Caption = "Rollos"


GridEX1.Columns("Kgs").Width = 900
GridEX1.Columns("Kgs").Caption = "Kgs"


GridEX1.FrozenColumns = 4

Exit Sub
err_Carga:
    ErrorHandler err, "CARGA_GRID"
End Sub

Private Sub FillAlmacen()
Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT Cod_Almacen, Nom_Almacen FROM TX_ALMACEN " & _
             "WHERE  Tip_Item = 'T' " & _
             "AND    Tip_Presentacion = 'T' "
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    CboAlmacen.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            CboAlmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
            .MoveNext
        Loop
        .Close
    End With
    If CboAlmacen.ListCount > 0 Then CboAlmacen.ListIndex = 0
    Set rstAux = Nothing
End Sub


Private Sub Form_Load()
FillAlmacen
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        Print_detalle
  
    Case "SALIR"
        Unload Me
    
End Select

End Sub

Private Sub Txt_año_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub txt_Mes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub
Private Sub Print_detalle()
On Error GoTo Fin

Dim oo As Object, vRutaLogo As Variant
    
    Screen.MousePointer = 11
    
    vRutaLogo = CStr(IIf(IsNull(vRutaLogo), "", vRutaLogo))
          Set oo = CreateObject("excel.application")
          oo.Workbooks.Open vRuta & "\Rpt_GuiasPendientes.XLT"
          oo.DisplayAlerts = False
          oo.Visible = True
    
    oo.Run "REPORTE", Left(CboAlmacen, 3), Txt_año, txt_Mes, CboAlmacen, cCONNECT
    
    Screen.MousePointer = vbNormal
    
    Set oo = Nothing
Exit Sub
Fin:
    Screen.MousePointer = vbNormal
    errores err.Number
End Sub

