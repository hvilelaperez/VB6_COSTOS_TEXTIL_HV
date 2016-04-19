VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmActualizarParam_Costo_Saldos 
   Caption         =   "Actualizar Parámetro (%)  Costos  saldos"
   ClientHeight    =   7665
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7485
   LinkTopic       =   "Form1"
   ScaleHeight     =   7665
   ScaleWidth      =   7485
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   2295
      Left            =   2160
      TabIndex        =   6
      Top             =   2640
      Visible         =   0   'False
      Width           =   3255
      Begin VB.TextBox TxtAno 
         Height          =   285
         Left            =   2040
         TabIndex        =   10
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox TxtMes 
         Height          =   285
         Left            =   2040
         TabIndex        =   9
         Top             =   840
         Width           =   735
      End
      Begin VB.TextBox TxtPorcentaje 
         Height          =   285
         Left            =   2040
         TabIndex        =   8
         Top             =   1200
         Width           =   735
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   360
         TabIndex        =   7
         Top             =   1560
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmActualizarParam_Costo_Saldos.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label4 
         Caption         =   "Año :"
         Height          =   255
         Left            =   360
         TabIndex        =   13
         Top             =   480
         Width           =   495
      End
      Begin VB.Label Label5 
         Caption         =   "Mes :"
         Height          =   255
         Left            =   360
         TabIndex        =   12
         Top             =   840
         Width           =   495
      End
      Begin VB.Label Label6 
         Caption         =   "Precio Saldos (%) :"
         Height          =   255
         Left            =   360
         TabIndex        =   11
         Top             =   1200
         Width           =   1335
      End
   End
   Begin VB.CommandButton CmdBuscar 
      Caption         =   "Buscar"
      Height          =   375
      Left            =   6120
      TabIndex        =   5
      Top             =   480
      Width           =   1215
   End
   Begin VB.TextBox TxtAnio 
      Height          =   285
      Left            =   840
      TabIndex        =   0
      Top             =   600
      Width           =   975
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1920
      TabIndex        =   2
      Top             =   7080
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"FrmActualizarParam_Costo_Saldos.frx":008B
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5895
      Left            =   120
      TabIndex        =   1
      Top             =   1080
      Width           =   7215
      _ExtentX        =   12726
      _ExtentY        =   10398
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmActualizarParam_Costo_Saldos.frx":0153
      Column(2)       =   "FrmActualizarParam_Costo_Saldos.frx":021B
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmActualizarParam_Costo_Saldos.frx":02BF
      FormatStyle(2)  =   "FrmActualizarParam_Costo_Saldos.frx":03F7
      FormatStyle(3)  =   "FrmActualizarParam_Costo_Saldos.frx":04A7
      FormatStyle(4)  =   "FrmActualizarParam_Costo_Saldos.frx":055B
      FormatStyle(5)  =   "FrmActualizarParam_Costo_Saldos.frx":0633
      FormatStyle(6)  =   "FrmActualizarParam_Costo_Saldos.frx":06EB
      ImageCount      =   0
      PrinterProperties=   "FrmActualizarParam_Costo_Saldos.frx":07CB
   End
   Begin VB.Label Lblanio 
      Caption         =   "Año :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   600
      Width           =   615
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Lista de Parámetros (%)  Costos  saldos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1560
      TabIndex        =   3
      Top             =   120
      Width           =   4455
   End
End
Attribute VB_Name = "FrmActualizarParam_Costo_Saldos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sOpcion As String

Private Sub CmdBuscar_Click()
    Cargar
End Sub

Public Sub Cargar()
    Dim strSQL As String
    strSQL = "costos_sp_Manufactura_Parametros_Varios '" & TxtAnio & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            sOpcion = "I"
            Frame2.Visible = True
            TxtAno.Enabled = True
            TxtMes.Enabled = True
            TxtAno.SetFocus
            ''TxtAno.Text = ""
            TxtAno.Text = TxtAnio
            TxtMes.Text = ""
            TxtPorcentaje.Text = ""
        Case "ACTUALIZAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            sOpcion = "U"
            Frame2.Visible = True
            TxtAno.Text = GridEX1.Value(GridEX1.Columns("ANO").Index)
            TxtMes.Text = GridEX1.Value(GridEX1.Columns("MES").Index)
            TxtAno.Enabled = False
            TxtMes.Enabled = False
            TxtPorcentaje.Text = GridEX1.Value(GridEX1.Columns("PORC_PRECIO_SALDOS").Index)
            TxtPorcentaje.SetFocus
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACTUALIZAR"
            Actualizar_Parametro_Costos_Saldos
        Case "CANCELAR"
            Frame2.Visible = False
    End Select
End Sub


Private Sub Actualizar_Parametro_Costos_Saldos()
    On Error GoTo err_salvar
    Dim strSQL As String
    Dim Mes As String
    Dim ireg As Integer
    
    If TxtPorcentaje > 0 Then
        TxtMes.Text = Format(TxtMes.Text, "00")
        strSQL = "costos_up_man_Manufactura_Parametros_Varios '" & TxtAno.Text & "','" & TxtMes.Text & "','" & TxtPorcentaje.Text & "'"
        
        ireg = GridEX1.Row
        
        ExecuteCommandSQL cCONNECT, strSQL
        MsgBox "Se Actualizó correctamente"
        Cargar
        If sOpcion = "U" Then
            GridEX1.Row = ireg
        End If
        Frame2.Visible = False
    Else
        MsgBox "El Porcentaje no puede ser negativo"
    End If
    
Exit Sub
err_salvar:
    ErrorHandler err, "ACTUALIZAR"
End Sub


Private Sub TxtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CmdBuscar.SetFocus
    Call SoloNumeros(TxtAnio, KeyAscii, False, 0, 4)
End Sub

Private Sub TxtAno_GotFocus()
    SelectionText TxtAno
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then TxtMes.SetFocus
    Call SoloNumeros(TxtAno, KeyAscii, False, 0, 4)
End Sub

Private Sub TxtMes_GotFocus()
    SelectionText TxtMes
End Sub

Private Sub TxtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then TxtMes.Text = Format(TxtMes.Text, "00"): TxtPorcentaje.SetFocus
    Call SoloNumeros(TxtMes, KeyAscii, False, 0, 2)
End Sub



Private Sub TxtPorcentaje_GotFocus()
    SelectionText TxtPorcentaje
End Sub

Private Sub TxtPorcentaje_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then FunctButt2.SetFocus
End Sub
