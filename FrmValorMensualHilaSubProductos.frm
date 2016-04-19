VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmValorMensualHilaSubProductos 
   Caption         =   "Valorizacion de SubProductos"
   ClientHeight    =   5070
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9945
   LinkTopic       =   "Form1"
   ScaleHeight     =   5070
   ScaleWidth      =   9945
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraValoriza 
      Height          =   2295
      Left            =   2400
      TabIndex        =   9
      Top             =   2040
      Width           =   5055
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   1320
         TabIndex        =   5
         Top             =   1560
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmValorMensualHilaSubProductos.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.TextBox txtPrecio 
         Height          =   285
         Left            =   2280
         TabIndex        =   3
         Top             =   480
         Width           =   975
      End
      Begin VB.TextBox txtTipoCambio 
         Height          =   285
         Left            =   2280
         TabIndex        =   4
         Top             =   960
         Width           =   975
      End
      Begin VB.Label Label3 
         Caption         =   "Precio x Kilo :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   960
         TabIndex        =   11
         Top             =   510
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Tipo Cambio :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   960
         TabIndex        =   10
         Top             =   960
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   240
      TabIndex        =   6
      Top             =   120
      Width           =   6975
      Begin VB.TextBox txt_ano 
         Height          =   285
         Left            =   1905
         MaxLength       =   4
         TabIndex        =   0
         Top             =   360
         Width           =   735
      End
      Begin VB.TextBox txt_mes 
         Height          =   285
         Left            =   2625
         MaxLength       =   2
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   360
         Width           =   495
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   3960
         TabIndex        =   2
         Top             =   240
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"FrmValorMensualHilaSubProductos.frx":008D
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label1 
         Caption         =   "Año / Mes:"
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
         Left            =   465
         TabIndex        =   7
         Top             =   360
         Width           =   1215
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3255
      Left            =   120
      TabIndex        =   8
      Top             =   1440
      Width           =   9615
      _ExtentX        =   16960
      _ExtentY        =   5741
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
      Column(1)       =   "FrmValorMensualHilaSubProductos.frx":011F
      Column(2)       =   "FrmValorMensualHilaSubProductos.frx":01E7
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmValorMensualHilaSubProductos.frx":028B
      FormatStyle(2)  =   "FrmValorMensualHilaSubProductos.frx":03C3
      FormatStyle(3)  =   "FrmValorMensualHilaSubProductos.frx":0473
      FormatStyle(4)  =   "FrmValorMensualHilaSubProductos.frx":0527
      FormatStyle(5)  =   "FrmValorMensualHilaSubProductos.frx":05FF
      FormatStyle(6)  =   "FrmValorMensualHilaSubProductos.frx":06B7
      ImageCount      =   0
      PrinterProperties=   "FrmValorMensualHilaSubProductos.frx":0797
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   8640
      Top             =   4800
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmValorMensualHilaSubProductos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub Form_Load()
fraValoriza.Visible = False
Dim sSeguridad As String
    
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    FunctButt1.FunctionsUser = sSeguridad
    
    sSeguridad = ""
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    FunctButt2.FunctionsUser = sSeguridad
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "BUSCAR"
        If Me.txt_ano.Text = "" Then
            MsgBox "Debe Ingresar el Año", vbInformation, "Mensaje del Sistema"
            Exit Sub
        End If
        If Me.txt_mes.Text = "" Then
            MsgBox "Debe Ingresar el Mes", vbInformation, "Mensaje del Sistema"
            Exit Sub
        End If
        Cargar
    Case "VALOR"
     fraValoriza.Visible = True
     txtPrecio.SetFocus
    End Select
End Sub



Sub Cargar()
On Error GoTo Fall
    strSQL = "hi_actualiza_valorizado_subproductos_mensuales '" & Trim(Me.txt_ano.Text) & "','" & Trim(Me.txt_mes.Text) & "'"
    Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
Exit Sub
Fall:
        ErrorHandler err, "CARGA_GRID"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        If Me.txtPrecio.Text = "" Then
            MsgBox "Debe Ingresar el Precio", vbInformation, "Mensaje del Sistema"
            Exit Sub
        End If
        If Me.txtTipoCambio.Text = "" Then
            MsgBox "Debe Ingresar el Tipo de Cambio", vbInformation, "Mensaje del Sistema"
            Exit Sub
        End If
        SALVAR_DATOS
        fraValoriza.Visible = False
        Cargar
    Case "SALIR"
        fraValoriza.Visible = False
    End Select
End Sub




Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection

    On Error GoTo Salvar_DatosErr
    
    Screen.MousePointer = vbHourglass

    Con.ConnectionString = cCONNECT
    Con.CommandTimeout = 10000
    Con.Open

        Con.BeginTrans

        strSQL = "EXEC hi_actualiza_valorizado_subproductos_mensuales '" & _
        txt_ano.Text & "','" & _
        txt_mes & "','" & _
        "s" & "'," & _
        txtPrecio.Text & "," & _
        txtTipoCambio.Text & ""
      

        ExecuteCommandSQL cCONNECT, strSQL

        Con.CommitTrans


        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    Screen.MousePointer = vbDefault
    
    ErrorHandler err, "Salvar_Datos"
End Sub


Private Sub txt_ano_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
txt_mes.SetFocus
End If
SoloNumeros txt_ano, KeyAscii, False
End Sub


Private Sub txt_mes_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
FunctButt1.SetFocus
End If
SoloNumeros txt_mes, KeyAscii, False
End Sub

Private Sub txtPrecio_GotFocus()
SelectionText txtPrecio
End Sub

Private Sub txtPrecio_KeyPress(KeyAscii As Integer)
SoloNumeros txtPrecio, KeyAscii, True, 3
End Sub

Private Sub txtTipoCambio_GotFocus()
SelectionText txtTipoCambio
End Sub

Private Sub txtTipoCambio_KeyPress(KeyAscii As Integer)
SoloNumeros txtTipoCambio, KeyAscii, True, 3
End Sub
