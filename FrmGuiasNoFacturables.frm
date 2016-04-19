VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmGuiasNoFacturables 
   Caption         =   "Guias no Facturables"
   ClientHeight    =   6420
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9480
   LinkTopic       =   "Form1"
   ScaleHeight     =   6420
   ScaleWidth      =   9480
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Fra_Barra 
      Height          =   1935
      Left            =   2640
      TabIndex        =   7
      Top             =   1920
      Visible         =   0   'False
      Width           =   4095
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   1080
         TabIndex        =   10
         Top             =   1200
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.TextBox TxtBarra 
         Height          =   375
         Left            =   1080
         TabIndex        =   9
         Top             =   480
         Width           =   2415
      End
      Begin VB.Label Label3 
         Caption         =   "Cod. Barra"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   600
         Width           =   855
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5295
      Left            =   120
      TabIndex        =   5
      Top             =   960
      Width           =   7815
      _ExtentX        =   13785
      _ExtentY        =   9340
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ScrollToolTipColumn=   ""
      AllowEdit       =   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmGuiasNoFacturables.frx":0000
      Column(2)       =   "FrmGuiasNoFacturables.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmGuiasNoFacturables.frx":016C
      FormatStyle(2)  =   "FrmGuiasNoFacturables.frx":02A4
      FormatStyle(3)  =   "FrmGuiasNoFacturables.frx":0354
      FormatStyle(4)  =   "FrmGuiasNoFacturables.frx":0408
      FormatStyle(5)  =   "FrmGuiasNoFacturables.frx":04E0
      FormatStyle(6)  =   "FrmGuiasNoFacturables.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmGuiasNoFacturables.frx":0678
   End
   Begin VB.CommandButton CmdBuscar 
      Caption         =   "Buscar"
      Height          =   495
      Left            =   8160
      TabIndex        =   4
      Top             =   240
      Width           =   1215
   End
   Begin VB.TextBox TxtMes 
      Height          =   285
      Left            =   3600
      TabIndex        =   3
      Top             =   360
      Width           =   735
   End
   Begin VB.TextBox TxtAnio 
      Height          =   285
      Left            =   720
      TabIndex        =   1
      Top             =   360
      Width           =   735
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1710
      Left            =   8160
      TabIndex        =   6
      Top             =   960
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   3016
      Custom          =   $"FrmGuiasNoFacturables.frx":0850
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label2 
      Caption         =   "Mes :"
      Height          =   255
      Left            =   2880
      TabIndex        =   2
      Top             =   360
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "Año :"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   495
   End
End
Attribute VB_Name = "FrmGuiasNoFacturables"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sTipo As String


Private Sub CmdBuscar_Click()
    Mostrar
    FunctButt1.SetFocus
End Sub

Private Sub Mostrar()
Dim strSQL As String
    strSQL = "COSTOS_MUESTRA_GUIAS_NO_FACTURABLES '" & TxtAnio.Text & "','" & TxtMes.Text & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.Columns("cod_Almacen").Caption = "Cod. Alm."
    GridEX1.Columns("Num_MovStk").Caption = "Movim."
    GridEX1.Columns("des_proveedor").Caption = "Proveedor"
    GridEX1.Columns("ser_guia").Caption = "Serie"
    GridEX1.Columns("Numero_Guia").Caption = "Num. Guia"
    GridEX1.Columns("cod_Ordtra").Caption = "OT"
    
    
    GridEX1.Columns("cod_TipoAlmacen_Guia").Width = 0
    GridEX1.Columns("Des_TipoAlmacen_Guia").Width = 0
    GridEX1.Columns("cod_proveedor").Width = 0
    
    GridEX1.Columns("sec").Width = 500
    GridEX1.Columns("cod_Almacen").Width = 700
    GridEX1.Columns("Num_MovStk").Width = 700
    GridEX1.Columns("ser_guia").Width = 500
    GridEX1.Columns("Numero_Guia").Width = 900
    GridEX1.Columns("cod_Ordtra").Width = 700
End Sub

Private Sub Form_Load()
Dim oFrm As New Frm_Toolbar
oFrm.CambiarContenedor Me
Set oFrm = Nothing

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            If TxtAnio.Text = "" Then Call MsgBox("Ingrese Año por Favor", vbInformation, "Mensaje"):  TxtAnio.SetFocus: Exit Sub
            If TxtMes.Text = "" Then Call MsgBox("Ingrese Mes por Favor", vbInformation, "Mensaje"): TxtMes.SetFocus: Exit Sub
            Fra_Barra.Visible = True
            sTipo = "I"
            TxtBarra.SetFocus
            TxtBarra.Text = ""
        Case "ELIMINAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            sTipo = "D"
            Eliminar
            Mostrar
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Eliminar()
On Error GoTo ERRORR
Dim strSQL As String

If MsgBox("Esta Seguro de Confirmar la Transacción?", vbYesNo, "Mensaje") = vbYes Then
    strSQL = "COSTOS_MAN_GUIAS_NO_FACTURABLES_DETALLE '" & sTipo & "','" & TxtAnio.Text & "','" & TxtMes.Text & "','" & GridEX1.Value(GridEX1.Columns("Sec").Index) & "','" & TxtBarra.Text & "'"
    Call ExecuteCommandSQL(cCONNECT, strSQL)
End If
Exit Sub
ERRORR:
    ErrorHandler err, "Adicionar"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo ERRORR
Dim strSQL As String

    Select Case ActionName
        Case "ACEPTAR"
        
            strSQL = "COSTOS_MAN_GUIAS_NO_FACTURABLES_DETALLE '" & sTipo & "','" & TxtAnio.Text & "','" & TxtMes.Text & "','','" & TxtBarra.Text & "'"
            Call ExecuteCommandSQL(cCONNECT, strSQL)
            TxtBarra.Text = ""
            TxtBarra.SetFocus
            Mostrar
        Case "CANCELAR"
            Fra_Barra.Visible = False
            TxtBarra.Text = ""
    End Select
Exit Sub
ERRORR:
    ErrorHandler err, "Adicionar"
End Sub




Private Sub TxtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = "13" Then TxtMes.SetFocus
    Call SoloNumeros(TxtAnio, KeyAscii, False, 0, 4)
End Sub

Private Sub TxtBarra_KeyPress(KeyAscii As Integer)
    If KeyAscii = "13" Then FunctButt2.SetFocus
End Sub

Private Sub TxtMes_KeyPress(KeyAscii As Integer)

    If KeyAscii = "13" Then CmdBuscar.SetFocus
    Call SoloNumeros(TxtMes, KeyAscii, False, 0, 2)
End Sub
