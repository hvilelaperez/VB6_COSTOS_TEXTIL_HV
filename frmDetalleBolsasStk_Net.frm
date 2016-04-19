VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmDetalleBolsasStk_Net 
   Caption         =   "Stock Hilanderia"
   ClientHeight    =   7650
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13485
   LinkTopic       =   "Form1"
   ScaleHeight     =   7650
   ScaleWidth      =   13485
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraReservacion 
      Height          =   1815
      Left            =   5520
      TabIndex        =   7
      Top             =   1560
      Visible         =   0   'False
      Width           =   4155
      Begin VB.OptionButton optReservado 
         Caption         =   "Reservado"
         Height          =   255
         Left            =   360
         TabIndex        =   11
         Top             =   360
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.OptionButton optNoReservado 
         Caption         =   "No Reservado"
         Height          =   255
         Left            =   2040
         TabIndex        =   10
         Top             =   360
         Width           =   1455
      End
      Begin VB.CommandButton cmdSalir 
         Caption         =   "&Salir"
         Height          =   510
         Left            =   2055
         TabIndex        =   9
         Top             =   960
         Width           =   1185
      End
      Begin VB.CommandButton cmdAceptar 
         Caption         =   "&Aceptar"
         Height          =   510
         Left            =   600
         TabIndex        =   8
         Top             =   960
         Width           =   1200
      End
   End
   Begin VB.CheckBox ChkTodos 
      Caption         =   "Seleccionar Todos"
      CausesValidation=   0   'False
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   7200
      Width           =   1815
   End
   Begin GridEX20.GridEX grxDatos 
      Height          =   6510
      Left            =   0
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   600
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   11483
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmDetalleBolsasStk_Net.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmDetalleBolsasStk_Net.frx":0352
      Column(2)       =   "frmDetalleBolsasStk_Net.frx":041A
      FormatStylesCount=   11
      FormatStyle(1)  =   "frmDetalleBolsasStk_Net.frx":04BE
      FormatStyle(2)  =   "frmDetalleBolsasStk_Net.frx":05F6
      FormatStyle(3)  =   "frmDetalleBolsasStk_Net.frx":06A6
      FormatStyle(4)  =   "frmDetalleBolsasStk_Net.frx":075A
      FormatStyle(5)  =   "frmDetalleBolsasStk_Net.frx":0832
      FormatStyle(6)  =   "frmDetalleBolsasStk_Net.frx":08EA
      FormatStyle(7)  =   "frmDetalleBolsasStk_Net.frx":09CA
      FormatStyle(8)  =   "frmDetalleBolsasStk_Net.frx":0E82
      FormatStyle(9)  =   "frmDetalleBolsasStk_Net.frx":12CE
      FormatStyle(10) =   "frmDetalleBolsasStk_Net.frx":1362
      FormatStyle(11) =   "frmDetalleBolsasStk_Net.frx":13F6
      ImageCount      =   1
      ImagePicture(1) =   "frmDetalleBolsasStk_Net.frx":1482
      PrinterProperties=   "frmDetalleBolsasStk_Net.frx":17D4
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1110
      Left            =   12120
      TabIndex        =   5
      Top             =   840
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   1958
      Custom          =   $"frmDetalleBolsasStk_Net.frx":19AC
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Almacén"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   3720
      TabIndex        =   4
      Top             =   240
      Width           =   840
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "OT "
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   240
      TabIndex        =   3
      Top             =   240
      Width           =   315
   End
   Begin VB.Label lblAlmacen 
      Appearance      =   0  'Flat
      BackColor       =   &H80000018&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   345
      Left            =   4680
      TabIndex        =   2
      Top             =   120
      Width           =   7335
   End
   Begin VB.Label lblOT 
      Appearance      =   0  'Flat
      BackColor       =   &H80000018&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   345
      Left            =   600
      TabIndex        =   1
      Top             =   120
      Width           =   1695
   End
End
Attribute VB_Name = "frmDetalleBolsasStk_Net"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public OT As String
Public Cod_Almacen As String
Private strSQL As String
Public Secuencia As String
Public cod_calidad As String
Public tip_embarque As String
Public cod_hilado As String
Public cod_articulo As String
Dim i  As Integer

Private Sub ChkTodos_Click()
grxDatos.Row = 1
For i = 1 To grxDatos.RowCount

    If ChkTodos.Value Then
        grxDatos.Value(grxDatos.Columns("Sel").Index) = "1"
    Else
        grxDatos.Value(grxDatos.Columns("Sel").Index) = "0"
    End If
    grxDatos.MoveNext

Next
grxDatos.Row = 1

End Sub



Public Sub GrabarReservacion()
On Error GoTo errGrabar

  If MsgBox("Esta seguro que desea generar la reservacion?", vbInformation + vbYesNo, "Reservacion") = vbYes Then

        grxDatos.Row = 1

        For i = 1 To grxDatos.RowCount

            If grxDatos.Value(grxDatos.Columns("Sel").Index) <> "0" Then

            strSQL = " EXEC HIL_MAN_BOLSA_RESERVA_STOCK '" & grxDatos.Value(grxDatos.Columns("num_bolsa").Index) & "','" & IIf(optReservado, 1, 0) & "'"

            Call ExecuteSQL(cCONNECT, strSQL)

            End If

            grxDatos.MoveNext

        Next

        grxDatos.Row = 1

        MsgBox ("El proceso se realizo correctamente")
        fraReservacion.Visible = False
        Call Buscar

    End If
Exit Sub

errGrabar:
    MsgBox err.Description, vbCritical, "Grabar"
End Sub

Private Sub cmdAceptar_Click()
Call GrabarReservacion
End Sub

Private Sub cmdSalir_Click()
fraReservacion.Visible = False

End Sub

Private Sub Buscar()

    strSQL = "HIL_MUESTRA_BOLSAS_EN_STOCK_DLL '" & Cod_Almacen & "','" & OT & "','" & Secuencia & "','" & cod_calidad & "','" & tip_embarque & "','1','" & Trim$(cod_hilado) & "','" & cod_articulo & "','E','','" & vusu & "'"
    Set grxDatos.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    grxDatos.Columns("Sel").Caption = "Sel."
    grxDatos.Columns("Sel").ColumnType = jgexCheckBox
    grxDatos.Columns("Sel").Visible = True
    grxDatos.Columns("Sel").EditType = jgexEditCheckBox
    grxDatos.Columns("Sel").Width = 500
End Sub


Private Sub Form_Load()
     Call Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
        Case "RESERVARPROD"
         fraReservacion.Visible = True
         
        Case "SALIR"
        Unload Me
              
    End Select
End Sub


Private Sub grxDatos_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
If grxDatos.Columns("Sel").Index = ColIndex Then
    Cancel = False
Else
    Cancel = True
End If
End Sub

Private Sub grxDatos_RowFormat(RowBuffer As GridEX20.JSRowData)
If RowBuffer.Value(grxDatos.Columns("TIPO_STOCK").Index) = "1" Then
        RowBuffer.RowStyle = "RESERVADO"
End If
         
End Sub
