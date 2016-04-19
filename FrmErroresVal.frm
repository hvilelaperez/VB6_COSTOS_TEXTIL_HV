VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Begin VB.Form FrmErroresVal 
   Caption         =   "Errores de Valorización"
   ClientHeight    =   7995
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10470
   LinkTopic       =   "Form1"
   ScaleHeight     =   7995
   ScaleWidth      =   10470
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame famDatos 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1665
      Left            =   120
      TabIndex        =   5
      Top             =   5520
      Width           =   10215
      Begin VB.TextBox TxtCodMP 
         Height          =   315
         Left            =   2280
         MaxLength       =   4
         TabIndex        =   15
         Top             =   720
         Width           =   1305
      End
      Begin VB.TextBox TxtMP 
         Height          =   315
         Left            =   3600
         MaxLength       =   50
         TabIndex        =   14
         Top             =   720
         Width           =   6255
      End
      Begin VB.TextBox TxtPrecioDol 
         Height          =   315
         Left            =   8520
         MaxLength       =   7
         TabIndex        =   12
         Top             =   1080
         Width           =   1305
      End
      Begin VB.TextBox TxtPrecioSol 
         Height          =   315
         Left            =   2280
         MaxLength       =   7
         TabIndex        =   8
         Top             =   1080
         Width           =   1305
      End
      Begin VB.TextBox TxtCodHilado 
         Height          =   315
         Left            =   2280
         TabIndex        =   7
         Top             =   360
         Width           =   1305
      End
      Begin VB.TextBox TxtHilado 
         Height          =   315
         Left            =   3600
         MaxLength       =   50
         TabIndex        =   6
         Top             =   360
         Width           =   6255
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Codigo Materia Prima :"
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   840
         Width           =   1590
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Precio a considerar Dolares : "
         Height          =   195
         Left            =   6360
         TabIndex        =   13
         Top             =   1200
         Width           =   2085
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Codigo Hilado :"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   480
         Width           =   1080
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Precio a considerar Soles : "
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   1200
         Width           =   1935
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4575
      Left            =   120
      TabIndex        =   0
      Top             =   720
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   8070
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
      Column(1)       =   "FrmErroresVal.frx":0000
      Column(2)       =   "FrmErroresVal.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmErroresVal.frx":016C
      FormatStyle(2)  =   "FrmErroresVal.frx":02A4
      FormatStyle(3)  =   "FrmErroresVal.frx":0354
      FormatStyle(4)  =   "FrmErroresVal.frx":0408
      FormatStyle(5)  =   "FrmErroresVal.frx":04E0
      FormatStyle(6)  =   "FrmErroresVal.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmErroresVal.frx":0678
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   540
      Left            =   7320
      TabIndex        =   11
      Top             =   7320
      Width           =   2955
      _ExtentX        =   5212
      _ExtentY        =   953
      Custom          =   $"FrmErroresVal.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin VB.Label LblMes 
      Alignment       =   1  'Right Justify
      BackColor       =   &H8000000A&
      BorderStyle     =   1  'Fixed Single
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
      Left            =   3360
      TabIndex        =   4
      Top             =   360
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "Mes :"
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
      Left            =   2640
      TabIndex        =   3
      Top             =   360
      Width           =   615
   End
   Begin VB.Label LblAno 
      Alignment       =   1  'Right Justify
      BackColor       =   &H8000000A&
      BorderStyle     =   1  'Fixed Single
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
      Left            =   840
      TabIndex        =   2
      Top             =   360
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Año :"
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
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   615
   End
End
Attribute VB_Name = "FrmErroresVal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sano As String
Public SMes As String

Public Sub Cargar()
Dim strSQL As String
strSQL = "costos_muestra_Errores_Asignacion_Fibras_a_Hilados '" & Sano & "','" & SMes & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("cod_hilado").Caption = "Codigo Hilado"
GridEX1.Columns("nombre_hilado").Caption = "Hilado"
GridEX1.Columns("cod_materia_prima").Caption = "Cod. Mat"
GridEX1.Columns("nombre_mat_prima").Caption = "Materia Prima"
GridEX1.Columns("cod_color").Caption = "Cod. Color"
GridEX1.Columns("nombre_color").Caption = "Color"
GridEX1.Columns("kilos_Totales").Caption = "kilos Totales"
GridEX1.Columns("Kilos_Insumo").Caption = "Kilos Insumos"
GridEX1.Columns("Precio_a_Considerar_Soles").Caption = "Precio Soles"
GridEX1.Columns("Precio_a_Considerar_Dolares").Caption = "Precio Dolares"


GridEX1.Columns("nombre_hilado").Width = 2500
GridEX1.Columns("nombre_mat_prima").Width = 2500
GridEX1.Columns("cod_materia_prima").Width = 600
GridEX1.Columns("kilos_Totales").Width = 1000
GridEX1.Columns("Kilos_Insumo").Width = 1000
GridEX1.Columns("Precio_a_Considerar_Soles").Width = 1000
GridEX1.Columns("Precio_a_Considerar_Dolares").Width = 1000

End Sub

Private Sub Form_Load()
LblAno.Caption = Sano
LblMes.Caption = SMes
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    TxtCodHilado = GridEX1.Value(GridEX1.Columns("cod_hilado").Index)
    TxtHilado = GridEX1.Value(GridEX1.Columns("nombre_hilado").Index)
    TxtCodMP = GridEX1.Value(GridEX1.Columns("cod_materia_prima").Index)
    TxtMP = GridEX1.Value(GridEX1.Columns("nombre_mat_prima").Index)
    TxtPrecioSol = GridEX1.Value(GridEX1.Columns("Precio_a_Considerar_Soles").Index)
    TxtPrecioDol = GridEX1.Value(GridEX1.Columns("Precio_a_Considerar_Dolares").Index)
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
        Case "ADICIONAR"
'            sTipo = "I"
'            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
'            limpiar
'            famDatos.Enabled = True
'            TxtCodMP.SetFocus
        Case "MODIFICAR"
        
            If GridEX1.RowCount = 0 Then Exit Sub
            sTipo = "U"
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            famDatos.Enabled = True
            TxtCodHilado.Enabled = False
            TxtHilado.Enabled = False
            TxtCodMP.Enabled = False
            TxtMP.Enabled = False
            TxtPrecioSol.Enabled = True
            TxtPrecioDol.Enabled = True
            TxtPrecioSol.SetFocus
         
        Case "ELIMINAR"
'            If GridEX1.RowCount = 0 Then Exit Sub
'            If MsgBox("Desea eliminar el registro indicado......", vbQuestion + vbYesNo) = vbNo Then Exit Sub
'            sTipo = "D"
'            GrabarDatos
'            '''''cmdBuscar_Click
'            Cargar
'            HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR/MODIFICAR"
        Case "GRABAR"
                '''HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR/MODIFICAR"
                HabilitaMant Me.MantFunc1, "MODIFICAR"
                famDatos.Enabled = False
                GrabarDatos
                ''''cmdBuscar_Click
                Cargar
                sTipo = ""
                
                ''Call GridEX1.Find(GridEX1.Columns("COD_MP").Index, jgexEqual, txtCodMP)
                Call GridEX1.Find(GridEX1.Columns("cod_hilado").Index, jgexEqual, TxtCodMP)
                If iPos = 1 Then
                   HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR"
                   
                   TxtCodHilado = GridEX1.Value(GridEX1.Columns("cod_hilado").Index)
                   TxtHilado = GridEX1.Value(GridEX1.Columns("nombre_hilado").Index)
                   TxtCodMP = GridEX1.Value(GridEX1.Columns("cod_materia_prima").Index)
                   TxtMP = GridEX1.Value(GridEX1.Columns("nombre_mat_prima").Index)
                   TxtPrecioSol = GridEX1.Value(GridEX1.Columns("Precio_a_Considerar_Soles").Index)
                   TxtPrecioDol = GridEX1.Value(GridEX1.Columns("Precio_a_Considerar_Dolares").Index)
                   sTipo = "E"
                   iPos = 0
                End If
        Case "DESHACER"
            '''HabilitaMant Me.MantFunc1, "ADICIONAR/ELIMINAR/MODIFICAR"
            HabilitaMant Me.MantFunc1, "MODIFICAR"
            famDatos.Enabled = False
            '''cmdBuscar_Click
            Cargar
        Case "SALIR"
            Unload Me
    End Select

End Sub

Private Sub GrabarDatos()
    On Error GoTo SALTO_ERROR
    
'''    If Len(Trim(TxtCodMP.Text)) = 0 Then
'''        MsgBox "Debe indicar la materia prima.....", vbExclamation
'''        Exit Sub
'''    End If
    
    strSQL = "EXEC costos_up_act_Errores_Asignacion_Fibras_a_Hilados '" & Sano & "','" & SMes & "','" & Trim(TxtCodHilado.Text) & "','" & Trim(TxtCodMP.Text) & "','" & Trim(GridEX1.Value(GridEX1.Columns("cod_color").Index)) & "','" & TxtPrecioSol.Text & "','" & TxtPrecioDol.Text & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    Exit Sub
    
SALTO_ERROR:
    ErrorHandler err, "GrabarDatos"
End Sub





Private Sub TxtPrecioDol_KeyPress(KeyAscii As Integer)

    If KeyAscii = "13" Then
        MantFunc1.SetFocus
    End If
    Call SoloNumeros(TxtPrecioDol, KeyAscii, True, 2, 7)
End Sub

Private Sub TxtPrecioSol_KeyPress(KeyAscii As Integer)

    If KeyAscii = "13" Then
        TxtPrecioDol.SetFocus
    End If
    Call SoloNumeros(TxtPrecioSol, KeyAscii, True, 2, 7)
End Sub
