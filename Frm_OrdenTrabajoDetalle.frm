VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_OrdenTrabajoDetalle 
   ClientHeight    =   7755
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   19830
   LinkTopic       =   "Form1"
   ScaleHeight     =   7755
   ScaleWidth      =   19830
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   3975
      Left            =   18120
      TabIndex        =   16
      Top             =   3480
      Width           =   1695
      Begin VB.Label lbltotalkg 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         Left            =   0
         TabIndex        =   20
         Top             =   2520
         Width           =   1695
      End
      Begin VB.Label lblCapacidad 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         Left            =   0
         TabIndex        =   19
         Top             =   600
         Width           =   1695
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackColor       =   &H00FF8080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "TOTAL KG"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   0
         TabIndex        =   18
         Top             =   2040
         Width           =   1695
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackColor       =   &H00FF8080&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CAPACIDAD MAQ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   0
         TabIndex        =   17
         Top             =   120
         Width           =   1695
      End
   End
   Begin VB.CheckBox chkTodos 
      Caption         =   "Marcar &Todos"
      Height          =   255
      Left            =   11640
      TabIndex        =   14
      Top             =   840
      Width           =   1455
   End
   Begin VB.ListBox LstPartida 
      Height          =   6105
      Left            =   120
      TabIndex        =   8
      Top             =   1560
      Width           =   1335
   End
   Begin VB.CommandButton cmdgregaPartida 
      Caption         =   "Agregar"
      Height          =   375
      Left            =   2880
      TabIndex        =   7
      Top             =   720
      Width           =   855
   End
   Begin VB.TextBox txt_partida 
      Height          =   375
      Left            =   1200
      MaxLength       =   5
      TabIndex        =   0
      Top             =   720
      Width           =   1575
   End
   Begin GridEX20.GridEX gexReqItems 
      Height          =   6120
      Left            =   1560
      TabIndex        =   1
      Top             =   1560
      Width           =   16440
      _ExtentX        =   28998
      _ExtentY        =   10795
      Version         =   "2.0"
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "Frm_OrdenTrabajoDetalle.frx":0000
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_OrdenTrabajoDetalle.frx":0182
      Column(2)       =   "Frm_OrdenTrabajoDetalle.frx":024A
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_OrdenTrabajoDetalle.frx":02EE
      FormatStyle(2)  =   "Frm_OrdenTrabajoDetalle.frx":0426
      FormatStyle(3)  =   "Frm_OrdenTrabajoDetalle.frx":04D6
      FormatStyle(4)  =   "Frm_OrdenTrabajoDetalle.frx":058A
      FormatStyle(5)  =   "Frm_OrdenTrabajoDetalle.frx":0662
      FormatStyle(6)  =   "Frm_OrdenTrabajoDetalle.frx":071A
      ImageCount      =   1
      ImagePicture(1) =   "Frm_OrdenTrabajoDetalle.frx":07FA
      PrinterProperties=   "Frm_OrdenTrabajoDetalle.frx":097C
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1710
      Left            =   18360
      TabIndex        =   15
      Top             =   1560
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   3016
      Custom          =   $"Frm_OrdenTrabajoDetalle.frx":0B54
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label lbl_des_color 
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   9600
      TabIndex        =   13
      Top             =   120
      Width           =   3495
   End
   Begin VB.Label lbl_cod_color 
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   8160
      TabIndex        =   12
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label Label6 
      Caption         =   "Color"
      Height          =   375
      Left            =   7680
      TabIndex        =   11
      Top             =   240
      Width           =   975
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "DETALLE PARTIDAS"
      Height          =   375
      Left            =   1560
      TabIndex        =   10
      Top             =   1200
      Width           =   16455
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "PARTIDAS"
      Height          =   375
      Left            =   120
      TabIndex        =   9
      Top             =   1200
      Width           =   1335
   End
   Begin VB.Label Label3 
      Caption         =   "Ingrese una Partida"
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   720
      Width           =   1095
   End
   Begin VB.Label lbl_maquina 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   3600
      TabIndex        =   5
      Top             =   120
      Width           =   3975
   End
   Begin VB.Label Label2 
      Caption         =   "Maquina"
      Height          =   255
      Left            =   2880
      TabIndex        =   4
      Top             =   240
      Width           =   975
   End
   Begin VB.Label lbl_NroOT 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   1200
      TabIndex        =   3
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "Nro OT"
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   240
      Width           =   855
   End
End
Attribute VB_Name = "Frm_OrdenTrabajoDetalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Dim rstAux As ADODB.Recordset
Dim sExito As Boolean
Dim sErr As String, sTit As String
Private Sub cmdgregaPartida_Click()
      If DevuelveCampo("SELECT dbo.Fn_BuscaOTCerrada ('" & Trim(lbl_NroOT.Caption) & "')", cCONNECT) = "S" Then MsgBox "Acción denegada, OT esta en Maquina o Terminada", vbCritical, "Atención": Exit Sub
    
      If gfVerificar_ExisteRegistroTabla("TI_ORDTRA_TINTORERIA", "Cod_Ordtra='" & txt_partida & "'", cCONNECT) = eNoExiste Then
        MsgBox "PARTIDA NO EXISTE", vbInformation, "AVISO"
        txt_partida.Text = ""
        txt_partida.SetFocus
        Exit Sub
      End If
  
    If DevuelveCampo("SELECT Cod_Color FROM Ti_OrdTra_Tintoreria WHERE Cod_OrdTra='" & Trim(txt_partida.Text) & "'", cCONNECT) <> Trim(lbl_cod_color.Caption) Then
        MsgBox "PARTIDA NO COINCIDE CON EL COLOR DE REFERENCIA PRINCIPAL", vbInformation, "AVISO"
        txt_partida.Text = ""
        txt_partida.SetFocus
        Exit Sub
    
    End If
      
    If Trim(txt_partida.Text) <> "" Then
        
        Call AgregarTemporal("I")
        If sExito = True Then
            LstPartida.AddItem txt_partida.Text
            Call VerDatosGrillaTemporal
            Call configura_grid_Temporal
            
            Call SumaKilosEditados
            txt_partida.Text = ""
            txt_partida.SetFocus
        End If
    End If
End Sub
Private Sub AgregarTemporal(ByVal sOpcion As String)
On Error GoTo ErrSalvarDatos
    sExito = True
    strSQL = "EXEC Sp_InsertaDetallePartidaTempoOT '" & sOpcion & "','" & Trim(lbl_NroOT.Caption) & "','" & Trim(txt_partida.Text) & "'"
    ExecuteSQL cCONNECT, strSQL
    
Exit Sub
ErrSalvarDatos:
sExito = False
ErrorHandler err, "SALVAR_DATOS"
End Sub
Private Sub EliminaItemTemporal(ByVal sOpcion As String, ByVal sPartida As String)
On Error GoTo ErrSalvarDatos
    
    strSQL = "EXEC Sp_EliminaPartidaTempoOT '" & Trim(lbl_NroOT.Caption) & "','" & Trim(sPartida) & "'"
    ExecuteSQL cCONNECT, strSQL
    
Exit Sub
ErrSalvarDatos:
ErrorHandler err, "SALVAR_DATOS"
End Sub
Public Sub VerDatosGrillaTemporal()
On Error GoTo hand
  
  strSQL = "Exec Sp_InsertaDetallePartidaTempoOT 'V','" & Trim(lbl_NroOT.Caption) & "'"
  Set gexReqItems.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
  configura_grid_Temporal
    
Exit Sub
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub
Public Sub configura_grid_Temporal()

gexReqItems.Columns("Id_Ot").Width = 1200
gexReqItems.Columns("Cod_Ordtra").Width = 800
gexReqItems.Columns("Num_Secuencia").Width = 500
gexReqItems.Columns("Cod_Tela").Width = 1200
gexReqItems.Columns("Des_Tela").Width = 4200
gexReqItems.Columns("Kgs_Asignados").Width = 1500
gexReqItems.Columns("Kgs_Asignados_Editado").Width = 1500
gexReqItems.Columns("Sel").Width = 500
gexReqItems.Columns("Sel").ColumnType = jgexCheckBox


gexReqItems.Columns("Cod_Comb").EditType = jgexEditNone
gexReqItems.Columns("Cod_Talla").EditType = jgexEditNone
gexReqItems.Columns("Id_Ot").EditType = jgexEditNone
gexReqItems.Columns("Cod_Ordtra").EditType = jgexEditNone
gexReqItems.Columns("Num_Secuencia").EditType = jgexEditNone
gexReqItems.Columns("Cod_Tela").EditType = jgexEditNone
gexReqItems.Columns("Des_Tela").EditType = jgexEditNone
gexReqItems.Columns("Kgs_Asignados").EditType = jgexEditNone
gexReqItems.Columns("Kgs_Asignados_Editado").ColumnType = jgexIconAndText
gexReqItems.Columns("Kgs_Asignados_Editado").DefaultIcon = 1



End Sub
Public Sub CargarPartida()
Dim i As Integer, iRow As Integer, x As Integer
Dim sex As Boolean
 With gexReqItems
     iRow = .RowCount
     .MoveFirst
     For i = 1 To iRow
                sex = False
                For x = 0 To iRow - 1
                    If LstPartida.List(x) = .Value(.Columns("Cod_OrdTra").Index) Then
                        sex = True
                    End If
                Next x
                
                If sex = False Then
                    LstPartida.AddItem (.Value(.Columns("Cod_OrdTra").Index))
                End If

         
         .MoveNext
     Next
  End With
End Sub

Public Sub DevuelvePesoOT(ByVal sId_OT As String)
lbltotalkg.Caption = DevuelveCampo("Select ISNULL(Sum(Kgs_Asignados_Editado),0) as PesoOT From Ti_TempOTTintoreria Where Id_ot='" & sId_OT & "'", cCONNECT)
End Sub


Private Sub Form_Load()

End Sub

Private Sub gexReqItems_LostFocus()
Call SumaKilosEditados
End Sub

Private Sub gexReqItems_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
 'Select Case ColIndex

'        Case Is = gexReqItems.Columns("Kgs_Asignados_Editado").Index

                Call SumaKilosEditados

'End Select
End Sub

Private Sub LstPartida_DblClick()
If DevuelveCampo("SELECT dbo.Fn_BuscaOTCerrada ('" & Trim(lbl_NroOT.Caption) & "')", cCONNECT) = "S" Then MsgBox "Acción denegada, OT esta en Maquina o Terminada", vbCritical, "Atención": Exit Sub

If MsgBox("¿Desea eliminar de la lista la siguiente partida?", vbQuestion + vbYesNo, "Pregunta") = vbYes Then
    Call EliminaItemTemporal("D", LstPartida.List(LstPartida.ListIndex)) '--ELIMINAMOS DE LA TABLA TEMPORAL EN LA BD
    LstPartida.RemoveItem (LstPartida.ListIndex) '---REMOVEMOS DEL LISTBOX
    
    Call VerDatosGrillaTemporal
    Call configura_grid_Temporal
    Call SumaKilosEditados
    'Call DevuelvePesoOT(lbl_NroOT.Caption)
End If
End Sub

Private Sub txt_partida_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then cmdgregaPartida_Click
End Sub
Private Sub chkTodos_Click()
    Set rstAux = gexReqItems.ADORecordset.Clone
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            
            !Sel = chkTodos
            
            .MoveNext
        Loop
    End With
    Set gexReqItems.ADORecordset = rstAux
    configura_grid_Temporal
End Sub
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    
    Case "GRABAR"
    If DevuelveCampo("SELECT dbo.Fn_BuscaOTCerrada ('" & Trim(lbl_NroOT.Caption) & "')", cCONNECT) = "S" Then MsgBox "Acción denegada, OT esta en Maquina o Terminada", vbCritical, "Atención": Exit Sub
    
    If MsgBox("¿Desea Guardar los datos?", vbQuestion + vbYesNo, "Pregunta") = vbYes Then
        Call SumaKilosEditados
        If Trim(lblCapacidad.Caption) = "" Then lblCapacidad.Caption = 0
        If Trim(lbltotalkg.Caption) = "" Then lbltotalkg.Caption = 0
        If gexReqItems.RowCount = 0 Then MsgBox "No existen registros que guardar", vbCritical, "Atención": Exit Sub
        
        If CDbl(lblCapacidad.Caption) < CDbl(lbltotalkg.Caption) Then
            MsgBox "EL total de kilos de la OT debe ser menor o igual a la capacidad de la maquina", vbCritical, "Atención"
            Exit Sub
        Else
            Call ActualizaPesosTemporal
            MsgBox "Se guardaron los datos satisfactoriamente", vbInformation, "Información"
        End If
        
                
    End If
        
    Case "ELIMINAREGISTRO"
    If DevuelveCampo("SELECT dbo.Fn_BuscaOTCerrada ('" & Trim(lbl_NroOT.Caption) & "')", cCONNECT) = "S" Then MsgBox "Acción denegada, OT esta en Maquina o Terminada", vbCritical, "Atención": Exit Sub
    
        Call EliminaPorItemTemporal
        Call VerDatosGrillaTemporal
        Call configura_grid_Temporal
        LstPartida.Clear
        Call CargarPartida
        Call SumaKilosEditados
        
    Case "SALIR"
        If MsgBox("¿Desea Salir?", vbQuestion + vbYesNo, "Pregunta") = vbYes Then
        Unload Me
        End If
    End Select
    
End Sub
Public Sub SumaKilosEditados()
Dim cntAux As New ADODB.Connection
Dim dSumaTotal As Double
           
    dSumaTotal = 0
    lbltotalkg.Caption = 0
    
    If gexReqItems.Row < 1 Then Exit Sub

    gexReqItems.Update

    Set rstAux = gexReqItems.ADORecordset.Clone

    
    Screen.MousePointer = 11
    
    cntAux.Open cCONNECT
    cntAux.BeginTrans

    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            
                 dSumaTotal = dSumaTotal + !Kgs_Asignados_Editado
               
            
        .MoveNext
        Loop
    End With
    cntAux.CommitTrans
    cntAux.Close: Set cntAux = Nothing
    
   Screen.MousePointer = 0
   
   lbltotalkg.Caption = dSumaTotal

End Sub

Private Sub ActualizaPesosTemporal()
On Error GoTo ErrOtCab

Dim cntAux As New ADODB.Connection

    sTit = "Guardar Datos Detalle OT Tintorería"
           
    If gexReqItems.Row < 1 Then Exit Sub

    gexReqItems.Update

    Set rstAux = gexReqItems.ADORecordset.Clone

    
    Screen.MousePointer = 11
    
    cntAux.Open cCONNECT
    cntAux.BeginTrans

    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            
                 
                    strSQL = "EXEC Sp_InsertaDetallePartidaTempoOT 'U','" & !Id_Ot & _
                     "', '" & !Cod_OrdTra & "','" & !Num_Secuencia & "'," & !Kgs_Asignados_Editado & ""

                    Call ExecuteSQL(cCONNECT, strSQL)
                
            
        .MoveNext
        Loop
    End With
    cntAux.CommitTrans
    cntAux.Close: Set cntAux = Nothing
    
   Screen.MousePointer = 0

Exit Sub
ErrOtCab:
    sErr = err.Description
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub
Private Sub EliminaPorItemTemporal()
On Error GoTo ErrOtCab

Dim cntAux As New ADODB.Connection
           
    sTit = "Elimina Datos Detalle OT Tintorería"
  
    If gexReqItems.Row < 1 Then Exit Sub

    gexReqItems.Update

    Set rstAux = gexReqItems.ADORecordset.Clone

    
    Screen.MousePointer = 11
    
    cntAux.Open cCONNECT
    cntAux.BeginTrans

    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            
                 If !Sel Then
                    strSQL = "EXEC Sp_InsertaDetallePartidaTempoOT 'D','" & !Id_Ot & _
                     "', '" & !Cod_OrdTra & "','" & !Num_Secuencia & "'"
 
                    Call ExecuteSQL(cCONNECT, strSQL)
                End If
            
        .MoveNext
        Loop
    End With
    cntAux.CommitTrans
    cntAux.Close: Set cntAux = Nothing
    
   Screen.MousePointer = 0
   
Exit Sub
ErrOtCab:
    sErr = err.Description
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub
