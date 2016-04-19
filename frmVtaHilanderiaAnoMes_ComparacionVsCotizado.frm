VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmVtaHilanderiaAnoMes_ComparacionVsCotizado 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Comparación Costos Vs Cotizado"
   ClientHeight    =   7260
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9615
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7260
   ScaleWidth      =   9615
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame famActualizarCotizado 
      BorderStyle     =   0  'None
      Height          =   2140
      Left            =   2460
      TabIndex        =   8
      Top             =   2280
      Visible         =   0   'False
      Width           =   4355
      Begin VB.CommandButton cmdCancelar 
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2970
         TabIndex        =   19
         Top             =   1650
         Width           =   1125
      End
      Begin VB.CommandButton cmdAceptar 
         Caption         =   "&Aceptar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1830
         TabIndex        =   18
         Top             =   1650
         Width           =   1125
      End
      Begin VB.TextBox txtCotizado 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1170
         MaxLength       =   7
         TabIndex        =   16
         Top             =   1110
         Width           =   855
      End
      Begin VB.TextBox txtGrupo 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Height          =   285
         Left            =   1170
         TabIndex        =   15
         Top             =   810
         Width           =   2895
      End
      Begin VB.TextBox txtHilado 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Height          =   285
         Left            =   1170
         TabIndex        =   14
         Top             =   510
         Width           =   2895
      End
      Begin VB.TextBox txtCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         Height          =   285
         Left            =   1170
         TabIndex        =   13
         Top             =   210
         Width           =   2895
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Height          =   45
         Left            =   240
         TabIndex        =   17
         Top             =   1500
         Width           =   3825
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Cotizado"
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
         TabIndex        =   12
         Top             =   1155
         Width           =   840
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Grupo"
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
         TabIndex        =   11
         Top             =   855
         Width           =   585
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Hilado"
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
         TabIndex        =   10
         Top             =   555
         Width           =   615
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Cliente"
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
         TabIndex        =   9
         Top             =   255
         Width           =   675
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H00E0E0E0&
         BackStyle       =   1  'Opaque
         BorderWidth     =   2
         Height          =   2085
         Left            =   30
         Top             =   30
         Width           =   4305
      End
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   645
      Left            =   0
      TabIndex        =   1
      Top             =   -90
      Width           =   9615
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "&Buscar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   8370
         TabIndex        =   7
         Top             =   180
         Width           =   1155
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   690
         TabIndex        =   4
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   2160
         MaxLength       =   2
         TabIndex        =   3
         Top             =   240
         Width           =   525
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año"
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
         Left            =   180
         TabIndex        =   6
         Top             =   285
         Width           =   375
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Mes"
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
         Left            =   1710
         TabIndex        =   5
         Top             =   285
         Width           =   375
      End
   End
   Begin GridEX20.GridEX grxDatos 
      Height          =   6105
      Left            =   0
      TabIndex        =   0
      Top             =   570
      Width           =   9615
      _ExtentX        =   16960
      _ExtentY        =   10769
      Version         =   "2.0"
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmVtaHilanderiaAnoMes_ComparacionVsCotizado.frx":0000
      Column(2)       =   "frmVtaHilanderiaAnoMes_ComparacionVsCotizado.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmVtaHilanderiaAnoMes_ComparacionVsCotizado.frx":016C
      FormatStyle(2)  =   "frmVtaHilanderiaAnoMes_ComparacionVsCotizado.frx":02A4
      FormatStyle(3)  =   "frmVtaHilanderiaAnoMes_ComparacionVsCotizado.frx":0354
      FormatStyle(4)  =   "frmVtaHilanderiaAnoMes_ComparacionVsCotizado.frx":0408
      FormatStyle(5)  =   "frmVtaHilanderiaAnoMes_ComparacionVsCotizado.frx":04E0
      FormatStyle(6)  =   "frmVtaHilanderiaAnoMes_ComparacionVsCotizado.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmVtaHilanderiaAnoMes_ComparacionVsCotizado.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   3130
      TabIndex        =   2
      Top             =   6690
      Width           =   6480
      _ExtentX        =   11430
      _ExtentY        =   1005
      Custom          =   $"frmVtaHilanderiaAnoMes_ComparacionVsCotizado.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1600
      ControlHeigth   =   550
      ControlSeparator=   10
   End
End
Attribute VB_Name = "frmVtaHilanderiaAnoMes_ComparacionVsCotizado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSQL As String

Private Sub Form_Load()
    Dim sSeguridad As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    FunctButt1.FunctionsUser = sSeguridad
End Sub

Private Sub Form_Activate()
    If grxDatos.RowCount = 0 Then txtAno.SetFocus _
    Else grxDatos.SetFocus
End Sub

Private Sub txtAno_GotFocus()
    SelectionText txtAno
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtMes.SetFocus
End Sub

Private Sub txtMes_GotFocus()
    SelectionText txtMes
End Sub

Private Sub txtMes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdBuscar.SetFocus
End Sub

Private Sub cmdBuscar_Click()
    Call BuscarDatos(False)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(Trim(ActionName))
        Case "ACTCOT": Call ActualizarCotizacion
        Case "ENVIAR": Call EnviarCotizadoResultados
        Case "IMPRIMIR": Call Imprimir
        Case "SALIR": Unload Me
    End Select
End Sub

'************************************************************************************************************************************************************************************************************************
'==> ACTUALIZAR COTIZADO
'************************************************************************************************************************************************************************************************************************
Private Sub txtCotizado_GotFocus()
    SelectionText txtCotizado
End Sub

Private Sub txtCotizado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdAceptar.SetFocus _
    Else Call SoloNumeros(txtCotizado, KeyAscii, True, 2, 4)
End Sub

Private Sub cmdAceptar_Click()
    On Error GoTo SALTO_ERROR
    strSQL = "EXEC CO_ACTUALIZA_COTIZADO_MENSUAL_HILANDERIA '" & txtCliente.Text & "', '" & txtHilado.Text & "', '" & txtGrupo.Text & "', " & CStr(Val(txtCotizado.Text))
       
    Dim oRs As New Recordset
    Dim sRPTA As String
    Dim sOP As String
    
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    sRPTA = oRs.Fields("RPTA")
    sOP = oRs.Fields("OP")
    
    Select Case UCase(sRPTA)
        Case "S"
            MsgBox "Valor Cotizado actualizado satisfactoriamente.....", vbInformation, Me.Caption
            Call cmdBuscar_Click
            Dim sCLAVE As String
            sCLAVE = txtCliente & txtHilado & txtGrupo
            Call grxDatos.Find(grxDatos.Columns("CLAVE_MIXTA").Index, jgexEqual, sCLAVE)
            Call cmdCancelar_Click
        Case "N"
            MsgBox "El valor cotizado no pudo ser actualizado....." & vbNewLine & Chr(13) & _
                   "Cliente  : " & txtCliente.Text & vbNewLine & _
                   "Hilado   : " & txtHilado.Text & vbNewLine & _
                   "Grupo   : " & txtGrupo.Text & vbNewLine & Chr(13) & _
                   "OP                    ==>  " & sOP & vbNewLine & _
                   "Valor cotizado  ==>  " & txtCotizado.Text, vbExclamation, Me.Caption
            grxDatos.SetFocus
    End Select
    Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Private Sub cmdCancelar_Click()
    txtCliente.Text = ""
    txtHilado.Text = ""
    txtGrupo.Text = ""
    txtCotizado.Text = ""
    famActualizarCotizado.Visible = False
    grxDatos.SetFocus
End Sub

'************************************************************************************************************************************************************************************************************************
'==> PROCEDIMIENTOS DE USUARIO
'************************************************************************************************************************************************************************************************************************
Private Sub ActualizarCotizacion()
    If grxDatos.RowCount = 0 Then Exit Sub
    On Error GoTo SALTO_ERROR
    famActualizarCotizado.Visible = True
    txtCliente.Text = grxDatos.Value(grxDatos.Columns("CLIENTE").Index)
    txtHilado.Text = grxDatos.Value(grxDatos.Columns("COD_HILADO").Index)
    txtGrupo.Text = grxDatos.Value(grxDatos.Columns("GRUPO").Index)
    txtCotizado.Text = grxDatos.Value(grxDatos.Columns("COTIZADO").Index)
    txtCotizado.SetFocus
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Private Sub EnviarCotizadoResultados()
    On Error GoTo SALTO_ERROR
    Dim iLenAno As Byte, iLenMes As Byte
    
    iLenAno = Len(Trim(txtAno))
    iLenMes = Len(Trim(txtMes))
    
    If iLenAno = 0 Then
        MsgBox "Ingrese el año para poder realizar la consulta.....", vbExclamation, Me.Caption
        txtAno.SetFocus
        Exit Sub
    End If
    If iLenMes = 0 Then
        MsgBox "Ingrese el mes para poder realizar la consulta.....", vbExclamation, Me.Caption
        txtMes.SetFocus
        Exit Sub
    End If
    
    If MsgBox("Desea enviar los valores cotizados a" & vbNewLine & _
              "[ESTADOS RESULTADOS].....", vbQuestion + vbYesNo, Me.Caption) = vbNo Then Exit Sub
    
    strSQL = "EXEC COSTOS_GENERA_INFORMACION_PRECIOS_TRANSFERENCIA_HILANDERIA_MENSUAL '" & txtAno.Text & "', '" & txtMes.Text & "', 'V'"
    Call ExecuteSQL(cCONNECT, strSQL)
    strSQL = "EXEC COSTOS_GENERA_INFORMACION_PRECIOS_TRANSFERENCIA_HILANDERIA_MENSUAL '" & txtAno.Text & "', '" & txtMes.Text & "', 'C'"
    Call ExecuteSQL(cCONNECT, strSQL)
    
    MsgBox "Proceso realizado satisfactoriamente.....", vbInformation, Me.Caption
    If grxDatos.RowCount = 0 Then txtAno.SetFocus _
    Else grxDatos.SetFocus
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub

Private Sub Imprimir()
    If grxDatos.RowCount = 0 Then Exit Sub
    On Error GoTo SALTO_ERROR
    
    Dim rs As New ADODB.Recordset
    Dim oo As Object
    Dim sRutaLogo As String
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptVtaHilanderiaAnoMes3.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", txtAno, txtMes, cCONNECT, sRutaLogo
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    
    Exit Sub
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
    Screen.MousePointer = vbNormal
End Sub

Public Sub BuscarDatos(ByVal blSW_Evento_Load As Boolean)
    On Error GoTo SALTO_ERROR
    Dim iLenAno As Byte, iLenMes As Byte
    
    iLenAno = Len(Trim(txtAno))
    iLenMes = Len(Trim(txtMes))
    
    Select Case blSW_Evento_Load
        Case True
            If (iLenAno > 0 And iLenMes > 0) = False Then Exit Sub
        Case False
            If iLenAno = 0 Then
                MsgBox "Ingrese el año para poder realizar la consulta.....", vbExclamation, Me.Caption
                txtAno.SetFocus
                Exit Sub
            End If
            If iLenMes = 0 Then
                MsgBox "Ingrese el mes para poder realizar la consulta.....", vbExclamation, Me.Caption
                txtMes.SetFocus
                Exit Sub
            End If
    End Select
        
    strSQL = "EXEC COSTOS_HILADOS_ENVIADOS_EXPORTACION_ANO_MES_COSTOS_PROMEDIOS_CLIENTE '" & txtAno.Text & "', '" & txtMes.Text & "'"
    Set grxDatos.ADORecordset = CargarRecordSetDesconectadoLOCAL(strSQL, cCONNECT)
    grxDatos.Columns("CLAVE_MIXTA").Visible = False
    
    If blSW_Evento_Load = False Then
        If grxDatos.RowCount = 0 Then txtAno.SetFocus _
        Else grxDatos.SetFocus
    End If
    Exit Sub
    
SALTO_ERROR:
    MsgBox err.Description, vbCritical, Me.Caption
End Sub


Private Function CargarRecordSetDesconectadoLOCAL(ByVal sSql As String, ByVal cCONNECT As String) As ADODB.Recordset
Dim rsBD As ADODB.Recordset
Dim rsGridEx As ADODB.Recordset
Dim ofield As Object
Dim oCon As ADODB.Connection

    Set oCon = New ADODB.Connection
    
    oCon.CursorLocation = adUseClient
    oCon.Open cCONNECT
    oCon.CommandTimeout = 900
    
    Set rsBD = New ADODB.Recordset
    Set rsBD.ActiveConnection = oCon
     
    rsBD.CursorLocation = adUseClient
    rsBD.CursorType = adOpenStatic
    
    rsBD.Open sSql

    Set rsGridEx = New ADODB.Recordset
    rsGridEx.CursorLocation = adUseClient
    Set rsGridEx.ActiveConnection = Nothing

    For Each ofield In rsBD.Fields
        If RTrim(ofield.Name) <> "" Then
            rsGridEx.Fields.Append ofield.Name, ofield.Type, ofield.DefinedSize, adFldIsNullable
            rsGridEx.Fields(ofield.Name).NumericScale = rsBD.Fields(ofield.Name).NumericScale
            rsGridEx.Fields(ofield.Name).DefinedSize = rsBD.Fields(ofield.Name).DefinedSize
            rsGridEx.Fields(ofield.Name).Precision = rsBD.Fields(ofield.Name).Precision
        End If
    Next
    rsGridEx.Fields.Append "CLAVE_MIXTA", adVarChar, 200, adFldIsNullable
    rsGridEx.Open
           
    If rsBD.RecordCount Then
        rsBD.MoveFirst
        Do While Not rsBD.EOF
            rsGridEx.AddNew
            For Each ofield In rsBD.Fields
                If RTrim(ofield.Name) <> "" Then
                    rsGridEx.Fields(ofield.Name).Value = FixData(rsBD.Fields(ofield.Name).Value, rsBD.Fields(ofield.Name))
                End If
            Next
            rsGridEx.Fields("CLAVE_MIXTA").Value = rsBD.Fields("CLIENTE").Value & rsBD.Fields("COD_HILADO").Value & rsBD.Fields("GRUPO").Value
            rsGridEx.Update
            rsBD.MoveNext
        Loop
    End If
    Set CargarRecordSetDesconectadoLOCAL = rsGridEx
End Function
