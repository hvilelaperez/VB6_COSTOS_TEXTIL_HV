VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmManTipoCambio 
   Caption         =   "Mantenimiento de Tipo de Cambio"
   ClientHeight    =   3765
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7710
   LinkTopic       =   "Form1"
   ScaleHeight     =   3765
   ScaleWidth      =   7710
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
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
      Height          =   660
      Left            =   0
      TabIndex        =   19
      Top             =   0
      Width           =   7680
      Begin MSComCtl2.DTPicker DTFecha 
         Height          =   300
         Left            =   810
         TabIndex        =   20
         Top             =   210
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         Format          =   58130433
         CurrentDate     =   37504
      End
      Begin VB.Label Label8 
         Caption         =   "Fecha :"
         Height          =   255
         Left            =   150
         TabIndex        =   21
         Top             =   255
         Width           =   1155
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Tipo de Cambio Dólares a Soles"
      Height          =   855
      Left            =   0
      TabIndex        =   12
      Top             =   720
      Width           =   7680
      Begin VB.TextBox TxtCambio 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   840
         TabIndex        =   15
         Text            =   "0"
         Top             =   320
         Width           =   975
      End
      Begin VB.TextBox TxtVenta 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2640
         TabIndex        =   14
         Text            =   "0"
         Top             =   320
         Width           =   975
      End
      Begin VB.TextBox TxtCompra 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4560
         TabIndex        =   13
         Text            =   "0"
         Top             =   320
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Cambio :"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Venta :"
         Height          =   255
         Left            =   2040
         TabIndex        =   17
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label3 
         Caption         =   "Compra :"
         Height          =   255
         Left            =   3840
         TabIndex        =   16
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Tipo de Cambio Otras de Monedas a Soles"
      Height          =   1395
      Left            =   0
      TabIndex        =   0
      Top             =   1650
      Width           =   7680
      Begin VB.TextBox txtMarcos 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4560
         TabIndex        =   5
         Text            =   "0"
         Top             =   320
         Width           =   975
      End
      Begin VB.TextBox txtFrancos 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2670
         TabIndex        =   4
         Text            =   "0"
         Top             =   320
         Width           =   975
      End
      Begin VB.TextBox txtEuros 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   825
         TabIndex        =   3
         Text            =   "0"
         Top             =   320
         Width           =   975
      End
      Begin VB.TextBox txtYen 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   6525
         TabIndex        =   2
         Text            =   "0"
         Top             =   320
         Width           =   975
      End
      Begin VB.TextBox txtEurosCompra 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   825
         TabIndex        =   1
         Text            =   "0"
         Top             =   795
         Width           =   975
      End
      Begin VB.Label Label4 
         Caption         =   "Marcos Alemanes:"
         Height          =   405
         Left            =   3840
         TabIndex        =   10
         Top             =   360
         Width           =   750
      End
      Begin VB.Label Label5 
         Caption         =   "Francos Suizos:"
         Height          =   405
         Left            =   2010
         TabIndex        =   9
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label6 
         Caption         =   "Euros - Venta:"
         Height          =   450
         Left            =   120
         TabIndex        =   8
         Top             =   300
         Width           =   735
      End
      Begin VB.Label Label7 
         Caption         =   "Yen:"
         Height          =   405
         Left            =   5805
         TabIndex        =   7
         Top             =   405
         Width           =   750
      End
      Begin VB.Label Label9 
         Caption         =   "Euros - Compra:"
         Height          =   435
         Left            =   120
         TabIndex        =   6
         Top             =   765
         Width           =   735
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   2640
      TabIndex        =   11
      Top             =   3180
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmManTipoCambio.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   255
      TabIndex        =   22
      Top             =   4605
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~ACTUALIZAR~Verdadero~Verdadero~&Actualizar~0~0~1~~0~Falso~Falso~&Actualizar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmManTipoCambio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public oParent As Object
Public sAccion As String

Private Sub DTFecha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub Form_Load()
    Dim sSeguridad As String
    
    DTFecha.Value = Date
    'sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    
    'Me.FunctButt3.FunctionsUser = sSeguridad
    'If InStr(sSeguridad, "ACTUALIZAR") <> 0 Then
    '    Frame2.Enabled = True
    '    Me.FunctButt2.Visible = True
    'Else
    '    Frame2.Enabled = False
    '    Me.FunctButt2.Visible = False
    'End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim Reg As ADODB.Recordset
On Error GoTo hand

'Set Reg = New ADODB.Recordset
'Reg.ActiveConnection = cCONNECT
'Reg.CursorLocation = adUseClient

'Reg.Open "select * from CN_TipoCambio where fecha='" & DTFecha.Value & "'"
'If Reg.RecordCount Then
'    TxtCambio.Text = Reg("tipo_cambio")
'    TxtVenta.Text = Reg("Tipo_venta")
'    TxtCompra.Text = Reg("Tipo_compra")
'Else
'    MsgBox "No existen tipos de cambio con la fecha seleccionada", vbInformation, Me.Caption
'    TxtCambio.Text = ""
'    TxtVenta.Text = ""
'    TxtCompra.Text = ""
'End If
'Set Reg = Nothing

Exit Sub
hand:
    ErrorHandler err, "Buscar"
    Set Reg = Nothing
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Salvar_Datos
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub TxtCambio_GotFocus()
    SelectionText TxtCambio
End Sub

Private Sub TxtCambio_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(TxtCambio, KeyAscii, True, 4, 5)
    End If
End Sub

Private Sub TxtCompra_GotFocus()
    SelectionText TxtCompra
End Sub

Private Sub TxtCompra_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(TxtCompra, KeyAscii, True, 4, 5)
    End If
End Sub

Private Sub txtEuros_GotFocus()
    SelectionText txtEuros
End Sub

Private Sub txtEuros_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(txtEuros, KeyAscii, True, 4, 5)
    End If
End Sub

Private Sub txtEurosCompra_GotFocus()
    SelectionText txtEurosCompra
End Sub

Private Sub txtEurosCompra_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(txtEurosCompra, KeyAscii, True, 4, 5)
    End If
End Sub

Private Sub txtFrancos_GotFocus()
    SelectionText txtFrancos
End Sub

Private Sub txtFrancos_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(txtFrancos, KeyAscii, True, 4, 5)
    End If
End Sub

Private Sub txtMarcos_GotFocus()
    SelectionText txtMarcos
End Sub

Private Sub txtMarcos_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(txtMarcos, KeyAscii, True, 4, 5)
    End If
End Sub

Private Sub TxtVenta_GotFocus()
    SelectionText TxtVenta
End Sub

Private Sub TxtVenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(TxtVenta, KeyAscii, True, 4, 5)
    End If
End Sub

Private Sub Salvar_Datos()
Dim ssql As String

On Error GoTo hand
    ssql = "UP_MAN_CN_TIPOCAMBIO_ALL '$','$',$,$,$,'$' ,'$',$,$,$,$ , $"
    ssql = VBsprintf(ssql, sAccion, DTFecha.Value, TxtCambio.Text, TxtVenta.Text, TxtCompra.Text, vusu, ComputerName, txtEuros.Text, txtFrancos.Text, txtMarcos.Text, txtYen.Text, txtEurosCompra.Text)
    ExecuteCommandSQL cCONNECT, ssql
'    If vemp = "01" Then cmdTransmitir
    'If vemp = "01" Then cmdTransmitir_SLIN
    MsgBox "Datos actualizados", vbInformation, "Tipo Cambio"
    Unload Me
    
Exit Sub
hand:
    ErrorHandler err, "SALVAR_DATOS"
    
End Sub

Private Sub cmdTransmitir()

On Error GoTo ErrTransmitir

Dim ssql As String
Dim Rs_DATOSDBF_ACTUALIZA As New ADODB.Recordset
Dim sDBFCONTABHIAL As String
Dim cCONNECTDBF As String
        
    Screen.MousePointer = vbHourglass

    sDBFCONTABHIAL = "F:\HIALPESA\OFICINA\VENTAS\VENT2001"
    cCONNECTDBF = "Driver={Microsoft dBASE Driver (*.dbf)};DriverID=277;DEFAULTDIR= $;Database=$"
    cCONNECTDBF = VBsprintf(cCONNECTDBF, sDBFCONTABHIAL, sDBFCONTABHIAL)
    
    Rs_DATOSDBF_ACTUALIZA.LockType = adLockOptimistic
    Rs_DATOSDBF_ACTUALIZA.ActiveConnection = cCONNECTDBF
    ssql = "SELECT * FROM VTC_A WHERE MONEDA = '01' AND MES ='" & Format(Month(DTFecha), "00") & "' AND ANO ='" & Format(DTFecha, "yy") & "'"
    Rs_DATOSDBF_ACTUALIZA.Open ssql
    
    With Rs_DATOSDBF_ACTUALIZA
      If Not (.BOF And .EOF) Then
        .Fields("IMP" & Format(Day(DTFecha), "00")).Value = TxtVenta
        .Fields("COM" & Format(Day(DTFecha), "00")).Value = TxtCompra
        .Update
      End If
    End With
      
    Rs_DATOSDBF_ACTUALIZA.Close
    Set Rs_DATOSDBF_ACTUALIZA = Nothing
    
    Screen.MousePointer = vbDefault
    
    Exit Sub
    
    Resume
    
ErrTransmitir:
    
       
    If err.Number = -2147467259 Then
        Resume Next
    End If
    
    Screen.MousePointer = vbDefault

    ErrorHandler err, "TRANSMISION A DBF"
End Sub



Private Sub cmdTransmitir_SLIN()

'On Error GoTo ErrTransmitir
'Dim mRs As ADODB.Recordset
'Dim iCount As Long
'
''Set mRs = GetDataSet(cCONNECT, "EXEC SM_TRANSFERENCIA_TIPODECAMBIO_SLIN '" & DTFecha & "','" & vusu & "'")
'If Not mRs Is Nothing Then
'    'iCount = DevuelveCampo("select COUNT(*) from " & sPrefijoTablaASIENTOSLIM & "FACAMBIO_MONEDA WHERE CODIGO = '" & mRs!Codigo & "'", sSLIMConnect)
'
'    'If iCount = 0 Then
'    '    GeneraInterfase_TIPODECAMBIO DTFecha, "I"
'    'Else
'    '    GeneraInterfase_TIPODECAMBIO DTFecha, "U"
'    'End If
'
'    mRs.Close
'End If
'Set mRs = Nothing
'
'
'Exit Sub
'ErrTransmitir:
'
'
'    If Err.Number = -2147467259 Then
'        Resume Next
'    End If
'
'    Screen.MousePointer = vbDefault
'
'    ErrorHandler Err, "TRANSMISION A DBF"
End Sub


Public Sub GeneraInterfase_TIPODECAMBIO(ByVal SFECHA As String, strOpcion As String)
'Dim sDescError As String
'On Error GoTo errx
'
'Dim sSQL As String
'
'EjecutaCadenaSLIM sPrefijoTablaASIENTOSLIM & "FACAMBIO_MONEDA", "SM_TRANSFERENCIA_TIPODECAMBIO_SLIN  '" & sFecha & "','" & vusu & "'", cCONNECT, strOpcion, 1
'
'
'Exit Sub
'errx:
'    sDescError = Err.Description
'    errores Err.Number
'    ExecuteCommandSQL cCONNECT, "Cn_Man__Errores_Interfase_Slim '030" & "','','','" & "" & "','','" & vusu & "','" & ComputerName & "','" & sDescError & "'"
    
End Sub




Public Function EjecutaCadenaSLIM(ByVal StrTabla As String, ByVal strSQL As String, ByVal cCONNECT As String, strOption As String, IntNumberKey As Integer) As String

'Dim rsBD As ADODB.Recordset
'Dim ofield As Object
'Dim oCon As ADODB.Connection
'Dim strCadena As String, i As Integer
'
'    Set oCon = New ADODB.Connection
'
'    oCon.CursorLocation = adUseClient
'    oCon.Open cCONNECT
'    oCon.CommandTimeout = 900
'
'    Set rsBD = New ADODB.Recordset
'    Set rsBD.ActiveConnection = oCon
'
'    rsBD.CursorLocation = adUseClient
'    rsBD.CursorType = adOpenStatic
'
'    rsBD.Open strSQL
'
'   Do While Not rsBD.EOF
'
'        Select Case strOption
'          Case Is = "I"
'
'            strCadena = "INSERT INTO " & UCase(StrTabla) & "("
'
'            For Each ofield In rsBD.Fields
'              strCadena = strCadena + UCase(ofield.Name) & ","
'            Next
'
'            strCadena = Mid(strCadena, 1, Len(strCadena) - 1)
'            strCadena = strCadena & ") VALUES ('"
'
'            For Each ofield In rsBD.Fields
'               If UCase(ofield.Type) = 3 And FixNulos(rsBD.Fields(ofield.Name).Value, vbString) = "" Then
'                   strCadena = strCadena & "" & "','"
'               Else
'                   strCadena = strCadena & RTrim(CStr(FixData(rsBD.Fields(ofield.Name).Value, rsBD.Fields(ofield.Name)))) & "','"
'               End If
'            Next
'
'            strCadena = Mid(strCadena, 1, Len(strCadena) - 2)
'            strCadena = strCadena & ")"
'
'          Case Is = "U"
'
'            strCadena = "UPDATE " & UCase(StrTabla) & " SET "
'
'            i = 0
'
'            For Each ofield In rsBD.Fields
'              i = i + 1
'              If i > IntNumberKey Then
'                If UCase(ofield.Type) = 3 And FixNulos(rsBD.Fields(ofield.Name).Value, vbString) = "" Then
'                   strCadena = strCadena + UCase(ofield.Name) & "='" & "" & "',"
'                Else
'                   strCadena = strCadena + UCase(ofield.Name) & "='" & RTrim(CStr(FixData(rsBD.Fields(ofield.Name).Value, rsBD.Fields(ofield.Name)))) & "',"
'                End If
'              End If
'            Next
'            strCadena = Mid(strCadena, 1, Len(strCadena) - 1)
'
'            strCadena = strCadena & " WHERE "
'
'            i = 0
'
'            For Each ofield In rsBD.Fields
'              i = i + 1
'              If i <= IntNumberKey Then
'                If UCase(ofield.Type) = 3 And FixNulos(rsBD.Fields(ofield.Name).Value, vbString) = "" Then
'                   strCadena = strCadena + UCase(ofield.Name) & "='" & "" & "' AND "
'                Else
'                   strCadena = strCadena + UCase(ofield.Name) & "='" & RTrim(CStr(FixData(rsBD.Fields(ofield.Name).Value, rsBD.Fields(ofield.Name)))) & "' AND "
'                End If
'              End If
'            Next
'
'            strCadena = Mid(strCadena, 1, Len(strCadena) - 5)
'
'          Case Is = "D"
'
'            strCadena = "DELETE FROM " & UCase(StrTabla) & " WHERE "
'
'            i = 0
'
'            For Each ofield In rsBD.Fields
'              i = i + 1
'              If i <= IntNumberKey Then
'                If UCase(ofield.Type) = 3 And FixNulos(rsBD.Fields(ofield.Name).Value, vbString) = "" Then
'                   strCadena = strCadena + UCase(ofield.Name) & "='" & "" & "' AND "
'                Else
'                   strCadena = strCadena + UCase(ofield.Name) & "='" & RTrim(CStr(FixData(rsBD.Fields(ofield.Name).Value, rsBD.Fields(ofield.Name)))) & "' AND "
'                End If
'              End If
'            Next
'
'            strCadena = Mid(strCadena, 1, Len(strCadena) - 5)
'        End Select
'
'        SLIMExecuteSQL sSLIMConnect, strCadena
'        rsBD.MoveNext
'    Loop
'    rsBD.Close
'    Set rsBD = Nothing
  
End Function


Private Sub txtYen_GotFocus()
    SelectionText txtYen
End Sub

Private Sub txtYen_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    Else
        Call SoloNumeros(txtYen, KeyAscii, True, 4, 5)
    End If
End Sub


