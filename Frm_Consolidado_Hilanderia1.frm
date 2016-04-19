VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Consolidado_Hilanderia 
   Caption         =   "Consolidado de Almacenes de Hilanderia"
   ClientHeight    =   3705
   ClientLeft      =   1380
   ClientTop       =   3210
   ClientWidth     =   7305
   LinkTopic       =   "Form1"
   ScaleHeight     =   3705
   ScaleWidth      =   7305
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1785
      Left            =   0
      TabIndex        =   6
      Top             =   1200
      Width           =   7215
      Begin VB.OptionButton OptKardex_Sunat_Resumido 
         Caption         =   "Kardex Sunat Resumido"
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
         Left            =   4800
         TabIndex        =   19
         Top             =   1440
         Width           =   2355
      End
      Begin VB.OptionButton OptKardex_Sunat 
         Caption         =   "Kardex Sunat"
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
         Left            =   2160
         TabIndex        =   18
         Top             =   1440
         Width           =   1605
      End
      Begin VB.OptionButton OptSaldo_Final 
         Caption         =   "Saldo Final"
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
         TabIndex        =   17
         Top             =   1440
         Width           =   1365
      End
      Begin VB.OptionButton Opt_ctaMP 
         Caption         =   "Fardos Contable MP"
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
         Left            =   2130
         TabIndex        =   16
         Top             =   1020
         Width           =   2085
      End
      Begin VB.OptionButton Opt_solesctaMP 
         Caption         =   "Soles Contable MP"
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
         Left            =   4740
         TabIndex        =   15
         Top             =   1020
         Width           =   1965
      End
      Begin VB.OptionButton Opt_kilosctaMP 
         Caption         =   "Kilos Contable MP"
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
         TabIndex        =   14
         Top             =   1020
         Width           =   1875
      End
      Begin VB.OptionButton Opt_kiloscta 
         Caption         =   "Kilos Contable"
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
         TabIndex        =   13
         Top             =   600
         Width           =   1575
      End
      Begin VB.OptionButton Opt_solescta 
         Caption         =   "Soles Contable"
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
         Left            =   4740
         TabIndex        =   12
         Top             =   600
         Width           =   1965
      End
      Begin VB.OptionButton Opt_cta 
         Caption         =   "Fardos Contable"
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
         Left            =   2130
         TabIndex        =   11
         Top             =   600
         Width           =   2085
      End
      Begin VB.OptionButton OptSoles 
         Caption         =   "Soles"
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
         Left            =   4740
         TabIndex        =   10
         Top             =   240
         Width           =   1245
      End
      Begin VB.OptionButton OptDolares 
         Caption         =   "Dolares"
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
         Left            =   3480
         TabIndex        =   9
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton optfardos 
         Caption         =   "Fardos"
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
         Left            =   2130
         TabIndex        =   8
         Top             =   240
         Width           =   1125
      End
      Begin VB.OptionButton OptKilos 
         Caption         =   "Kilos"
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
         TabIndex        =   7
         Top             =   240
         Value           =   -1  'True
         Width           =   735
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   2280
      TabIndex        =   5
      Top             =   3120
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_Consolidado_Hilanderia1.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7215
      Begin VB.ComboBox Cboalmacen 
         Height          =   315
         Left            =   2400
         TabIndex        =   2
         Top             =   240
         Width           =   2775
      End
      Begin MSComCtl2.DTPicker DTAnoMes 
         Height          =   330
         Left            =   2400
         TabIndex        =   3
         Top             =   600
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   11403267
         CurrentDate     =   37987
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año/Mes :"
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
         Left            =   1080
         TabIndex        =   4
         Top             =   675
         Width           =   900
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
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
         Left            =   1080
         TabIndex        =   1
         Top             =   240
         Width           =   735
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   4680
      Top             =   3000
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Consolidado_Hilanderia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sOpcion As String

Private Sub Form_Load()
    FillAlmacen
    DTAnoMes.Value = Date
End Sub

Private Sub FillAlmacen()
On Error GoTo Fin
    bFillingAlm = True
    strSQL = "SELECT Cod_Almacen, Nom_Almacen,Fec_UltCierre FROM HI_ALMACEN WHERE Flg_Fardos_Propios='S' "
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then .MoveFirst
    Cboalmacen.Clear
    Do Until .EOF
        Cboalmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
        .MoveNext
    Loop
    End With
    bFillingAlm = False
    If Cboalmacen.ListCount > 0 Then Cboalmacen.ListIndex = 0
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cargar Almacenes"
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            If optfardos = False And OptKilos = False And OptDolares = False And OptSoles = False And Opt_cta = False And Opt_solescta = False And Opt_kiloscta = False And Opt_kilosctaMP = False And Opt_ctaMP = False And Opt_solesctaMP = False And OptSaldo_Final = False And OptKardex_Sunat = False And OptKardex_Sunat_Resumido = False Then Exit Sub
            
            If OptKardex_Sunat Then
                Reporte_Sunat_detallado
            ElseIf OptKardex_Sunat_Resumido Then
                Reporte_Sunat_resumido
            ElseIf OptSaldo_Final Then
                Reporte_Saldo_Final
            Else
                Reporte
            End If
            
        Case "SALIR"
            Unload Me
        
    End Select
    
End Sub

Private Sub Reporte_Sunat_detallado()
Dim strSQL As String

strSQL = "ct_kardex_mensual_textil_fardos '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','N'"

Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
            If oRs.RecordCount = 0 Then
                MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
                Exit Sub
            End If
            
            Dim oo As Object
            Dim sRutaLogo As String, sTitulo As String
            
            Set oo = CreateObject("excel.application")
            strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
            sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
            oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Fardo_SUNAT_Familia_detallado.XLTM"
            oo.Visible = True
            oo.displayalerts = False
            
            oo.Run "reporte", sRutaLogo, oRs, Cboalmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00")
            
            
            Set oo = Nothing
    
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption

End Sub

Private Sub Reporte_Sunat_resumido()
Dim strSQL As String
Dim oRs1 As ADODB.Recordset

strSQL = "ct_kardex_mensual_textil_fardos '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','1'"

Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
            If oRs.RecordCount = 0 Then
                MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
                Exit Sub
            End If
            
            
strSQL = "ct_kardex_mensual_textil_fardos '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "','','s','N','S','2'"
Set oRs1 = CargarRecordSetDesconectado(strSQL, cCONNECT)




            
            Dim oo As Object
            Dim sRutaLogo As String, sTitulo As String
            
            Set oo = CreateObject("excel.application")
            strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
            sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
            oo.Workbooks.Open vRuta & "\RptTI_ConsolidadoMensual_Fardo_SUNAT_Familia_resumido.XLTM"
            oo.Visible = True
            oo.displayalerts = False
                                
            oo.Run "reporte", sRutaLogo, oRs, oRs1, Cboalmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00")
            
            
            Set oo = Nothing

''''''Ruta = vRuta & "\Excel2003.bat"
''''''Shell Ruta, vbHide
    
    
    Exit Sub
    
    

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption

End Sub

Private Sub Reporte_Saldo_Final()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    
    strSQL = "costos_Hi_almacen_consolidado_mensual_Kilos_Contables_Materia_Prima_solo_stocks '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"

    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\RptTI_Consolidadofardos_saldo_final.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    
    
    oo.Run "reporte", oRs, Cboalmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00"), cCONNECT, "Saldo Final"
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim Cadena, Cadena1 As String

    If Cboalmacen.Text = "" Then
        MsgBox "Consolidado no disponible para Almacén selecionado", vbInformation
        Exit Sub
    End If

    Set oo = CreateObject("excel.application")
    
    Cadena = "costos_HI_almacen_Fardos_mensual_Tipos_Mov '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    If OptKilos Then
        sOpcion = "En Kilos"
        Cadena1 = "costos_Hi_almacen_Fardos_consolidado_mensual '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        'oo.Workbooks.Open vRuta & "\RptTI_Consolidadofardos.XLT"
    End If
    
    If optfardos Then
        sOpcion = "En Fardos"
        Cadena1 = "costos_Hi_almacen_consolidado_mensual_FARDOS '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
        'oo.Workbooks.Open vRuta & "\RptTI_Consolidadofardos.XLT"
    End If
    
    If OptDolares Then
        sOpcion = "En Dolares"
        Cadena1 = "costos_Hi_almacen_Fardos_consolidado_mensual_dolares '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    End If
    
    If OptSoles Then
        sOpcion = "En Soles"
        Cadena1 = "costos_Hi_almacen_Fardos_consolidado_mensual_Soles '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    End If
    
    If Opt_cta Then
        sOpcion = "Cuenta Contable"
        Cadena1 = "costos_Hi_almacen_consolidado_mensual_cuenta_contable '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    End If
     
    If Opt_ctaMP Then 'MP
        sOpcion = "Cuenta Contable"
        Cadena1 = "costos_Hi_almacen_consolidado_mensual_cuenta_contable_materia_prima '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    End If
    
    If Opt_solescta Then
        sOpcion = "Soles Contable "
        Cadena1 = "costos_Hi_almacen_consolidado_mensual_cuenta_contable_soles '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    End If
    
    If Opt_solesctaMP Then 'MP
        sOpcion = "Soles Contable"
        Cadena1 = "costos_Hi_almacen_consolidado_mensual_cuenta_contable_soles_materia_prima '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    End If
    
    If Opt_kiloscta Then
        sOpcion = "Kilos Contable "
        Cadena1 = "costos_Hi_almacen_consolidado_mensual_Kilos_Contables '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    End If
    
    If Opt_kilosctaMP Then 'MP
        sOpcion = "Kilos Contable "
        Cadena1 = "costos_Hi_almacen_consolidado_mensual_Kilos_Contables_Materia_Prima '" & Mid(Cboalmacen.Text, 1, 2) & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "'"
    End If
    
    If Opt_cta = True Or Opt_solescta = True Or Opt_kiloscta = True Or Opt_kilosctaMP = True Or Opt_ctaMP = True Or Opt_solesctaMP = True Then
    oo.Workbooks.Open vRuta & "\RptTI_Consolidadofardos_Cta.XLT"
  
    Else
    oo.Workbooks.Open vRuta & "\RptTI_Consolidadofardos.XLT"
    End If
       
    oo.Visible = True
    oo.displayalerts = False
    oo.Run "reporte", Cadena, Cadena1, Cboalmacen.Text, Year(DTAnoMes), Format(Month(DTAnoMes), "00"), cCONNECT, sOpcion
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub


