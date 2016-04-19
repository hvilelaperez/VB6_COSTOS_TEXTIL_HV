VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmCostosMuestraDesarrolloTelasAnual 
   Caption         =   "Costos Muestra Desarrollo Telas Anual"
   ClientHeight    =   3345
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6285
   LinkTopic       =   "Form1"
   ScaleHeight     =   3345
   ScaleWidth      =   6285
   StartUpPosition =   3  'Windows Default
   Begin MSComCtl2.DTPicker dptFecha 
      Height          =   315
      Left            =   540
      TabIndex        =   11
      Top             =   120
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "yyyy"
      Format          =   19464195
      CurrentDate     =   39867
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   630
      Left            =   1920
      TabIndex        =   9
      Top             =   2730
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmCostosMuestraDesarrolloTelasAnual.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   2055
      Left            =   0
      TabIndex        =   0
      Top             =   510
      Width           =   6225
      Begin VB.CheckBox chkinka 
         Caption         =   "Inka"
         Height          =   195
         Left            =   1800
         TabIndex        =   13
         Top             =   600
         Width           =   1185
      End
      Begin VB.CheckBox chkDetalle 
         Caption         =   "Detallado"
         Height          =   195
         Left            =   90
         TabIndex        =   8
         Top             =   600
         Width           =   1185
      End
      Begin VB.OptionButton optKilos 
         Caption         =   "Kilos"
         Height          =   195
         Left            =   2880
         TabIndex        =   7
         Top             =   240
         Width           =   1185
      End
      Begin VB.OptionButton optDolares 
         Caption         =   "Dolares"
         Height          =   195
         Left            =   1440
         TabIndex        =   6
         Top             =   240
         Width           =   1185
      End
      Begin VB.OptionButton optSoles 
         Caption         =   "Soles"
         Height          =   195
         Left            =   90
         TabIndex        =   5
         Top             =   240
         Value           =   -1  'True
         Width           =   795
      End
      Begin VB.Frame Frame2 
         Height          =   1185
         Left            =   60
         TabIndex        =   1
         Top             =   750
         Width           =   6105
         Begin VB.OptionButton optresumentelacruda 
            Caption         =   "Resumen Tela Cruda"
            Height          =   285
            Left            =   2760
            TabIndex        =   14
            Top             =   675
            Width           =   2235
         End
         Begin VB.OptionButton optResumen 
            Caption         =   "Resumen"
            Height          =   285
            Left            =   930
            TabIndex        =   12
            Top             =   675
            Width           =   1275
         End
         Begin VB.OptionButton optTintoMuestraVentasSinRQ 
            Caption         =   "Tinto - Muestra Ventas-Sin Req"
            Height          =   285
            Left            =   3480
            TabIndex        =   4
            Top             =   270
            Width           =   2535
         End
         Begin VB.OptionButton optSolicitudTelas 
            Caption         =   "Solicitud Telas "
            Height          =   195
            Left            =   2040
            TabIndex        =   3
            Top             =   300
            Width           =   1605
         End
         Begin VB.OptionButton optTintoDesarrolloTelas 
            Caption         =   "Tinto - Desarrollo Telas"
            Height          =   195
            Left            =   60
            TabIndex        =   2
            Top             =   300
            Value           =   -1  'True
            Width           =   2205
         End
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   540
      Top             =   2430
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Año : "
      Height          =   195
      Left            =   90
      TabIndex        =   10
      Top             =   180
      Width           =   420
   End
End
Attribute VB_Name = "frmCostosMuestraDesarrolloTelasAnual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
dptFecha.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
If optresumentelacruda.Value = True Then
    Call reporte2
Else
    Call Reporte1
End If
Case "CANCELAR"
    Unload Me
End Select
End Sub

Sub reporte2()

    Dim oRs As New Recordset
    Dim sPeriodo As String, sopcion2 As String
    Dim sTitulo As String, strSql As String, sTitulo2 As String
    
    On Error GoTo SALTO_ERROR
    
    If chkinka.Value = 1 Then
        sopcion2 = "S"
        sTitulo2 = "Opcion: INKA"
    Else
        sopcion2 = "N"
        sTitulo2 = ""
    End If
    sTitulo = "Año: " & dptFecha.Year

    strSql = "EXEC Es_Muestra_Produccion_Tejeduria_Telas_Desarrollos  '" & dptFecha.Year & "','" & sopcion2 & "'"
    Set oRs = CargarRecordSetDesconectado(strSql, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos bajo los" & vbNewLine & "criterios indicados......", vbExclamation
        Exit Sub
    End If
    Dim oo As Object
    Dim sRutaLogo As String

    Set oo = CreateObject("excel.application")
    strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSql, cCONNECT)
    oo.Workbooks.Open vRuta & "\RPTMuestra_Prod_Teje_Telas_Desarrollos.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, sTitulo, sTitulo2
    Set oo = Nothing
    
    Exit Sub
SALTO_ERROR:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
    

    
End Sub

Sub Reporte1()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim strSql As String, strOpcion As String, strDetalle As String, sRutaLogo As String
Dim stipo As String, sTitulo As String, sinka As String, sopcion As String


If optTintoDesarrolloTelas.Value Then
    strOpcion = "1"
    sTitulo = "Tinto Desarrollo Telas" & ".- Año: " & dptFecha.Year
End If

If optSolicitudTelas.Value Then
    strOpcion = "2"
    sTitulo = "Solicitud Telas" & ".- Año: " & dptFecha.Year
End If

If optTintoMuestraVentasSinRQ.Value Then
    strOpcion = "3"
    sTitulo = "Muestra Ventas sin Req." & ".- Año: " & dptFecha.Year
End If

If optResumen.Value Then
    strOpcion = "4"
    sTitulo = "Resumen Desarrollo Textil" & " Año: " & dptFecha.Year
End If

If chkDetalle.Value Then
    strDetalle = "S"
    sopcion = "Opción: Detallado "
Else
    strDetalle = "N"
    sopcion = ""
End If
    
If chkinka.Value Then
    sinka = "S"
    If chkDetalle.Value Then
        sopcion = sopcion & " - Inka"
    Else
        sopcion = "Opción: Inka"
    End If
Else
    sinka = "N"
End If
strSql = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
sRutaLogo = DevuelveCampo(strSql, cCONNECT)


If optSoles.Value Then
    strSql = "EXEC Costos_Muestra_Desarrollo_Telas_Anual '" & dptFecha.Year & "','" & strOpcion & "','S','" & strDetalle & "','" & sinka & "'"
    stipo = "Soles"
End If

If optDolares.Value Then
    strSql = "EXEC Costos_Muestra_Desarrollo_Telas_Anual '" & dptFecha.Year & "','" & strOpcion & "','D','" & strDetalle & "','" & sinka & "'"
    stipo = "Dolares"
End If

If optKilos.Value Then
    strSql = "EXEC Costos_Muestra_Desarrollo_Telas_Anual_kilos  '" & dptFecha.Year & "','" & strOpcion & "','" & strDetalle & "','" & sinka & "'"
    stipo = "Kilos"
End If

Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\rptCostosMuestraDesarrolloTelasAnual.XLT"
oo.Visible = True
oo.DisplayAlerts = False


Dim adoRs As ADODB.Recordset
Set adoRs = CargarRecordSetDesconectado(strSql, cCONNECT)
oo.Run "reporte", adoRs, strDetalle, dptFecha.Year, strOpcion, sTitulo, stipo, sopcion, sRutaLogo
Set oo = Nothing
Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub Option1_Click()

End Sub

Private Sub optResumen_Click()
If optResumen.Value Then
    chkDetalle.Enabled = False
Else
    chkDetalle.Enabled = True
End If
End Sub

Private Sub optSolicitudTelas_Click()
If optResumen.Value Then
    chkDetalle.Enabled = False
Else
    chkDetalle.Enabled = True
End If
End Sub

Private Sub optTintoDesarrolloTelas_Click()
If optResumen.Value Then
    chkDetalle.Enabled = False
Else
    chkDetalle.Enabled = True
End If
End Sub

Private Sub optTintoMuestraVentasSinRQ_Click()
If optResumen.Value Then
    chkDetalle.Enabled = False
Else
    chkDetalle.Enabled = True
End If
End Sub
