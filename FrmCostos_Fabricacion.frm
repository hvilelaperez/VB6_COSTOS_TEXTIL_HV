VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmCostos_Fabricacion 
   Caption         =   "Evolución"
   ClientHeight    =   2535
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6255
   LinkTopic       =   "Form1"
   ScaleHeight     =   2535
   ScaleWidth      =   6255
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1920
      TabIndex        =   8
      Top             =   1920
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmCostos_Fabricacion.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.TextBox TxtDes_Sector 
      Height          =   285
      Left            =   1800
      TabIndex        =   7
      Top             =   1440
      Width           =   3855
   End
   Begin VB.TextBox TxtDes_Aspecto 
      Height          =   285
      Left            =   1800
      TabIndex        =   6
      Top             =   1080
      Width           =   3855
   End
   Begin VB.TextBox TxtCod_Sector 
      Height          =   285
      Left            =   1440
      TabIndex        =   5
      Top             =   1440
      Width           =   375
   End
   Begin VB.TextBox TxtCod_Aspecto 
      Height          =   285
      Left            =   1440
      TabIndex        =   4
      Top             =   1080
      Width           =   375
   End
   Begin VB.TextBox TxtAnio 
      Height          =   285
      Left            =   1440
      TabIndex        =   3
      Top             =   720
      Width           =   735
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      Caption         =   "Evolución anual por aspecto costos fabricación"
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
      Left            =   1320
      TabIndex        =   9
      Top             =   120
      Width           =   3495
   End
   Begin VB.Label Label3 
      Caption         =   "Sector :"
      Height          =   255
      Left            =   600
      TabIndex        =   2
      Top             =   1440
      Width           =   615
   End
   Begin VB.Label Label2 
      Caption         =   "Aspecto :"
      Height          =   255
      Left            =   600
      TabIndex        =   1
      Top             =   1080
      Width           =   735
   End
   Begin VB.Label Label1 
      Caption         =   "Año"
      Height          =   255
      Left            =   600
      TabIndex        =   0
      Top             =   720
      Width           =   615
   End
End
Attribute VB_Name = "FrmCostos_Fabricacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public CODIGO As String
Public DESCRIPCION As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Reporte()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    
    strSQL = "COSTOS_MUESTRA_ASPECTO_CONTABLE_ANO_MES_TEXTIL '" & TxtAnio & "','" & TxtCod_Aspecto & "','" & TxtCod_Sector & "'"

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
    oo.Workbooks.Open vRuta & "\rptAspecto_Contable.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, "AÑO : " & TxtAnio
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub TxtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then TxtCod_Aspecto.SetFocus
End Sub


Private Sub TxtCod_Aspecto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Aspecto 1
End Sub

Private Sub TxtDes_Aspecto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Aspecto 2
End Sub

Private Sub Busca_Aspecto(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    Select Case Opcion
        Case 1: strSQL = "SELECT Aspecto, descripcion FROM Cn_Aspectos_Costos where Aspecto like '%" & TxtCod_Aspecto & "%'"
        Case 2: strSQL = "SELECT Aspecto, descripcion FROM Cn_Aspectos_Costos where descripcion like '%" & TxtDes_Aspecto & "%'"
    End Select
    
    TxtCod_Aspecto = "": TxtDes_Aspecto = ""
    With frmBusqGeneral3
        Set .oparent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar Aspecto"
        .Cargar_Datos
        CODIGO = "": DESCRIPCION = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            CODIGO = .DGridLista.Value(.DGridLista.Columns("Aspecto").Index)
            DESCRIPCION = .DGridLista.Value(.DGridLista.Columns("descripcion").Index)
        End If
        
        If CODIGO <> "" Then
            TxtCod_Aspecto = RTrim(CODIGO)
            TxtDes_Aspecto = RTrim(DESCRIPCION)
        End If
    End With
    TxtCod_Sector.SetFocus
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub TxtCod_Sector_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Sector 1
End Sub

Private Sub TxtDes_Sector_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Sector 2
End Sub


Private Sub Busca_Sector(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    Select Case Opcion
        Case 1: strSQL = "SELECT Cod_Area_Costos, descripcion FROM costos_areas where Cod_Area_Costos like '%" & TxtCod_Sector & "%'"
        Case 2: strSQL = "SELECT Cod_Area_Costos, descripcion FROM costos_areas where descripcion like '%" & TxtDes_Sector & "%'"
    End Select
    
    TxtCod_Sector = "": TxtDes_Sector = ""
    With frmBusqGeneral3
        Set .oparent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar Sector"
        .Cargar_Datos
        CODIGO = "": DESCRIPCION = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            CODIGO = .DGridLista.Value(.DGridLista.Columns("Cod_Area_Costos").Index)
            DESCRIPCION = .DGridLista.Value(.DGridLista.Columns("descripcion").Index)
        End If
        
        If CODIGO <> "" Then
            TxtCod_Sector = RTrim(CODIGO)
            TxtDes_Sector = RTrim(DESCRIPCION)
        End If
    End With
    FunctButt1.SetFocus
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub







