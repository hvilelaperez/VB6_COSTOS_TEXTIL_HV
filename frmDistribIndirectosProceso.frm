VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmDistribIndirectosProceso 
   Caption         =   "DISTRIBUCCIÓN DE INDIRECTOS TINTORERIA POR AÑO MES PROCESO"
   ClientHeight    =   2700
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6855
   LinkTopic       =   "Form1"
   ScaleHeight     =   2700
   ScaleWidth      =   6855
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   120
      TabIndex        =   5
      Top             =   0
      Width           =   6735
      Begin VB.TextBox txtNom_Moneda 
         Height          =   285
         Left            =   1665
         TabIndex        =   10
         Top             =   1320
         Width           =   1680
      End
      Begin VB.TextBox txtCod_Moneda 
         Height          =   285
         Left            =   945
         TabIndex        =   9
         Top             =   1320
         Width           =   615
      End
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   2760
         MaxLength       =   2
         TabIndex        =   1
         Top             =   240
         Width           =   615
      End
      Begin VB.TextBox txtAno 
         Height          =   285
         Left            =   960
         MaxLength       =   4
         TabIndex        =   0
         Top             =   240
         Width           =   750
      End
      Begin VB.TextBox txtDes_Proceso_Tinto 
         Height          =   285
         Left            =   2205
         MaxLength       =   50
         TabIndex        =   3
         Top             =   840
         Width           =   3750
      End
      Begin VB.TextBox txtCod_Proceso_Tinto 
         Height          =   285
         Left            =   960
         MaxLength       =   2
         TabIndex        =   2
         Top             =   840
         Width           =   750
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Moneda"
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
         Left            =   120
         TabIndex        =   11
         Top             =   1320
         Width           =   690
      End
      Begin VB.Label Label1 
         Caption         =   "Proceso :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   8
         Top             =   870
         Width           =   975
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Mes:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   2280
         TabIndex        =   7
         Top             =   270
         Width           =   405
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   360
         TabIndex        =   6
         Top             =   270
         Width           =   375
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1800
      TabIndex        =   4
      Top             =   2040
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmDistribIndirectosProceso.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   5640
      Top             =   2160
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmDistribIndirectosProceso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Codigo As String
Public Descripcion As String
Dim strSQL As String
Dim rstAux As ADODB.Recordset

Private Sub Form_Load()
txtAno.Text = Format(Date, "yyyy")
txtMes.Text = Format(Date, "MM")
End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
  Call ImprimirReporte
Case "SALIR"
    Unload Me
    
Case "IMPMATRIZ"
Call ImprimirReporte2
  
End Select
End Sub


Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " exec ti_muestras_costos_tintoreria_conceptos_maquina_ano_mes '" & txtAno.Text & "','" & txtMes.Text & "','" & txtCod_Proceso_Tinto.Text & "','" & txtCod_Moneda.Text & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Distribucion_Indirecto_Tintoreria.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAno.Text, txtMes.Text
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub


Private Sub txtAno_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
      txtMes.SetFocus
End If
End Sub

Private Sub txtCod_Proceso_Tinto_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaProceso 1
       txtCod_Moneda.SetFocus
       End If
End Sub

Private Sub txtDes_Proceso_Tinto_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaProceso 2
        txtCod_Moneda.SetFocus
    End If
End Sub


Public Sub BuscaProceso(opcion As Integer)
On Error GoTo Fin
    
    strSQL = "SELECT Cod_Proceso_Tinto, Descripcion FROM TI_PROCESOS_TINTORERIA WHERE "
    txtCod_Proceso_Tinto = Trim(txtCod_Proceso_Tinto)
    txtDes_Proceso_Tinto = Trim(txtDes_Proceso_Tinto)
    
    Select Case opcion
    Case 1: strSQL = strSQL & " Cod_Proceso_Tinto LIKE '%" & txtCod_Proceso_Tinto & "%'"
    Case 2: strSQL = strSQL & " Descripcion LIKE '%" & txtDes_Proceso_Tinto & "%'"
    End Select
    
    txtCod_Proceso_Tinto = ""
    txtDes_Proceso_Tinto = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        .DGridLista.Columns("Cod_Proceso_Tinto").Caption = "Codigo"
        .DGridLista.Columns("Cod_Proceso_Tinto").Width = 1000
        .DGridLista.Columns("Descripcion").Caption = "Proceso"
        .DGridLista.Columns("Descripcion").Width = 5000
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount >= 1 Then .Show vbModal
      '  Codigo = ".."
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            txtCod_Proceso_Tinto = Trim(rstAux!Cod_Proceso_Tinto)
            txtDes_Proceso_Tinto = Trim(rstAux!Descripcion)
        End If
  
            
        End With
    Unload frmBusqGeneral
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
    On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    
    MsgBox err.Description, vbCritical + vbOKOnly, _
    "Busqueda de Proceso (" & opcion & ")"
End Sub


Private Sub txtMes_KeyPress(KeyAscii As Integer)
 If KeyAscii = vbKeyReturn Then
    txtCod_Proceso_Tinto.SetFocus
    End If
End Sub

Private Sub TxtCod_Moneda_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_Moneda.Text) = "" Then
             Call MUESTRA_MONEDAS(3)
        Else
            Call MUESTRA_MONEDAS(1)
        End If
    End If
    



End Sub

Sub MUESTRA_MONEDAS(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                
                strSQL = "SELECT NOM_MONEDA from TG_MONEDA where COD_MONEDA = '" & txtCod_Moneda.Text & "' AND  COD_MONEDA IN ('USD','SOL')"
                txtNom_Moneda.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                FunctButt1.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE NOM_MONEDA LIKE '" & Trim(txtNom_Moneda.Text) & "%' AND COD_MONEDA IN ('USD','SOL')"
                Else
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA WHERE COD_MONEDA IN ('USD','SOL') "
                End If
                
                oTipo.Cargar_Datos
                oTipo.Show 1
                If Codigo <> "" Then
                    txtCod_Moneda.Text = Trim(Codigo)
                    txtNom_Moneda.Text = Trim(Descripcion)
                    FunctButt1.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub


Public Sub ImprimirReporte2()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

strSQL = " exec costos_revision_conceptos_por_proceso_tenido '" & txtCod_Proceso_Tinto.Text & "','" & txtAno.Text & "','" & txtMes.Text & "','" & txtCod_Moneda.Text & "'"

Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Matriz_Maquina_Concepto.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", Adors1, rutaLogo, txtAno.Text, txtMes.Text, txtDes_Proceso_Tinto.Text
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub

