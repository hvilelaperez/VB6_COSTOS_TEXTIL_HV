VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmRptCierreBordadosEstampados 
   Caption         =   "Reporte Cierre Bordados / Estampados / Aplicaciones - Internas"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7230
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   7230
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2175
      Left            =   105
      TabIndex        =   4
      Top             =   120
      Width           =   7020
      Begin VB.OptionButton optProduccion 
         Caption         =   "Producción Terceros"
         Height          =   255
         Index           =   1
         Left            =   3960
         TabIndex        =   10
         Top             =   1680
         Width           =   1815
      End
      Begin VB.OptionButton optProduccion 
         Caption         =   "Producción Propia"
         Height          =   255
         Index           =   0
         Left            =   1320
         TabIndex        =   9
         Top             =   1680
         Value           =   -1  'True
         Width           =   1815
      End
      Begin VB.TextBox txtCodFamilia 
         Height          =   330
         Left            =   840
         TabIndex        =   2
         Top             =   1035
         Width           =   570
      End
      Begin VB.TextBox txtDesFamilia 
         Height          =   330
         Left            =   1470
         TabIndex        =   3
         Top             =   1035
         Width           =   5205
      End
      Begin VB.TextBox txtAnhioSem 
         Height          =   330
         Left            =   825
         TabIndex        =   0
         Top             =   525
         Width           =   570
      End
      Begin VB.TextBox txtmes 
         Height          =   330
         Left            =   2205
         TabIndex        =   1
         Top             =   525
         Width           =   495
      End
      Begin VB.Label Label1 
         Caption         =   "Proceso "
         Height          =   360
         Left            =   150
         TabIndex        =   8
         Top             =   1095
         Width           =   660
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   375
         TabIndex        =   6
         Top             =   600
         Width           =   330
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Mes :"
         Height          =   195
         Left            =   1680
         TabIndex        =   5
         Top             =   600
         Width           =   390
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2400
      TabIndex        =   7
      Top             =   2520
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmRptCierreBordadosEstampados.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   360
      Top             =   2520
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRptCierreBordadosEstampados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String
 
 Public codigo As String
 Public descripcion As String
 


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
    Case "IMPRIMIR"
        Call Reporte
    Case "CANCELAR"
        Unload Me
    End Select
End Sub
Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
Dim sEmpresa As String
Dim Propio As String
    sEmpresa = DevuelveCampo("SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    Set oo = CreateObject("excel.application")
    If optProduccion(0).Value = True Then
        Propio = "S"
    Else
        Propio = "N"
    End If
    oo.Workbooks.Open vRuta & "\RptBordEstampadoAplicaciones.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", txtAnhioSem.Text, txtmes.Text, txtCodFamilia.Text, txtDesFamilia.Text, cCONNECT, sEmpresa, Propio
    Set oo = Nothing
    Exit Sub
    
    
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte " & err.Description, vbCritical, "Impresion"

End Sub


Private Sub txtAnhioSem_GotFocus()
    SelectionText txtAnhioSem
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtmes.SetFocus
    Else
        Call SoloNumeros(Me.txtAnhioSem, KeyAscii, False, 0, 4)
    End If
End Sub

 
Private Sub txtDesFamilia_GotFocus()
    SelectionText txtDesFamilia
End Sub

Private Sub txtCodfamilia_GotFocus()
    SelectionText txtCodFamilia
End Sub



Private Sub txtCodFamilia_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    BuscaFamilia (1)
  End If
End Sub

Private Sub txtDesFamilia_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    BuscaFamilia (2)
  End If
End Sub

Private Sub txtmes_GotFocus()
    SelectionText txtmes
End Sub

Private Sub txtmes_KeyPress(KeyAscii As Integer)
   
    If KeyAscii = 13 Then
        Me.txtCodFamilia.SetFocus
    Else
        Call SoloNumeros(Me.txtmes, KeyAscii, False, 0, 2)
    End If
    

End Sub
'Public Sub BUSCA_SEMANA(Tipo As Integer)
'On Error GoTo Fin
'Dim iCol As Long
'Dim strSQL  As String
'Dim rstAux  As New ADODB.Recordset
'
'
'If Tipo = "1" Then
'    strSQL = "SELECT Semana, 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
'Else
'    strSQL = "SELECT Semana, 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
'End If
'
'
'    With frmBusquedaGeneral4
'        Set .oParent = Me
'        .sQuery = strSQL
'        .Cargar_Datos
'         codigo = ".."
'        Set rstAux = .DGridLista.ADORecordset
'
'        .DGridLista.Columns("SEMANA").Width = 1500
'        .DGridLista.Columns("INTERVALO").Width = 3500
'
'        If rstAux.RecordCount > 1 Then .Show vbModal
'
'        If codigo <> "" And rstAux.RecordCount > 0 Then
'
'        Me.txtSemana.Text = Trim(rstAux!Semana)
'        Me.lblFecha.Caption = Trim(rstAux!INTERVALO)
'
'         txtCodFamilia.SetFocus
'        End If
'
'    End With
'    Unload frmBusquedaGeneral4
'    Set frmBusquedaGeneral4 = Nothing
'    rstAux.Close
'    Set rstAux = Nothing
'Exit Sub
'Fin:
'On Error Resume Next
'    Unload frmBusquedaGeneral4
'    Set frmBusquedaGeneral4 = Nothing
'    rstAux.Close
'    Set rstAux = Nothing
'    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
'    "Búsqueda de Semana "
'End Sub

Private Sub BuscaFamilia(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
 
    strSQL = "select Cod_FamItem AS Familia,Des_FamItem as Nombre  from lg_famite where flg_proceso_confec='S' AND "
    txtCodFamilia = Trim(txtCodFamilia)
    txtDesFamilia = Trim(txtDesFamilia)
    sField = txtCodFamilia
    Select Case Opcion
    Case 1: strSQL = strSQL & "cod_famitem like '%" & txtCodFamilia & "%'"
    Case 2: strSQL = strSQL & "des_famitem like '%" & txtDesFamilia & "%'"
    End Select
    
    txtCodFamilia = ""
    txtDesFamilia = ""
    With frmBusqGeneral4
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar - Familia Item"
        .Cargar_Datos
        .DGridLista.Columns("Nombre").Width = 3500
        
        codigo = ""
        descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("Familia").Index)
            descripcion = .DGridLista.Value(.DGridLista.Columns("Nombre").Index)
        End If
        
        If codigo <> "" Then
            txtCodFamilia = RTrim(codigo)
            txtDesFamilia = RTrim(descripcion)
            FunctButt1.SetFocus
        End If
    End With
    Unload frmBusqGeneral4
    Set frmBusqGeneral4 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

