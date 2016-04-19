VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmManteClasificacionDetNormal 
   Caption         =   "Mantenimiento Detalle"
   ClientHeight    =   3570
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7995
   LinkTopic       =   "Form1"
   ScaleHeight     =   3570
   ScaleWidth      =   7995
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1095
      Left            =   0
      TabIndex        =   18
      Top             =   1800
      Width           =   7935
      Begin VB.TextBox TxtPrendas 
         Height          =   280
         Left            =   1800
         TabIndex        =   8
         Top             =   600
         Width           =   855
      End
      Begin VB.TextBox TxtDes_Motivo 
         Height          =   285
         Left            =   2760
         TabIndex        =   7
         Top             =   240
         Width           =   4935
      End
      Begin VB.TextBox TxtCod_Motivo 
         Height          =   280
         Left            =   1800
         TabIndex        =   6
         Top             =   240
         Width           =   870
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Prendas"
         Height          =   195
         Left            =   840
         TabIndex        =   20
         Top             =   720
         Width           =   585
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Motivo"
         Height          =   195
         Left            =   840
         TabIndex        =   19
         Top             =   360
         Width           =   480
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   0
      TabIndex        =   13
      Top             =   0
      Width           =   7935
      Begin VB.TextBox TxtTalla 
         Height          =   285
         Left            =   1800
         TabIndex        =   5
         Top             =   1320
         Width           =   855
      End
      Begin VB.TextBox TxtCod_Fabrica 
         Height          =   285
         Left            =   1800
         TabIndex        =   10
         Top             =   240
         Width           =   495
      End
      Begin VB.TextBox TxtDes_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2760
         TabIndex        =   12
         Top             =   240
         Width           =   3975
      End
      Begin VB.TextBox Txtcod_OrdPro 
         Height          =   285
         Left            =   1800
         TabIndex        =   0
         Top             =   600
         Width           =   855
      End
      Begin VB.TextBox TxtDescripcion 
         Height          =   285
         Left            =   2760
         TabIndex        =   1
         Top             =   600
         Width           =   3975
      End
      Begin VB.TextBox Txtcod_Present 
         Height          =   285
         Left            =   1800
         TabIndex        =   2
         Top             =   960
         Width           =   495
      End
      Begin VB.TextBox TxtDes_Present 
         Height          =   285
         Left            =   2760
         TabIndex        =   4
         Top             =   960
         Width           =   3975
      End
      Begin VB.CommandButton CmdFabrica 
         Caption         =   "..."
         Height          =   300
         Left            =   2370
         TabIndex        =   11
         Top             =   240
         Width           =   330
      End
      Begin VB.CommandButton CmdPresent 
         Caption         =   "..."
         Height          =   300
         Left            =   2370
         TabIndex        =   3
         Top             =   960
         Width           =   330
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Talla"
         Height          =   195
         Left            =   840
         TabIndex        =   17
         Top             =   1440
         Width           =   345
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   840
         TabIndex        =   16
         Top             =   360
         Width           =   525
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "OP"
         Height          =   195
         Left            =   840
         TabIndex        =   15
         Top             =   720
         Width           =   225
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Color"
         Height          =   195
         Left            =   840
         TabIndex        =   14
         Top             =   1080
         Width           =   360
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2760
      TabIndex        =   9
      Top             =   3000
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmManteClasificacionDetNormal.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "FrmManteClasificacionDetNormal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo, Descripcion As String
Public sNum_Corre As Integer
Public sFlg As Integer
Public sAccion As String
Public Secuencia As Long
Public fecClasificacion As String

Sub Busca_Fabrica()
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

oTipo.sQuery = "select Abr_Fabrica, Nom_Fabrica from Tg_fabrica"

oTipo.CARGAR_DATOS
oTipo.Show 1
If Codigo <> "" Then
     TxtCod_Fabrica.Text = Trim(Codigo)
     TxtDes_Fabrica.Text = Trim(Descripcion)
     TxtCod_Fabrica.Tag = DevuelveCampo("select cod_fabrica from tg_fabrica where abr_fabrica ='" & TxtCod_Fabrica.Text & "'", cCONNECT)
     Codigo = "": Descripcion = ""
     Txtcod_OrdPro.SetFocus
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub

Private Sub CmdFabrica_Click()
Call Busca_Fabrica
End Sub


Private Sub CmdPresent_Click()
Call Busca_Color
End Sub

Private Sub Form_Load()
'CARGA_GRID
TxtCod_Fabrica.Text = DevuelveCampo("select abr_fabrica from tg_fabrica", cCONNECT)
TxtCod_Fabrica.Tag = DevuelveCampo("select cod_fabrica from tg_fabrica where abr_fabrica ='" & TxtCod_Fabrica.Text & "'", cCONNECT)
TxtDes_Fabrica.Text = DevuelveCampo("select nom_fabrica from tg_fabrica where abr_fabrica ='" & TxtCod_Fabrica.Text & "'", cCONNECT)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
    Call Grabar
Case "CANCELAR"
    Unload Me
End Select
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
Call Busca_Fabrica
End Sub

Sub Busca_Color()
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
oTipo.sQuery = "SM_BUSCA_PRESENTACIONES_OP '" & TxtCod_Fabrica.Tag & "','" & Trim(Txtcod_OrdPro.Text) & "'"

oTipo.CARGAR_DATOS
oTipo.Show 1
If Codigo <> "" Then
     Txtcod_Present.Text = Trim(Codigo)
     TxtDes_Present.Text = Trim(Descripcion)
     Codigo = "": Descripcion = ""
     TxtTalla.SetFocus
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub

Private Sub txtCod_Motivo_Change()
'If Trim(Codigo) <> "" Or Trim(TxtCod_Motivo.Text) = "" Then
'        Exit Sub
'    End If
'        Load FrmBuscaMotivo
'        Set FrmBuscaMotivo.oParent = Me
'        FrmBuscaMotivo.varTipo = "1"
'        FrmBuscaMotivo.TxtCod_Motivo = Me.TxtCod_Motivo
'        FrmBuscaMotivo.CARGA_GRID
'        FrmBuscaMotivo.Show 1
'
'        Set FrmBuscaMotivo = Nothing
'        If Codigo <> "" Then
'            TxtCod_Motivo = Codigo
'            TxtDes_Motivo = Descripcion
'            Codigo = ""
'            Descripcion = ""
'            TxtPrendas.SetFocus
'        End If
End Sub

Private Sub TxtCod_Motivo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Busca_Motivos_Validos
'    If Trim(TxtCod_Motivo.Text) <> "" Then
'        sFlg = 1
'        TxtDes_Motivo.Text = DevuelveCampo("select descripcion from cc_confec_motivos  where cod_motivo='" & Trim(TxtCod_Motivo.Text) & "'", cCONNECT)
'        TxtDes_Motivo.Text = DevuelveCampo("EXEC cc_muestra_confec_motivos_validos '" & Trim(TxtCod_Motivo.Text) & "'", cCONNECT)
'        TxtPrendas.SetFocus
'    Else
'        Call Busca_Motivo
'    End If
End If
End Sub

Private Sub Txtcod_OrdPro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(Txtcod_OrdPro.Text) <> "" Then
        Txtcod_OrdPro.Text = Right("00000" & Txtcod_OrdPro.Text, 5)
        TxtDescripcion.Text = DevuelveCampo("select dbo.cf_Devuelve_Des_EstPro('" & TxtCod_Fabrica.Tag & "','" & Txtcod_OrdPro.Text & "')", cCONNECT)
        Txtcod_Present.SetFocus
    End If
End If
End Sub

Private Sub Txtcod_Present_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(TxtCod_Fabrica.Text) = "" Then
        MsgBox "Debe ingresar Fabrica", vbCritical
        TxtCod_Fabrica.SetFocus
        Exit Sub
    End If
    If Trim(Txtcod_OrdPro.Text) = "" Then
        MsgBox "Debe ingresar NP", vbCritical
        Txtcod_OrdPro.SetFocus
        Exit Sub
    End If
    Call Busca_Color
End If
End Sub

Sub Grabar()
Dim Talla As String
Dim sCod_Fabrica As String
Dim i As Long
On Error GoTo errGrabar
Talla = ""

sCod_Fabrica = DevuelveCampo("select cod_fabrica from tg_fabrica where abr_fabrica='" & TxtCod_Fabrica.Text & "'", cCONNECT)
Talla = DevuelveCampo("SELECT ISNULL(COD_TALLA,'')  FROM  ES_ORDPROCOLTAL where cod_fabrica ='" & sCod_Fabrica & "' and cod_ordpro='" & Trim(Txtcod_OrdPro.Text) & "' and cod_present ='" & Trim(Txtcod_Present.Text) & "' and cod_talla ='" & TxtTalla.Text & "'", cCONNECT)
If Trim(Talla) = "" Then
    MsgBox "Talla no valida para Np seleccionada", vbCritical
    TxtTalla.SetFocus
    Exit Sub
End If

strSQL = "CC_Up_Man_CC_Conf_Detalle_Clasificacion '" & sAccion & "'," & sNum_Corre & "," & Val(Secuencia) & ",'" & _
                                                TxtCod_Fabrica.Tag & "','" & Txtcod_OrdPro.Text & "','" & Txtcod_Present.Text & "','" & _
                                                TxtCod_Motivo.Text & "'," & Val(Me.TxtPrendas.Text) & ",'" & TxtTalla.Text & "','" & fecClasificacion & "'"
ExecuteCommandSQL cCONNECT, strSQL
TxtCod_Motivo.Text = ""
TxtDes_Motivo.Text = ""
TxtPrendas.Text = ""
TxtCod_Motivo.SetFocus
If sAccion = "U" Then Exit Sub
Exit Sub
errGrabar:
    ErrorHandler err, "Grabar"
End Sub

Private Sub TxtDes_Motivo_GotFocus()
sFlg = 0
End Sub

Private Sub TxtDes_Motivo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Busca_Motivos_Validos
End If
End Sub

Private Sub TxtPrendas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub TxtTalla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(TxtTalla.Text) = "" Then
        Call Busca_Tallas
    Else
        SendKeys "{TAB}"
    End If
End If
End Sub

Sub Busca_Motivos_Validos()
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
oTipo.sQuery = "exec cc_muestra_confec_motivos_validos '" & TxtCod_Motivo.Text & "','" & Trim(TxtDes_Motivo.Text) & "'"


oTipo.CARGAR_DATOS
oTipo.Show 1
If Codigo <> "" Then
     TxtCod_Motivo.Text = Codigo
     TxtDes_Motivo.Text = Descripcion
     Codigo = "": Descripcion = ""
     TxtPrendas.SetFocus
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub

Sub Busca_Tallas()
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
oTipo.sQuery = "SM_BUSCA_TALLAS_PRESENTACIONES_OP '" & TxtCod_Fabrica.Tag & "','" & Trim(Txtcod_OrdPro.Text) & "'," & Val(Txtcod_Present.Text)

oTipo.CARGAR_DATOS
oTipo.Show 1
If Codigo <> "" Then
     TxtTalla.Text = Codigo
     Codigo = "": Descripcion = ""
     TxtCod_Motivo.SetFocus
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub

'Private Sub TxtDes_Motivo_Change()
'If sFlg = 1 Then Exit Sub
'If sAccion = "U" Then Exit Sub
'    If Trim(Codigo) <> "" Or Trim(TxtDes_Motivo.Text) = "" Then
'        Exit Sub
'    End If
'        Load FrmBuscaMotivo
'        Set FrmBuscaMotivo.oParent = Me
'        FrmBuscaMotivo.varTipo = "2"
'        FrmBuscaMotivo.TxtCod_Motivo = Me.TxtDes_Motivo
'        FrmBuscaMotivo.CARGA_GRID
'        FrmBuscaMotivo.Show 1
'
'        Set FrmBuscaMotivo = Nothing
'        If Codigo <> "" Then
'            TxtCod_Motivo = Codigo
'            TxtDes_Motivo = Descripcion
'            Codigo = ""
'            Descripcion = ""
'            TxtPrendas.SetFocus
'        End If
'End Sub

Sub Busca_Motivo()
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
oTipo.sQuery = "SELECT cod_Motivo as Codigo, Descripcion from cc_confec_motivos order by cod_motivo"

oTipo.CARGAR_DATOS
'oTipo.DGridLista.Columns("Descripcion").Width = 7500

oTipo.Show 1
If Codigo <> "" Then
     TxtCod_Motivo.Text = Trim(Codigo)
     TxtDes_Motivo.Text = Trim(Descripcion)
     Codigo = "": Descripcion = ""
     TxtPrendas.SetFocus
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub

