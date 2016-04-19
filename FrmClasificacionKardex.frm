VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmClasificacionKardex 
   Caption         =   "Muestra Kardex OP Almacenes Apt Saldos"
   ClientHeight    =   2475
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5910
   LinkTopic       =   "Form1"
   ScaleHeight     =   2475
   ScaleWidth      =   5910
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2175
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5535
      Begin VB.TextBox TxtDescripcion 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1920
         TabIndex        =   4
         Top             =   705
         Width           =   3390
      End
      Begin VB.TextBox Txtcod_OrdPro 
         Height          =   285
         Left            =   1080
         TabIndex        =   3
         Top             =   705
         Width           =   735
      End
      Begin VB.TextBox TxtDes_Fabrica 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1920
         TabIndex        =   2
         Top             =   360
         Width           =   3405
      End
      Begin VB.TextBox Txtcod_Fabrica 
         Height          =   285
         Left            =   1080
         TabIndex        =   1
         Top             =   360
         Width           =   735
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   630
         Left            =   1680
         TabIndex        =   7
         Top             =   1200
         Width           =   2400
         _ExtentX        =   4233
         _ExtentY        =   1111
         Custom          =   $"FrmClasificacionKardex.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   600
         ControlSeparator=   40
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   435
         Width           =   525
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "NP"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   765
         Width           =   225
      End
   End
End
Attribute VB_Name = "FrmClasificacionKardex"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo As String, descripcion As String
Public scodigo As String
Dim i As Integer
Public oParent As Object

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"

   Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim valor As String
   
    
    strSQL = "Cf_Muestra_Kardex_OP_Almacenes_Apt_Saldos '" & scodigo & "','001','" & Txtcod_OrdPro.Text & "'"


   
    Set oo = CreateObject("excel.application")

        oo.Workbooks.Open vRuta & "\RptDetalleKARDEX.XLT"

    oo.Visible = True
    oo.DisplayAlerts = False
    
           oo.Run "reporte", scodigo, Txtcod_OrdPro.Text, strSQL, cCONNECT, TxtDescripcion.Text
    
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub



Sub Busca_Fabrica()
Dim oTipo As New frmBusqGeneral
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me
oTipo.sQuery = "select abr_Fabrica, Nom_Fabrica from tg_fabrica"
oTipo.Cargar_Datos
oTipo.Show 1

If Codigo <> "" Then
     Txtcod_Fabrica.Text = Trim(Codigo)
     TxtDes_Fabrica.Text = Trim(descripcion)
     Txtcod_Fabrica.Tag = DevuelveCampo("select cod_fabrica from tg_fabrica where abr_fabrica ='" & Txtcod_Fabrica.Text & "'", cCONNECT)
     Codigo = "": descripcion = ""
     Txtcod_OrdPro.SetFocus
End If
Set oTipo = Nothing
Set rs = Nothing
End Sub


Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
Busca_Fabrica
End Sub

Private Sub Txtcod_OrdPro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(Txtcod_OrdPro.Text) <> "" Then
        Txtcod_OrdPro.Text = Right("00000" & Txtcod_OrdPro.Text, 5)
        strSQL = "select dbo.cf_Devuelve_Des_EstPro('" & Txtcod_Fabrica.Text & "','" & Txtcod_OrdPro.Text & "')"
        TxtDescripcion.Text = DevuelveCampo(strSQL, cCONNECT)
        SendKeys "{TAB}"
    End If
End If
End Sub



