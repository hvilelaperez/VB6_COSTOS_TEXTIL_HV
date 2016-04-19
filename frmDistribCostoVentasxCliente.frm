VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmDistribCostoVentasxCliente 
   Caption         =   "Distribucion Costo Ventas por Cliente"
   ClientHeight    =   2130
   ClientLeft      =   120
   ClientTop       =   420
   ClientWidth     =   3450
   LinkTopic       =   "Form1"
   ScaleHeight     =   2130
   ScaleWidth      =   3450
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   240
      TabIndex        =   0
      Top             =   0
      Width           =   3015
      Begin VB.TextBox txtAnio 
         Height          =   285
         Left            =   1680
         MaxLength       =   4
         TabIndex        =   1
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Año :"
         Height          =   255
         Left            =   840
         TabIndex        =   2
         Top             =   405
         Width           =   615
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   480
      TabIndex        =   3
      Top             =   1320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   1191
      Custom          =   "7~0~IMPRIMIR~True~True~&Imprimir~0~0~4~~0~True~False~&Imprimir~~1~0~SALIR~True~True~&Salir~0~0~3~~0~False~True~&Salir~"
      Orientacion     =   0
      Style           =   1
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   650
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   1800
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmDistribCostoVentasxCliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
Private Sub Form_Load()
txtAnio.Text = Format(Date, "yyyy")
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case ActionName
        Case "IMPRIMIR"
        If txtAnio.Text <> "" Then
            Call IMPRIMIR
         Else
            MsgBox "Ingrese el Año ", vbCritical, "Advertencia"
        End If
                
        Case "SALIR"
            Unload Me
    End Select
End Sub

Sub IMPRIMIR()
On Error GoTo errx
Dim oo As Object
Dim sRuta_Logo As String
Dim strSQL As String

Set oo = CreateObject("excel.application")
oo.Workbooks.Open vRuta & "\rptDistribucionCostodeVentasporClienteAspecto.XLT"
oo.Visible = True
oo.displayalerts = False

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)


strSQL = "COSTOS_Muestra_Distribucion_costo_ventas_manufactura_anual '" & txtAnio.Text & "'"
oo.Visible = True
oo.displayalerts = False
oo.Run "reporte", txtAnio.Text, strSQL, cCONNECT, rutaLogo

Set oo = Nothing

Exit Sub
errx:
    Set oo = Nothing
    ErrorHandler err, "Reporte"

End Sub



Private Sub txtAnio_GotFocus()
   ' SelectionText txtAnio
End Sub

Private Sub TxtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    End If
    SoloNumeros txtAnio, KeyAscii
End Sub


