VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmPreciosHilosFechas 
   Caption         =   "Evolucion Costos Hilados Valorizados"
   ClientHeight    =   2190
   ClientLeft      =   5490
   ClientTop       =   3675
   ClientWidth     =   4890
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   2190
   ScaleWidth      =   4890
   Begin VB.OptionButton optPrecios 
      Caption         =   "Costos Hilos"
      Height          =   255
      Left            =   840
      TabIndex        =   6
      Top             =   960
      Value           =   -1  'True
      Width           =   1215
   End
   Begin VB.OptionButton optComparacion 
      Caption         =   "Comparacion"
      Height          =   255
      Left            =   2520
      TabIndex        =   5
      Top             =   960
      Width           =   1335
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   840
      TabIndex        =   0
      Top             =   360
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      _Version        =   393216
      Format          =   23855105
      CurrentDate     =   38254
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   375
      Left            =   3000
      TabIndex        =   1
      Top             =   360
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      _Version        =   393216
      Format          =   23855105
      CurrentDate     =   38254
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1200
      TabIndex        =   4
      Top             =   1560
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmPreciosHilosFechas.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   1320
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Hasta :"
      Height          =   195
      Left            =   2400
      TabIndex        =   3
      Top             =   450
      Width           =   510
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Desde :"
      Height          =   195
      Left            =   240
      TabIndex        =   2
      Top             =   450
      Width           =   555
   End
End
Attribute VB_Name = "frmPreciosHilosFechas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Activate()
DTPicker1 = "01/01/" & Format(Date, "yyyy")
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case Is = "IMPRIMIR"
  REPORTE
Case Is = "SALIR"
  Unload Me
End Select
End Sub

Sub REPORTE()

On Error GoTo ErrorImpresion

Dim oo As Object, lvSql As String, rs As New ADODB.Recordset


    Set rs = CargarRecordSetDesconectado("hilado_2004..Hi_Muestra_Precios_Valorizados '" & DTPicker1 & "','" & DTPicker2 & "'", cCONNECT)
    
    If (rs.BOF And rs.EOF) Then
      MsgBox "No Hay Registros que Imprimir", vbInformation, "AVISO"
      Exit Sub
    End If



    Set oo = CreateObject("excel.application")
    
    If optPrecios Then
      oo.Workbooks.Open vRuta & "\Precios Hilos.xlt"
    Else
      oo.Workbooks.Open vRuta & "\Precios Hilos Comp.xlt"
    End If
    
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", rs
    Set oo = Nothing
    Set rs = Nothing
    Unload Me
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub
