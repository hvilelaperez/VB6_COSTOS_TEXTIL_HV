VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmTransferenciaNPS 
   Caption         =   "Transferencia de NPS"
   ClientHeight    =   1365
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4305
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   1365
   ScaleWidth      =   4305
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   960
      TabIndex        =   0
      Top             =   720
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmTransferenciaNPS.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   330
      Left            =   600
      TabIndex        =   1
      Top             =   240
      Width           =   1410
      _ExtentX        =   2487
      _ExtentY        =   582
      _Version        =   393216
      Format          =   88080387
      CurrentDate     =   37987
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   330
      Left            =   2640
      TabIndex        =   3
      Top             =   240
      Width           =   1410
      _ExtentX        =   2487
      _ExtentY        =   582
      _Version        =   393216
      Format          =   88080387
      CurrentDate     =   37987
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Al"
      Height          =   195
      Left            =   2280
      TabIndex        =   4
      Top             =   300
      Width           =   135
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Del"
      Height          =   195
      Left            =   120
      TabIndex        =   2
      Top             =   300
      Width           =   240
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   720
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmTransferenciaNPS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    DTPicker1.Value = Date
    DTPicker2.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        If DTPicker1.Value > DTPicker2.Value Then
            MsgBox "Fecha inicio no debe ser mayor", vbInformation, "Mensaje del Sistema"
            Exit Sub
        End If
        Call IMPRIMIR
        
    Case "SALIR"
        Unload Me
        
End Select
End Sub

Sub IMPRIMIR()
On Error GoTo ErrorImpresion
    Dim oo As Object
     
    Dim Adors1 As New ADODB.Recordset
    Dim rutaLogo As String
    rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
    
    strSQL = " EXEC es_muestra_Transferencia_NPS '" & DTPicker1.Value & "','" & DTPicker2.Value & "'"
    
    Set Adors1 = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    If Adors1.RecordCount > 0 Then
        Set oo = CreateObject("Excel.Application")
            oo.Workbooks.Open vRuta & "\RptTransferencia_NPS.XLT"
            oo.Visible = True
            oo.displayalerts = False
            oo.Run "Reporte", Adors1, rutaLogo, DTPicker1.Value, DTPicker2.Value
        Set oo = Nothing
    Else
        MsgBox "No hay datos para mostrar"
    End If
Exit Sub
ErrorImpresion:
       Screen.MousePointer = vbNormal
        Set oo = Nothing
        MsgBox "Hubo error en la impresion del Reporte" & err.Description, vbCritical, "Impresion"
End Sub
