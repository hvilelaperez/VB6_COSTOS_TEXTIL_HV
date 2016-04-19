VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmCierredelDia 
   Caption         =   "Cierre del Dia"
   ClientHeight    =   2070
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4455
   LinkTopic       =   "Form1"
   ScaleHeight     =   2070
   ScaleWidth      =   4455
   StartUpPosition =   3  'Windows Default
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   2280
      TabIndex        =   0
      Top             =   240
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   23855105
      CurrentDate     =   38328
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   840
      TabIndex        =   1
      Top             =   1320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmCierredelDia.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   375
      Left            =   2280
      TabIndex        =   2
      Top             =   720
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   23855105
      CurrentDate     =   38328
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Fecha Ult Cierre"
      Height          =   195
      Left            =   480
      TabIndex        =   4
      Top             =   240
      Width           =   1140
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Fecha Dia Abierto"
      Height          =   195
      Left            =   480
      TabIndex        =   3
      Top             =   720
      Width           =   1275
   End
End
Attribute VB_Name = "frmCierredelDia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Fecha As Date
Dim FechaFiaAbierto As Date

Private Sub Form_Load()
    txt_Fecha = FixNulos(DevuelveCampo("select Fec_Ult_Cierre from tg_control ", cCONNECT), vbString)
    Fecha = IIf(txt_Fecha = "", Date, txt_Fecha)
    DTPicker1.Value = Fecha
    txt_Fecha = FixNulos(DevuelveCampo("select Fec_Dia_Abierto from tg_control ", cCONNECT), vbString)
    Fecha = IIf(txt_Fecha = "", Date, txt_Fecha)
    FechaFiaAbierto = Fecha
    DTPicker2.Value = Fecha
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
  Case "ACEPTAR"
    CerrarMes
  Case "CANCELAR"
        Unload Me
End Select
End Sub


Private Sub CerrarMes()
On Error GoTo Fin
Dim sTit As String, iAlm As Long
    sTit = "Cierre Diario Almacen Saldos"
      
        
    Screen.MousePointer = 11
            
    strSQL = "EXEC vt_Cierre_Segundas    '" & FechaFiaAbierto & "','" & DTPicker2 & "'"
           
    
    ExecuteCommandSQL cCONNECT, strSQL
    Screen.MousePointer = 0
    MsgBox "Proceso Terminado Satisfactoriamente", vbInformation + vbOKOnly, sTit
Exit Sub
Fin:
    Screen.MousePointer = 0
    MsgBox err.Description, vbCritical + vbOKOnly, sTit
End Sub
