VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmCierreCostosAsignacionGuias 
   Caption         =   "Cierre Costos Asignación Guías"
   ClientHeight    =   2790
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5910
   LinkTopic       =   "Form1"
   ScaleHeight     =   2790
   ScaleWidth      =   5910
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1500
      Left            =   240
      TabIndex        =   0
      Top             =   300
      Width           =   5370
      Begin VB.OptionButton OptGsersinfac 
         Caption         =   "Guias Servicios / Avios sin facturar   "
         Height          =   270
         Left            =   375
         TabIndex        =   3
         Top             =   810
         Width           =   2985
      End
      Begin VB.OptionButton OptAnoMesCerrar 
         Caption         =   "Ano Mes a Cerrar"
         Height          =   210
         Left            =   375
         TabIndex        =   2
         Top             =   360
         Width           =   1770
      End
      Begin MSComCtl2.DTPicker dtpAnoMes1 
         Height          =   330
         Left            =   3450
         TabIndex        =   4
         Top             =   255
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   62455811
         CurrentDate     =   37887
      End
      Begin MSComCtl2.DTPicker dtpAnoMes2 
         Height          =   330
         Left            =   3450
         TabIndex        =   5
         Top             =   765
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   582
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   62455811
         CurrentDate     =   37887
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1620
      TabIndex        =   1
      Top             =   2100
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~CIERRE~True~True~&Cierre~0~0~1~~0~False~False~&Cierre~~1~0~SALIR~True~True~&Salir~1~0~3~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   480
      Top             =   2100
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmCierreCostosAsignacionGuias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
dtpAnoMes1.Value = DevuelveCampo("select left(ano_mes_cierre_costos,4)+'/'+ right(ano_mes_cierre_costos,2)as ano_mes_cierre_costos  from  tg_control", cCONNECT)
dtpAnoMes2.Value = DevuelveCampo("select left(ano_mes_cierre_costos,4)+'/'+ right(ano_mes_cierre_costos,2)as ano_mes_cierre_costos  from  tg_control", cCONNECT)

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "CIERRE"
       Call cierre
    Case "SALIR"
        Unload Me
End Select
End Sub



Sub cierre()

On Error GoTo hand

        If MsgBox("Esta seguro de realizar el cierre", vbInformation + vbYesNo, "AVISO") = vbYes Then
'          strSQL = "EXEC RH_Cargar_Tareo_Utilidades '" & a & "','" & b & "'"
'
'            If ExecuteSQL(cCONNECT, strSQL) = -1 Then
'
'                MsgBox "El cierre se realizo exitosamente", vbInformation, "Cierre"
'
'            End If
'
        End If

    Exit Sub
hand:
    ErrorHandler err, "Cierre"
End Sub
