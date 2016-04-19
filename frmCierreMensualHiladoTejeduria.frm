VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmCierreMensualHiladoTejeduria 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cierre Mensual Hilado Tejeduria"
   ClientHeight    =   2130
   ClientLeft      =   2715
   ClientTop       =   2295
   ClientWidth     =   5430
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2130
   ScaleWidth      =   5430
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboTipoCierre 
      Height          =   315
      ItemData        =   "frmCierreMensualHiladoTejeduria.frx":0000
      Left            =   1260
      List            =   "frmCierreMensualHiladoTejeduria.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1080
      Width           =   2490
   End
   Begin VB.ComboBox cboAlmacen 
      Height          =   315
      Left            =   1320
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   4095
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1440
      TabIndex        =   2
      Top             =   1560
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmCierreMensualHiladoTejeduria.frx":0024
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MSComCtl2.DTPicker DTAnoMes 
      Height          =   330
      Left            =   1320
      TabIndex        =   1
      Top             =   600
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   582
      _Version        =   393216
      CustomFormat    =   "MM / yyyy"
      Format          =   58654723
      CurrentDate     =   37987
   End
   Begin VB.Label Label4 
      Caption         =   "Tipo de Cierre"
      Height          =   210
      Left            =   120
      TabIndex        =   6
      Top             =   1125
      Width           =   1155
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   1080
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Almacen:"
      Height          =   195
      Index           =   2
      Left            =   120
      TabIndex        =   4
      Top             =   195
      Width           =   660
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Año/Mes :"
      Height          =   195
      Left            =   120
      TabIndex        =   3
      Top             =   675
      Width           =   750
   End
End
Attribute VB_Name = "frmCierreMensualHiladoTejeduria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim sCod_Almacen, sDes_Almacen As String

Private Sub cboAlmacen_Click()
sCod_Almacen = Mid(Me.cboAlmacen.Text, 1, 2)
sDes_Almacen = Mid(Me.cboAlmacen.Text, 3)
End Sub

Private Sub Form_Load()
  FillAlmacen
End Sub

Private Sub Form_Unload(Cancel As Integer)
  If Not oparent Is Nothing Then oparent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim sFecha As Date, lvSql As String

On Error GoTo hand


Select Case ActionName

Case Is = "CIERRE"
  sFecha = "01 " & Format(DTAnoMes, "MMM yyyy")
  sFecha = DateAdd("m", 1, sFecha)
  sFecha = DateAdd("d", -1, sFecha)
  If MsgBox("ESTA SEGURO DE CERRAR ESTE MES", vbYesNo, "AVISO") = vbYes Then
    Screen.MousePointer = vbHourglass
    lvSql = "Tj_cierre_stock_valorizados_mensuales_hilo '" & sCod_Almacen & "','" & Year(DTAnoMes) & "','" & Format(Month(DTAnoMes), "00") & "', '" & _
             Left(cboTipoCierre, 1) & "'"
             
    ExecuteCommandSQL cCONNECT, lvSql
    Screen.MousePointer = vbDefault
    MsgBox "EL MES SE HA CERRADO CORRECTAMENE", vbInformation, "AVISO"
  End If
Case Is = "SALIR"
  Unload Me
End Select


Screen.MousePointer = vbDefault

Exit Sub
hand:
    Screen.MousePointer = vbDefault
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub

Private Sub FillAlmacen()
On Error GoTo Fin

    Dim strSQL As String
    strSQL = "TX_MUESTRA_ALMACEN_HILADOS_TEJEDURIA '$'"
    strSQL = VBsprintf(strSQL, vusu)
    Call LlenaCombo(Me.cboAlmacen, strSQL, cCONNECT)
    If cboAlmacen.ListCount > 0 Then cboAlmacen.ListIndex = 0
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly
End Sub

