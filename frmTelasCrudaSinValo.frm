VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmTelasCrudaSinValo 
   Caption         =   "Telas Crudas Sin Valorizar"
   ClientHeight    =   5295
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8775
   LinkTopic       =   "Form1"
   ScaleHeight     =   5295
   ScaleWidth      =   8775
   StartUpPosition =   3  'Windows Default
   Begin GridEX20.GridEX GridEX1 
      Height          =   4455
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8535
      _ExtentX        =   15055
      _ExtentY        =   7858
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      RowHeight       =   19
      HideSelection   =   2
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmTelasCrudaSinValo.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmTelasCrudaSinValo.frx":0352
      Column(2)       =   "frmTelasCrudaSinValo.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmTelasCrudaSinValo.frx":04BE
      FormatStyle(2)  =   "frmTelasCrudaSinValo.frx":05F6
      FormatStyle(3)  =   "frmTelasCrudaSinValo.frx":06A6
      FormatStyle(4)  =   "frmTelasCrudaSinValo.frx":075A
      FormatStyle(5)  =   "frmTelasCrudaSinValo.frx":0832
      FormatStyle(6)  =   "frmTelasCrudaSinValo.frx":08EA
      FormatStyle(7)  =   "frmTelasCrudaSinValo.frx":09CA
      FormatStyle(8)  =   "frmTelasCrudaSinValo.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmTelasCrudaSinValo.frx":12CE
      PrinterProperties=   "frmTelasCrudaSinValo.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   540
      Left            =   3735
      TabIndex        =   1
      Top             =   4680
      Width           =   1305
      _ExtentX        =   2302
      _ExtentY        =   953
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~1~~0~Falso~Falso~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1255
      ControlHeigth   =   510
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmTelasCrudaSinValo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim strSql As String

Public CodAreaCostos As String
Public Ano As String
Public Mes As String
Public CodConcepto As String

Private Sub Form_Load()

FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)

Buscar

End Sub

Sub Buscar()
On Error GoTo drpDepurar



  strSql = "Costos_Ti_Muestras_Telas_Crudas_sin_Valorizar '" & CodAreaCostos & "','" & Ano & "','" & Mes & "'"
  Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
  

  
Exit Sub

drpDepurar:
  ErrorHandler err, "Buscar"
  
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim fnuevo As Boolean
Dim proceso As String

Select Case ActionName
   
    Case "SALIR"
        Unload Me
End Select
End Sub
