VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowDet 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3495
   ClientLeft      =   2355
   ClientTop       =   2385
   ClientWidth     =   6240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3495
   ScaleWidth      =   6240
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4920
      TabIndex        =   1
      Top             =   2835
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~1~~0~Falso~Falso~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridDet 
      Height          =   2475
      Left            =   120
      TabIndex        =   0
      Top             =   135
      Width           =   6045
      _ExtentX        =   10663
      _ExtentY        =   4366
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmShowDet.frx":0000
      Column(2)       =   "frmShowDet.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmShowDet.frx":016C
      FormatStyle(2)  =   "frmShowDet.frx":02A4
      FormatStyle(3)  =   "frmShowDet.frx":0354
      FormatStyle(4)  =   "frmShowDet.frx":0408
      FormatStyle(5)  =   "frmShowDet.frx":04E0
      FormatStyle(6)  =   "frmShowDet.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmShowDet.frx":0678
   End
End
Attribute VB_Name = "frmShowDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public oParent As Object
Public sQuery As String

Sub CARGAR_DATOS()
On Error GoTo Cargar_DatosErr
Set GridDet.ADORecordset = CargarRecordSetDesconectado(sQuery, cCONNECT)
Exit Sub
Cargar_DatosErr:
    ErrorHandler err, "Cargar_Datos"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Unload Me
End Sub
