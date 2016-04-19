VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form Frm_DetalleNegativos 
   ClientHeight    =   5280
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10740
   LinkTopic       =   "Form1"
   ScaleHeight     =   5280
   ScaleWidth      =   10740
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   8280
      TabIndex        =   1
      Top             =   4680
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_DetalleNegativos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4545
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10725
      _ExtentX        =   18918
      _ExtentY        =   8017
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "Frm_DetalleNegativos.frx":0090
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "Frm_DetalleNegativos.frx":03E2
      Column(2)       =   "Frm_DetalleNegativos.frx":04AA
      FormatStylesCount=   8
      FormatStyle(1)  =   "Frm_DetalleNegativos.frx":054E
      FormatStyle(2)  =   "Frm_DetalleNegativos.frx":0686
      FormatStyle(3)  =   "Frm_DetalleNegativos.frx":0736
      FormatStyle(4)  =   "Frm_DetalleNegativos.frx":07EA
      FormatStyle(5)  =   "Frm_DetalleNegativos.frx":08C2
      FormatStyle(6)  =   "Frm_DetalleNegativos.frx":097A
      FormatStyle(7)  =   "Frm_DetalleNegativos.frx":0A5A
      FormatStyle(8)  =   "Frm_DetalleNegativos.frx":0F12
      ImageCount      =   1
      ImagePicture(1) =   "Frm_DetalleNegativos.frx":135E
      PrinterProperties=   "Frm_DetalleNegativos.frx":16B0
   End
End
Attribute VB_Name = "Frm_DetalleNegativos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
'Public Ado As ADODB.Recordset
Public Function Buscar() As Boolean
On Error GoTo fin

Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'Ado = Me.GridEX1.ADORecordset

GridEX1.Columns("Descripcion").Width = 3000
GridEX1.Columns("Cod_Color").Width = 1000
GridEX1.Columns("Ot").Width = 900
GridEX1.Columns("Nombre_Color").Width = 2000

Exit Function
fin:
 MsgBox err.Description
End Function


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        Call Reporte
    Case "SALIR"
        Unload Me
    End Select
End Sub

Sub Reporte()
On Error GoTo fin
Dim uu As Object
Dim strSQL1 As String
Dim sRuta_Logo As String

strSQL1 = "SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
sRuta_Logo = DevuelveCampo(strSQL1, cCONNECT)

Set uu = CreateObject("excel.application")
    uu.workbooks.Open App.Path & "\RptDetalleNegativos.xlt"
    uu.Visible = True
    uu.displayalerts = False
    uu.run "Reporte", sRuta_Logo, CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set uu = Nothing
    Exit Sub
fin:
    Set uu = Nothing
    MsgBox err.Description
End Sub
