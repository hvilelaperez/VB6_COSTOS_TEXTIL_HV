VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_TelaServTeje 
   Caption         =   "Telas en Servicio Tejeduria-Post Tejido Mensual"
   ClientHeight    =   6795
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11595
   LinkTopic       =   "Form1"
   ScaleHeight     =   6795
   ScaleWidth      =   11595
   StartUpPosition =   3  'Windows Default
   Begin GridEX20.GridEX GridEX1 
      Height          =   4455
      Left            =   0
      TabIndex        =   7
      Top             =   1440
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   7858
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "Frm_TelaServTeje.frx":0000
      Column(2)       =   "Frm_TelaServTeje.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "Frm_TelaServTeje.frx":016C
      FormatStyle(2)  =   "Frm_TelaServTeje.frx":02A4
      FormatStyle(3)  =   "Frm_TelaServTeje.frx":0354
      FormatStyle(4)  =   "Frm_TelaServTeje.frx":0408
      FormatStyle(5)  =   "Frm_TelaServTeje.frx":04E0
      FormatStyle(6)  =   "Frm_TelaServTeje.frx":0598
      ImageCount      =   0
      PrinterProperties=   "Frm_TelaServTeje.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4567
      TabIndex        =   6
      Top             =   6120
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_TelaServTeje.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   1410
      TabIndex        =   0
      Top             =   0
      Width           =   8775
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "&Buscar"
         Height          =   495
         Left            =   6720
         TabIndex        =   8
         Top             =   480
         Width           =   1695
      End
      Begin VB.TextBox txtDes_Almacen 
         Height          =   285
         Left            =   2040
         TabIndex        =   3
         Top             =   360
         Width           =   3015
      End
      Begin VB.TextBox txtCod_Almacen 
         Height          =   285
         Left            =   1320
         TabIndex        =   2
         Top             =   360
         Width           =   735
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   1320
         TabIndex        =   4
         Top             =   840
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   60882947
         CurrentDate     =   38983
      End
      Begin VB.Label Label2 
         Caption         =   "Año-Mes:"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   870
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Almacen:"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   855
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6120
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_TelaServTeje"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String

Private Sub cmdBuscar_Click()
Mostrar
End Sub


Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
    Me.cmdBuscar.SetFocus
End If
End Sub

Private Sub Form_Load()
Me.dtpAnoMes = Date
End Sub

Function Buscar_Almacen(ByVal tipo As Integer)
Dim strSQL As String
    Select Case tipo
        Case 1:
                strSQL = "select Nom_Almacen from lg_almacen where tip_item = 'T' AND TIP_PRESENTACION = 'C' AND ULT_MOVSTK_ENTRADAS > 0 AND cod_almacen = '" & Me.txtCod_Almacen.Text & "'"
                Me.txtDes_Almacen.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                Me.dtpAnoMes.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If tipo = 2 Then
                    oTipo.sQuery = "select Cod_Almacen as Codigo, Nom_Almacen as Descripcion from lg_almacen where tip_item = 'T' AND TIP_PRESENTACION = 'C' AND ULT_MOVSTK_ENTRADAS > 0 AND Nom_Almacen LIKE '" & Trim(Me.txtDes_Almacen.Text) & "%'"
                Else
                    oTipo.sQuery = "select Cod_Almacen , Nom_Almacen from lg_almacen where tip_item = 'T' AND TIP_PRESENTACION = 'C' AND ULT_MOVSTK_ENTRADAS > 0"
                End If
                
                oTipo.Cargar_Datos
                oTipo.Show 1
                If Codigo <> "" Then
                    Me.txtCod_Almacen.Text = Trim(Codigo)
                    Me.txtDes_Almacen.Text = Trim(Descripcion)
                    Me.dtpAnoMes.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Function

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        Reporte_XLT
    Case "SALIR"
        Unload Me
End Select
End Sub

Private Sub txtCod_Almacen_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Me.txtCod_Almacen.Text = "" Then
        Buscar_Almacen 3
    Else
        Buscar_Almacen 1
    End If
End If
Call SoloNumeros(Me.txtCod_Almacen, KeyAscii, False, 0, 2)
End Sub

Sub Mostrar()
Dim vCod_Almacen As String
Dim sAno As String
Dim sMes As String
Dim strSQL As String
On Error GoTo Fall
    vCod_Almacen = Trim(Me.txtCod_Almacen.Text)
    sAno = Format(dtpAnoMes, "yyyy")
    sMes = Format(dtpAnoMes, "mm")
    strSQL = "COSTOS_SERVICIOS_TEJEDURIA_POST_TEJIDO_FABRICA_SIN_TEJEDURIA '" & vCod_Almacen & "','" & sAno & "','" & sMes & "'"
    Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
Exit Sub
Fall:
MsgBox err.Description
End Sub

Sub Reporte_XLT()
Dim strSQL As String
Dim vCod_Almacen As String
Dim sAno As String
Dim sMes As String
Dim oo As Object
Dim sLogo As String
On Error GoTo Fall
    
    sLogo = DevuelveCampo("SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA = '" & vemp & "'", cCONNECT)
    vCod_Almacen = Trim(Me.txtCod_Almacen.Text) & " - " & Trim(Me.txtDes_Almacen.Text)
    sAno = Format(dtpAnoMes, "yyyy")
    sMes = Format(dtpAnoMes, "mm")
    
Set oo = CreateObject("Excel.Application")
    oo.workbooks.Open vRuta & "\Rpt_TelSerTej.xlt"
    oo.Visible = True
    oo.displayalerts = False
    oo.run "Reporte", sLogo, Me.GridEX1.ADORecordset, vCod_Almacen, sAno, sMes
Exit Sub
Fall:
MsgBox err.Description
End Sub
