VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmClasificacionDetalle 
   Caption         =   "Detalle Clasificacion"
   ClientHeight    =   6120
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11625
   LinkTopic       =   "Form1"
   ScaleHeight     =   6120
   ScaleWidth      =   11625
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1560
      TabIndex        =   0
      Top             =   5520
      Width           =   7530
      _ExtentX        =   13282
      _ExtentY        =   900
      Custom          =   $"FrmClasificacionDetalle_01.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   615
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   11535
      Begin VB.TextBox TxtDescripcion 
         Enabled         =   0   'False
         Height          =   285
         Left            =   3480
         TabIndex        =   5
         Top             =   200
         Width           =   6015
      End
      Begin VB.TextBox TxtCorrelativo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2760
         TabIndex        =   3
         Top             =   200
         Width           =   615
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Clasificacion"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   1080
         TabIndex        =   4
         Top             =   240
         Width           =   1095
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4665
      Left            =   0
      TabIndex        =   1
      Top             =   720
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   8229
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmClasificacionDetalle_01.frx":01CC
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmClasificacionDetalle_01.frx":051E
      Column(2)       =   "FrmClasificacionDetalle_01.frx":05E6
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmClasificacionDetalle_01.frx":068A
      FormatStyle(2)  =   "FrmClasificacionDetalle_01.frx":07C2
      FormatStyle(3)  =   "FrmClasificacionDetalle_01.frx":0872
      FormatStyle(4)  =   "FrmClasificacionDetalle_01.frx":0926
      FormatStyle(5)  =   "FrmClasificacionDetalle_01.frx":09FE
      FormatStyle(6)  =   "FrmClasificacionDetalle_01.frx":0AB6
      FormatStyle(7)  =   "FrmClasificacionDetalle_01.frx":0B96
      FormatStyle(8)  =   "FrmClasificacionDetalle_01.frx":104E
      ImageCount      =   1
      ImagePicture(1) =   "FrmClasificacionDetalle_01.frx":149A
      PrinterProperties=   "FrmClasificacionDetalle_01.frx":17EC
   End
End
Attribute VB_Name = "FrmClasificacionDetalle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Add As Integer
Public fechaClasificacion As String

Sub CARGA_GRID()
strSQL = "CC_Muestra_Detalles_Conf_Clasificacion " & Val(TxtCorrelativo.Text)
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Secuencia").Width = 550
GridEX1.Columns("Cod_Fabrica").Width = 700
GridEX1.Columns("Cod_OrdPro").Width = 800
GridEX1.Columns("Cod_Present").Width = 650
GridEX1.Columns("Des_Present").Width = 1500
GridEX1.Columns("Fecha_Clasificacion").Width = 1400
GridEX1.Columns("Cod_Area_CC").Width = 0
GridEX1.Columns("cod_motivo").Width = 0
GridEX1.Columns("descripcion").Width = 2300
GridEX1.Columns("Num_Prendas").Width = 850

GridEX1.Columns("Secuencia").Caption = "Sec"
GridEX1.Columns("Cod_Fabrica").Caption = "Fabrica"
GridEX1.Columns("Cod_OrdPro").Caption = "OP"
GridEX1.Columns("Cod_Present").Visible = False
GridEX1.Columns("Des_Present").Caption = "Nom. Present"
GridEX1.Columns("Fecha_Clasificacion").Caption = "Clasificacion"
GridEX1.Columns("cod_motivo").Caption = "Motivo"
GridEX1.Columns("descripcion").Caption = "Nombre Motivo"
GridEX1.Columns("Num_Prendas").Caption = "Prendas"
End Sub









Public Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    Load FrmManteClasificacionDetNormal
    FrmManteClasificacionDetNormal.sAccion = "I"
    FrmManteClasificacionDetNormal.fecClasificacion = fechaClasificacion
    FrmManteClasificacionDetNormal.sNum_Corre = Val(TxtCorrelativo.Text)
    FrmManteClasificacionDetNormal.sFlg = 0
    FrmManteClasificacionDetNormal.Show vbModal
    Set FrmManteClasificacionDetNormal = Nothing
    CARGA_GRID
Case "MODIFICAR"
    Load FrmManteClasificacionDetNormal
    FrmManteClasificacionDetNormal.sAccion = "U"
    FrmManteClasificacionDetNormal.sNum_Corre = Val(TxtCorrelativo.Text)
    FrmManteClasificacionDetNormal.Secuencia = GridEX1.Value(GridEX1.Columns("Secuencia").Index)
    FrmManteClasificacionDetNormal.TxtCod_Fabrica.Text = GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index)
    FrmManteClasificacionDetNormal.Txtcod_OrdPro.Text = GridEX1.Value(GridEX1.Columns("cod_ordpro").Index)
    FrmManteClasificacionDetNormal.Txtcod_Present.Text = GridEX1.Value(GridEX1.Columns("Cod_Present").Index)
    FrmManteClasificacionDetNormal.TxtDes_Present.Text = GridEX1.Value(GridEX1.Columns("Des_Present").Index)
    FrmManteClasificacionDetNormal.TxtCod_Motivo.Text = GridEX1.Value(GridEX1.Columns("Cod_Motivo").Index)
    FrmManteClasificacionDetNormal.TxtDes_Motivo.Text = GridEX1.Value(GridEX1.Columns("Descripcion").Index)
    FrmManteClasificacionDetNormal.TxtTalla.Text = GridEX1.Value(GridEX1.Columns("Cod_Talla").Index)
    FrmManteClasificacionDetNormal.TxtPrendas.Text = GridEX1.Value(GridEX1.Columns("Num_Prendas").Index)
    FrmManteClasificacionDetNormal.fecClasificacion = GridEX1.Value(GridEX1.Columns("Fecha_Clasificacion").Index)
    FrmManteClasificacionDetNormal.sFlg = 1
    FrmManteClasificacionDetNormal.Show vbModal
    Set FrmManteClasificacionDetNormal = Nothing
    CARGA_GRID
Case "MASIVA"
    Load FrmManteClasificacionDetalle
    FrmManteClasificacionDetalle.sNum_Corre = Val(TxtCorrelativo.Text)
    FrmManteClasificacionDetalle.CARGA_GRID
    FrmManteClasificacionDetalle.fecClasificacion = fechaClasificacion
    FrmManteClasificacionDetalle.Show vbModal
    Set FrmManteClasificacionDetalle = Nothing
    CARGA_GRID
Case "ELIMINAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Call Eliminar
    CARGA_GRID
Case "IMPRIMIR"
    Call Reporte
Case "SALIR"
    Unload Me
End Select
End Sub

Sub Eliminar()
Dim sAccion As String, Mensaje As Variant
On Error GoTo errEliminar

sAccion = "D"
Mensaje = MsgBox("¿SEguro que desea eliminar el registro?", vbYesNo)
If Mensaje = vbNo Then Exit Sub

strSQL = "CC_Up_Man_CC_Conf_Detalle_Clasificacion '" & sAccion & "'," & Val(TxtCorrelativo.Text) & "," & Val(GridEX1.Value(GridEX1.Columns("secuencia").Index)) & ",'" & _
                                                GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("cod_ordpro").Index) & "','" & GridEX1.Value(GridEX1.Columns("cod_present").Index) & "','" & _
                                                GridEX1.Value(GridEX1.Columns("cod_motivo").Index) & "'," & Val(GridEX1.Value(GridEX1.Columns("num_prendas").Index)) & ",'" & GridEX1.Value(GridEX1.Columns("cod_talla").Index) & "','" & fechaClasificacion & "'"
ExecuteCommandSQL cCONNECT, strSQL
Exit Sub
errEliminar:
    ErrorHandler err, "Eliminar"
End Sub


Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptClasificacionSegundas.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Val(TxtCorrelativo.Text), cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub
