VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmDetalleProcesosTinto 
   Caption         =   "Detalle Por Proceso "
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
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmDetalleProcesosTinto.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmDetalleProcesosTinto.frx":0352
      Column(2)       =   "frmDetalleProcesosTinto.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmDetalleProcesosTinto.frx":04BE
      FormatStyle(2)  =   "frmDetalleProcesosTinto.frx":05F6
      FormatStyle(3)  =   "frmDetalleProcesosTinto.frx":06A6
      FormatStyle(4)  =   "frmDetalleProcesosTinto.frx":075A
      FormatStyle(5)  =   "frmDetalleProcesosTinto.frx":0832
      FormatStyle(6)  =   "frmDetalleProcesosTinto.frx":08EA
      FormatStyle(7)  =   "frmDetalleProcesosTinto.frx":09CA
      FormatStyle(8)  =   "frmDetalleProcesosTinto.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmDetalleProcesosTinto.frx":12CE
      PrinterProperties=   "frmDetalleProcesosTinto.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   540
      Left            =   1560
      TabIndex        =   1
      Top             =   4680
      Width           =   5400
      _ExtentX        =   9525
      _ExtentY        =   953
      Custom          =   $"frmDetalleProcesosTinto.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1255
      ControlHeigth   =   510
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmDetalleProcesosTinto"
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
    Me.Caption = "Detalle por Proceso Area :" & CodAreaCostos & "-Ano/Mes:" & Ano & "/" & Mes & "-Concepto:" & Me.CodConcepto
Buscar
FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
End Sub

Sub Buscar()
On Error GoTo drpDepurar



  strSql = "COSTOS_Muestra_Costos_Conceptos_Areas_Mes_Proceso_Tinto '" & CodAreaCostos & "','" & Ano & "','" & Mes & "','" & CodConcepto & "'"
  Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
  

  
Exit Sub

drpDepurar:
  ErrorHandler err, "Buscar"
  
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim fnuevo As Boolean
Dim proceso As String

Select Case ActionName
    Case "ADICIONAR"
        Load frmAdiccionaDetalleProceso
        frmAdiccionaDetalleProceso.CodAreaCostos = Me.CodAreaCostos
        frmAdiccionaDetalleProceso.Ano = Me.Ano
        frmAdiccionaDetalleProceso.Mes = Me.Mes
        frmAdiccionaDetalleProceso.CodConcepto = Me.CodConcepto
        frmAdiccionaDetalleProceso.sopcion = "I"
        frmAdiccionaDetalleProceso.Caption = "Nuevo Concepto Ano Mes Proceso"
        frmAdiccionaDetalleProceso.Show 1
        
        Set frmAdiccionaDetalleProceso = Nothing
        Buscar
    Case "MODIFICAR"
        
        
        If Me.GridEX1.RowCount = 0 Then Exit Sub
        
        Dim frmADP As New frmAdiccionaDetalleProceso
        frmADP.CodAreaCostos = Me.CodAreaCostos
        frmADP.Ano = Me.Ano
        frmADP.Mes = Me.Mes
        frmADP.CodConcepto = Me.CodConcepto
        frmADP.sopcion = "U"

        frmADP.txtCod = GridEX1.Value(GridEX1.Columns("Cod_Proceso_Tinto").Index)
        frmADP.txtDes = GridEX1.Value(GridEX1.Columns("Descripcion").Index)


        frmADP.txtSoles = GridEX1.Value(GridEX1.Columns("Importe_Soles").Index)
        frmADP.txtDolares = GridEX1.Value(GridEX1.Columns("Importe_Dolares").Index)
        frmADP.Caption = "Modifica Concepto Ano Mes Proceso"
        frmADP.UbicarPrimerText
        frmADP.Show 1
                          
        Set frmADP = Nothing
        proceso = GridEX1.Value(GridEX1.Columns("Cod_Proceso_Tinto").Index)
        
        Buscar
        fnuevo = GridEX1.Find(GridEX1.Columns("Cod_Proceso_Tinto").Index, jgexGreaterThanOrEqualTo, proceso)
        
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        If MsgBox("ESTA SEGURO DE ELIMINAR ESTE Proceso", vbYesNo, "ELIMINACION") = vbYes Then
          strSql = "COSTOS_UP_MAN_Costos_Conceptos_Areas_Mes_Proceso_Tinto '" & "D" & "','" & CodAreaCostos & "','" & Ano & "','" & Mes & "','" & CodConcepto & "','" & GridEX1.Value(GridEX1.Columns("Cod_Proceso_Tinto").Index) & "','0','0'"
          ExecuteCommandSQL cCONNECT, strSql
          Buscar
       End If
    Case "SALIR"
        Unload Me
End Select
End Sub
