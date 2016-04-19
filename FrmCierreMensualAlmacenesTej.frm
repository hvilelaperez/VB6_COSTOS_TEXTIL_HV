VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmCierreMensualAlmacenesTej 
   Caption         =   "Cierre Mensual Almacenes Tejeduria"
   ClientHeight    =   2745
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6195
   LinkTopic       =   "Form1"
   ScaleHeight     =   2745
   ScaleWidth      =   6195
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2055
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   6015
      Begin VB.ComboBox cboTipoCierre 
         Height          =   315
         ItemData        =   "FrmCierreMensualAlmacenesTej.frx":0000
         Left            =   2340
         List            =   "FrmCierreMensualAlmacenesTej.frx":000A
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   1515
         Width           =   2490
      End
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   2340
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   360
         Width           =   2490
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   285
         Left            =   2340
         TabIndex        =   3
         Top             =   1125
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   503
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   63504387
         CurrentDate     =   37887
      End
      Begin VB.Label Label4 
         Caption         =   "Tipo de Cierre"
         Height          =   210
         Left            =   1080
         TabIndex        =   8
         Top             =   1560
         Width           =   1155
      End
      Begin VB.Label lblFecCierre 
         Height          =   210
         Left            =   2355
         TabIndex        =   7
         Top             =   810
         Width           =   1680
      End
      Begin VB.Label Label3 
         Caption         =   "Ultimo Cierre"
         Height          =   210
         Left            =   1080
         TabIndex        =   6
         Top             =   810
         Width           =   1155
      End
      Begin VB.Label Label2 
         Caption         =   "Periodo"
         Height          =   210
         Left            =   1080
         TabIndex        =   5
         Top             =   1170
         Width           =   1155
      End
      Begin VB.Label Label1 
         Caption         =   "Almacen"
         Height          =   210
         Left            =   1080
         TabIndex        =   4
         Top             =   420
         Width           =   1155
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   120
      TabIndex        =   9
      Top             =   2160
      Width           =   6000
      _ExtentX        =   10583
      _ExtentY        =   1005
      Custom          =   $"FrmCierreMensualAlmacenesTej.frx":0024
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   550
      ControlSeparator=   120
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   2160
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmCierreMensualAlmacenesTej"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String, rstAux As ADODB.Recordset, bFillingAlm As Boolean


Private Sub cboAlmacen_Click()
    If bFillingAlm Then Exit Sub
    strSQL = "Cod_Almacen = '" & Left(cboAlmacen, 2) & "'"
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        .Find strSQL
        If .EOF Then
            lblFecCierre = ""
        Else
            If Len(!FecCierre) < 10 Then
                lblFecCierre = ""
            Else
                lblFecCierre = Format(!FecCierre, "MMM yyyy")
                dtpAnoMes = DateAdd("m", 1, !FecCierre)
            End If
        End If
    End With
End Sub

Private Sub cboAlmacen_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then SendKeys "{TAB}"
End Sub

Private Sub cboTipoCierre_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then SendKeys "{TAB}"
End Sub

Private Sub dtpAnoMes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then SendKeys "{TAB}"
End Sub

Private Sub Form_Load()
    dtpAnoMes = Date
    cboTipoCierre.ListIndex = 0
    FillAlmacen
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oParent Is Nothing Then oParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "CERRAR"
        CerrarMes
    Case "ERRORES"
        Call Reporte
    Case "STOCKNEGATIVO"
        Load FrmStockNegativo_Teje
            Set FrmStockNegativo_Teje.oParent = Me
            FrmStockNegativo_Teje.TxtAlmacen = Trim(cboAlmacen.Text)
            FrmStockNegativo_Teje.txtAnio.Text = Format(dtpAnoMes, "yyyy")
            FrmStockNegativo_Teje.TxtMes.Text = Format(dtpAnoMes, "mm")
            FrmStockNegativo_Teje.Cargar
            If FrmStockNegativo_Teje.GridEX1.RowCount > 0 Then
                FrmStockNegativo_Teje.Show 1
            Else
              MsgBox "No Existe Stock Negativo para el Almacen , el año y mes Seleccionado"
            End If
        Set FrmStockNegativo_Teje = Nothing
    Case "SALIR"
        Unload Me
    End Select
End Sub

Private Sub Stock_Negativo()
    

End Sub

Private Sub CerrarMes()
On Error GoTo Fin
Dim sTit As String, iAlm As Long
    sTit = "Cierre Mensual Almacenes Tejeduria"
    
    If lblFecCierre = "" Then
        MsgBox "No se puede determinar el ultimo cierre para este Almacen, " & _
        "no se puede continuar", vbExclamation + vbOKOnly, sTit
        Exit Sub
    End If
    
    Screen.MousePointer = 11
    
    iAlm = cboAlmacen.ListIndex
    
    Select Case rstAux!Tip_Item
    Case "H"
        strSQL = "EXEC Tj_cierre_stock_valorizados_mensuales_hilo "
    Case "T"
        strSQL = "EXEC costos_tejeduria_genera_stock_valorizado_acumulado "
    End Select
        
    strSQL = strSQL & "'" & Left(cboAlmacen, 2) & "', '" & Format(dtpAnoMes, _
                "yyyy") & "', '" & Format(dtpAnoMes, "mm") & "', '" & _
             Left(cboTipoCierre, 1) & "'"
    
    ExecuteCommandSQL cCONNECT, strSQL
    
    FillAlmacen
    
    cboAlmacen.ListIndex = iAlm
    
    Screen.MousePointer = 0
    
    MsgBox "Proceso Terminado Satisfactoriamente", vbInformation + vbOKOnly, sTit
Exit Sub
Fin:
    Screen.MousePointer = 0
    MsgBox err.Description, vbCritical + vbOKOnly, sTit
End Sub

Private Sub FillAlmacen()
On Error GoTo Fin
    bFillingAlm = True
    strSQL = "TJO_MUESTRA_ALMACENES_TEJEDURIA"
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    With rstAux
    If .RecordCount > 0 Then .MoveFirst
    cboAlmacen.Clear
    Do Until .EOF
        cboAlmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
        .MoveNext
    Loop
    End With
    bFillingAlm = False
    If cboAlmacen.ListCount > 0 Then cboAlmacen.ListIndex = 0
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly, "Cargar Almacenes"
End Sub

Sub Reporte()
On Error GoTo ErrorImpresion
Dim oo As Object, lvSql As String

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptTej_ErroresSecFecha.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    lvSql = "ct_muestra_errores_Costos_Valorizacion_Textiles '" & Left(cboAlmacen, 2) & " ', '" & Format(dtpAnoMes, "yyyy") & "','" & Format(dtpAnoMes, "mm") & "'"
                
    oo.Run "reporte", Trim(cboAlmacen.Text), Format(dtpAnoMes, "yyyy"), Format(dtpAnoMes, "mm"), lvSql, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte de Guia de Remisión " & err.Description, vbCritical, "Impresion"
End Sub
