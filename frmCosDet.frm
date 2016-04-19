VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmCosDet 
   Caption         =   "Form1"
   ClientHeight    =   6495
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13620
   LinkTopic       =   "Form1"
   ScaleHeight     =   6495
   ScaleWidth      =   13620
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   11040
      TabIndex        =   1
      Top             =   5880
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmCosDet.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX gexLista 
      Height          =   5685
      Left            =   60
      TabIndex        =   0
      Top             =   105
      Width           =   13455
      _ExtentX        =   23733
      _ExtentY        =   10028
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmCosDet.frx":0090
      Column(2)       =   "frmCosDet.frx":0158
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmCosDet.frx":01FC
      FormatStyle(2)  =   "frmCosDet.frx":0334
      FormatStyle(3)  =   "frmCosDet.frx":03E4
      FormatStyle(4)  =   "frmCosDet.frx":0498
      FormatStyle(5)  =   "frmCosDet.frx":0570
      FormatStyle(6)  =   "frmCosDet.frx":0628
      ImageCount      =   0
      PrinterProperties=   "frmCosDet.frx":0708
   End
End
Attribute VB_Name = "frmCosDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sDes As String, sCod_fabrica As String, sCod_OrdPro As String
Dim strSQL As String, sErr As String, sTit As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "VERDET"
        Select Case sDes
        Case "Telas"
        frmCosDetIn.sCod_fabrica = sCod_fabrica
        frmCosDetIn.sCod_OrdPro = sCod_OrdPro
        frmCosDetIn.scod_tela = gexLista.Value(gexLista.Columns("Tela").Index)
        frmCosDetIn.sCod_Comb = gexLista.Value(gexLista.Columns("Comb").Index)
        frmCosDetIn.sCod_Color = gexLista.Value(gexLista.Columns("Color").Index)
        frmCosDetIn.sCod_Talla = gexLista.Value(gexLista.Columns("Talla").Index)
        frmCosDetIn.sAno = gexLista.Value(gexLista.Columns("Ano").Index)
        frmCosDetIn.sMes = gexLista.Value(gexLista.Columns("Mes").Index)
        frmCosDetIn.MostrarLista
        frmCosDetIn.Show vbModal
        Case "Servicios"
        frmCosDetCnf.sCod_fabrica = sCod_fabrica
        frmCosDetCnf.sCod_OrdPro = sCod_OrdPro
        frmCosDetCnf.sCod_Almacen = gexLista.Value(gexLista.Columns("Nom_Almacen").Index)
        frmCosDetCnf.sAno = gexLista.Value(gexLista.Columns("Ano").Index)
        frmCosDetCnf.sMes = gexLista.Value(gexLista.Columns("Mes").Index)
        frmCosDetCnf.sProceso = gexLista.Value(gexLista.Columns("Proceso").Index)
        frmCosDetCnf.MostrarLista
        frmCosDetCnf.Show vbModal
        
        'Case "Mano Obra Directa"
        Case "Manufactura"
        frmDetalleManoObra.sCodfabrica = sCod_fabrica
        frmDetalleManoObra.sCod_OrdPro = sCod_OrdPro
         frmDetalleManoObra.sAnio = Left(gexLista.Value(gexLista.Columns(4).Index), 4)
         frmDetalleManoObra.sSem = Right(gexLista.Value(gexLista.Columns(4).Index), 2)
        frmDetalleManoObra.sSector = gexLista.Value(gexLista.Columns("Sector").Index)
        frmDetalleManoObra.MostrarLista
        frmDetalleManoObra.Show vbModal
        
        
        End Select
    Case "SALIR"
        Unload Me
    End Select
End Sub

Public Sub MostrarDet()
On Error GoTo ErrDet
Dim fmcAux As JSFmtCondition
    
    Me.Caption = "Detalle de Costos " & sDes
    
    Screen.MousePointer = 11
    
    Select Case sDes
    Case "Telas"
        strSQL = "EXEC ct_consulta_costos_telas_op '" & sCod_fabrica & _
               "', '" & sCod_OrdPro & "'"
    Case "Avios"
        strSQL = "EXEC ct_consulta_costos_avios_op '" & sCod_fabrica & _
               "', '" & sCod_OrdPro & "'"
    'Case "Mano Obra Directa"
    Case "Manufactura"
        strSQL = "EXEC ct_consulta_costos_mo_op '" & sCod_fabrica & _
               "', '" & sCod_OrdPro & "'"
    Case "Servicios"
        strSQL = "EXEC ct_consulta_costos_servicios_confeccion_op '" & _
               sCod_fabrica & "', '" & sCod_OrdPro & "'"
    Case "Gastos Generales"
        strSQL = "EXEC ct_consulta_gastos_generales_op '" & _
               sCod_fabrica & "', '" & sCod_OrdPro & "'"
    End Select
    
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set fmcAux = gexLista.FmtConditions.Add(gexLista.Columns("Tipo").Index, jgexEqual, 2)
    fmcAux.FormatStyle.BackColor = &H80000018
    
    Select Case sDes
    Case "Telas"
        gexLista.Columns("Tipo").Visible = False
        gexLista.Columns("Tela").Width = 2490
        gexLista.Columns("Comb").Width = 540
        gexLista.Columns("Color").Width = 2070
        gexLista.Columns("Talla").Width = 525
        gexLista.Columns("Ano").Width = 435
        gexLista.Columns("Mes").Width = 435
        gexLista.Columns("Kgs").Width = 570
        gexLista.Columns("Imp_Valorizado_Dolares").Width = 1845
        gexLista.Columns("Imp_Valorizado_Soles").Width = 1695
        
        'gexLista.Columns("Tela").Caption = 2490
        gexLista.Columns("Comb").Caption = "Combo"
        'gexLista.Columns("Color").Caption = 2070
        'gexLista.Columns("Talla").Caption = 525
        gexLista.Columns("Ano").Caption = "Año"
        gexLista.Columns("Mes").Caption = "Mes"
        gexLista.Columns("Kgs").Caption = "Kgs."
        gexLista.Columns("Imp_Valorizado_Dolares").Caption = "Imp.Valorizado Dolares"
        gexLista.Columns("Imp_Valorizado_Soles").Caption = "Imp.Valorizado Soles"
    Case "Avios"
        gexLista.Columns("Tipo").Width = 240
        gexLista.Columns("Avio").Width = 2910
        gexLista.Columns("Comb").Width = 540
        gexLista.Columns("Color").Width = 1455
        gexLista.Columns("Talla").Width = 645
        gexLista.Columns("Est_Cli").Width = 1395
        gexLista.Columns("Ano").Width = 435
        gexLista.Columns("Mes").Width = 435
        gexLista.Columns("Cantidad").Width = 765
        gexLista.Columns("UN").Width = 375
        gexLista.Columns("Imp_Valorizado_Dolares").Width = 1845
        gexLista.Columns("Imp_Valorizado_Soles").Width = 1695
        
        gexLista.Columns("Tipo").Visible = False
        gexLista.Columns("Avio").Caption = "Avio"
        gexLista.Columns("Comb").Caption = "Combo"
        gexLista.Columns("Color").Caption = "Color"
        gexLista.Columns("Talla").Caption = "Talla"
        gexLista.Columns("Est_Cli").Caption = "Est.Cliente"
        gexLista.Columns("Ano").Caption = "Año"
        gexLista.Columns("Mes").Caption = "Mes"
        gexLista.Columns("Cantidad").Caption = "Cantidad"
        gexLista.Columns("UN").Caption = "UM"
        gexLista.Columns("Imp_Valorizado_Dolares").Caption = "Imp.Valorizado Dolares"
        gexLista.Columns("Imp_Valorizado_Soles").Caption = "Imp.Valorizado Soles"
    'Case "Mano Obra Directa"
    Case "Manufactura"
        gexLista.Columns("TIPO").Visible = False
        gexLista.Columns("Sector").Width = 600
        gexLista.Columns("Nombre").Width = 1080
        gexLista.Columns("Ano_Mes").Width = 825
        gexLista.Columns("SOLES").Width = 1890
        gexLista.Columns("DOLARES").Width = 1995
        gexLista.Columns("Dolares").Format = "#,##0.00"
        gexLista.Columns("Soles").Format = "#,##0.00"
'        gexLista.Columns("Importe_Dolares_Directo").Width = 1890
'        gexLista.Columns("Importe_Dolares_Indirecto").Width = 1995
'        gexLista.Columns("Total_Dolares").Width = 1125
'        gexLista.Columns("Importe_Soles_Directo").Width = 1740
'        gexLista.Columns("Importe_Soles_Indirecto").Width = 1845
'        gexLista.Columns("Total_Soles").Width = 975
        
        'gexLista.Columns("Sector").Caption = "S"
        'gexLista.Columns("Nombre").Caption = 1080
        gexLista.Columns("Ano_Mes").Caption = "Año Mes."
        gexLista.Columns("SOLES").Caption = "Total (S/.)"
        gexLista.Columns("DOLARES").Caption = "Total (US$)"
'        gexLista.Columns("Importe_Dolares_Directo").Caption = "Imp.Directo (US$)"
'        gexLista.Columns("Importe_Dolares_Indirecto").Caption = "Imp.Indirecto (US$)"
'        gexLista.Columns("Total_Dolares").Caption = "Total (US$)"
'        gexLista.Columns("Importe_Soles_Directo").Caption = "Imp.Directo (S/.)"
'        gexLista.Columns("Importe_Soles_Indirecto").Caption = "Imp.Indirecto (S/.)"
'        gexLista.Columns("Total_Soles").Caption = "Total (S/.)"
    Case "Servicios"
        gexLista.Columns("TIPO").Visible = False
        gexLista.Columns("Proceso").Width = 840
        gexLista.Columns("Nombre").Width = 3045
        gexLista.Columns("Ano").Width = 435
        gexLista.Columns("Mes").Width = 435
        gexLista.Columns("Imp_Valorizado_Dolares").Width = 1620
        gexLista.Columns("Imp_Valorizado_Soles").Width = 1530
        gexLista.Columns("Nom_almacen").Width = 3075
        
        'gexLista.Columns("Proceso").Caption = 840
        'gexLista.Columns("Nombre").Caption = 3045
        gexLista.Columns("Ano").Caption = "Año"
        gexLista.Columns("Mes").Caption = "Mes"
        gexLista.Columns("Imp_Valorizado_Dolares").Caption = "Imp.Valorizado (US$)"
        gexLista.Columns("Imp_Valorizado_Soles").Caption = "Imp.Valorizado (S/.)"
        gexLista.Columns("Nom_almacen").Caption = "Almacen"
    Case "Gastos Generales"
        gexLista.Columns("Tipo").Visible = False
        gexLista.Columns("Cuenta").Width = 930
        gexLista.Columns("Descripcion").Width = 5010
        gexLista.Columns("Ano").Width = 435
        gexLista.Columns("Mes").Width = 435
        gexLista.Columns("Imp_Dolares").Width = 1020
        gexLista.Columns("Imp_Soles").Width = 1200
        
        'gexLista.Columns("Cuenta").Caption = 930
        'gexLista.Columns("Descripcion").Caption = 5010
        gexLista.Columns("Ano").Caption = "Año"
        gexLista.Columns("Mes").Caption = "Mes"
        gexLista.Columns("Imp_Dolares").Caption = "Importe (US$)"
        gexLista.Columns("Imp_Soles").Caption = "Importe (S/.)"
    End Select
    
    
    
    Screen.MousePointer = 0
Exit Sub
ErrDet:
    sErr = err.Description
    Screen.MousePointer = 0
    MsgBox sErr, vbCritical + vbOKOnly, sTit
End Sub
