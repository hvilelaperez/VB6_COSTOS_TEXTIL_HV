VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmCentrosCostos 
   Caption         =   "Centros de Costos"
   ClientHeight    =   5970
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10365
   LinkTopic       =   "Form1"
   ScaleHeight     =   5970
   ScaleWidth      =   10365
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3960
      TabIndex        =   2
      Top             =   5280
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmCentrosCostos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   4935
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   10095
      Begin GridEX20.GridEX GridEX1 
         Height          =   4545
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   9840
         _ExtentX        =   17357
         _ExtentY        =   8017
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
         ImagePicture1   =   "frmCentrosCostos.frx":0093
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmCentrosCostos.frx":03E5
         Column(2)       =   "frmCentrosCostos.frx":04AD
         FormatStylesCount=   8
         FormatStyle(1)  =   "frmCentrosCostos.frx":0551
         FormatStyle(2)  =   "frmCentrosCostos.frx":0689
         FormatStyle(3)  =   "frmCentrosCostos.frx":0739
         FormatStyle(4)  =   "frmCentrosCostos.frx":07ED
         FormatStyle(5)  =   "frmCentrosCostos.frx":08C5
         FormatStyle(6)  =   "frmCentrosCostos.frx":097D
         FormatStyle(7)  =   "frmCentrosCostos.frx":0A5D
         FormatStyle(8)  =   "frmCentrosCostos.frx":0F15
         ImageCount      =   1
         ImagePicture(1) =   "frmCentrosCostos.frx":1361
         PrinterProperties=   "frmCentrosCostos.frx":16B3
      End
   End
End
Attribute VB_Name = "frmCentrosCostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSql As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim ind As Integer

    Select Case ActionName
    
        Case "MODIFICAR"
        
            ind = GridEX1.Row
        
    
            Load frmModificar_Plantilla_Distribucion_Centros_CM
            
            Set frmModificar_Plantilla_Distribucion_Centros_CM.oParent = Me
            
            If Trim(GridEX1.Value(GridEX1.Columns("Indirecto_Distribuible").Index)) = "S" Then
            
                frmModificar_Plantilla_Distribucion_Centros_CM.chkIndirectoDistribuible.Value = 1
            
            ElseIf Trim(GridEX1.Value(GridEX1.Columns("Indirecto_Distribuible").Index)) = "N" Then
            
                frmModificar_Plantilla_Distribucion_Centros_CM.chkIndirectoDistribuible.Value = 0
                
            End If
            
            

            '''''''''''''''''''''''''''''''''''''''''''''''''
            frmModificar_Plantilla_Distribucion_Centros_CM.sCod_fabrica = Trim(GridEX1.Value(GridEX1.Columns("Cod_fabrica").Index))
            frmModificar_Plantilla_Distribucion_Centros_CM.sCod_Cencost = Trim(GridEX1.Value(GridEX1.Columns("Cod_Cencost").Index))
            frmModificar_Plantilla_Distribucion_Centros_CM.sSufijo_Contable = Trim(GridEX1.Value(GridEX1.Columns("Sufijo_Contable").Index))
            '''''''''''''''''''''''''''''''''''''''''''''''''
            frmModificar_Plantilla_Distribucion_Centros_CM.txtCorte_PD = GridEX1.Value(GridEX1.Columns("Porcentaje_Dist_Costos_Corte").Index)
            frmModificar_Plantilla_Distribucion_Centros_CM.txtCostura_PD = GridEX1.Value(GridEX1.Columns("Porcentaje_Dist_Costos_Costura").Index)
            frmModificar_Plantilla_Distribucion_Centros_CM.txtAcabado_PD = GridEX1.Value(GridEX1.Columns("Porcentaje_Dist_Costos_Acabado").Index)
            frmModificar_Plantilla_Distribucion_Centros_CM.txtAseguramiento_PD = GridEX1.Value(GridEX1.Columns("Porcentaje_Dist_Costos_Aseguramiento").Index)
            
            frmModificar_Plantilla_Distribucion_Centros_CM.txtTotal1.Text = Val(GridEX1.Value(GridEX1.Columns("Porcentaje_Dist_Costos_Corte").Index)) + Val(GridEX1.Value(GridEX1.Columns("Porcentaje_Dist_Costos_Costura").Index)) + Val(GridEX1.Value(GridEX1.Columns("Porcentaje_Dist_Costos_Acabado").Index)) + Val(GridEX1.Value(GridEX1.Columns("Porcentaje_Dist_Costos_Aseguramiento").Index))
            
            frmModificar_Plantilla_Distribucion_Centros_CM.txtTotal1.Enabled = False
            
            frmModificar_Plantilla_Distribucion_Centros_CM.txtCorte_PDA = GridEX1.Value(GridEX1.Columns("PORC_ASEGURAMIENTO_CORTE").Index)
            frmModificar_Plantilla_Distribucion_Centros_CM.txtCostura_PDA = GridEX1.Value(GridEX1.Columns("PORC_ASEGURAMIENTO_Costura").Index)
            frmModificar_Plantilla_Distribucion_Centros_CM.txtAcabado_PDA = GridEX1.Value(GridEX1.Columns("PORC_ASEGURAMIENTO_ACABADO").Index)
            
            frmModificar_Plantilla_Distribucion_Centros_CM.txtTotal2.Text = Val(GridEX1.Value(GridEX1.Columns("PORC_ASEGURAMIENTO_CORTE").Index)) + Val(GridEX1.Value(GridEX1.Columns("PORC_ASEGURAMIENTO_Costura").Index)) + Val(GridEX1.Value(GridEX1.Columns("PORC_ASEGURAMIENTO_ACABADO").Index))
            
            frmModificar_Plantilla_Distribucion_Centros_CM.txtTotal2.Enabled = False
            
            frmModificar_Plantilla_Distribucion_Centros_CM.Show vbModal
            
            
            GridEX1.Row = ind
        Case "SALIR"
        
            Unload Me
    
    End Select
End Sub

Public Sub Buscar()
On Error GoTo hand

  VB.Screen.MousePointer = vbHourglass
  
  strSql = "costos_muestra_plantilla_distribucion_centros_costos_manufactura "
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
  
  GridEX1.Columns("Cod_Fabrica").Caption = "Cod. Fabrica"
  '''GridEX1.Columns("Cod_Fabrica").Width = 980
  GridEX1.Columns("Cod_Fabrica").Width = 0
  
  GridEX1.Columns("Cod_CenCost").Caption = "Centro Costo"
  'GridEX1.Columns("Cod_CenCost").Width = 1100
  GridEX1.Columns("Cod_CenCost").Width = 1100
  
  GridEX1.Columns("Descripcion").Caption = "Descripcion"
  GridEX1.Columns("Descripcion").Width = 2000
  
  ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
  GridEX1.Columns("Indirecto_Distribuible").Caption = "Ind. Distrib."
  GridEX1.Columns("Indirecto_Distribuible").Width = 1000
  
  GridEX1.Columns("Porcentaje_Dist_Costos_Corte").Caption = "Dist.Corte $(%)"
  GridEX1.Columns("Porcentaje_Dist_Costos_Corte").Width = 1400
  
  GridEX1.Columns("Porcentaje_Dist_Costos_Costura").Caption = "Dist.Costura $(%)"
  GridEX1.Columns("Porcentaje_Dist_Costos_Costura").Width = 1400
  
  GridEX1.Columns("Porcentaje_Dist_Costos_Acabado").Caption = "Dist.Acabado $(%)"
  GridEX1.Columns("Porcentaje_Dist_Costos_Acabado").Width = 1400
  
  GridEX1.Columns("Porcentaje_Dist_Costos_Aseguramiento").Caption = "Dist.Aseg. $(%)"
  GridEX1.Columns("Porcentaje_Dist_Costos_Aseguramiento").Width = 1400
  
  GridEX1.Columns("Total_Porc_Distr_Manufactura").Caption = "Total Dist. $(%)"
  GridEX1.Columns("Total_Porc_Distr_Manufactura").Width = 1400
  
  GridEX1.Columns("PORC_ASEGURAMIENTO_CORTE").Caption = "Aseg.Corte $(%)"
  GridEX1.Columns("PORC_ASEGURAMIENTO_CORTE").Width = 1400
  
  GridEX1.Columns("PORC_ASEGURAMIENTO_Costura").Caption = "Aseg.Costura  $(%)"
  GridEX1.Columns("PORC_ASEGURAMIENTO_Costura").Width = 1400
  
  GridEX1.Columns("PORC_ASEGURAMIENTO_ACABADO").Caption = "Aseg.Acabado $(%)"
  GridEX1.Columns("PORC_ASEGURAMIENTO_ACABADO").Width = 1400
  
  GridEX1.Columns("Total_Porc_Distribucion_Aseguramiento").Caption = "Total Aseg. $(%)"
  GridEX1.Columns("Total_Porc_Distribucion_Aseguramiento").Width = 1400
  
  GridEX1.Columns("Prefijo_Contable").Caption = "Prefijo Cont."
  GridEX1.Columns("Prefijo_Contable").Width = 1100
  
  GridEX1.Columns("Sufijo_Contable").Caption = "Sufijo Cont."
  GridEX1.Columns("Sufijo_Contable").Width = 1100
  
  ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
  GridEX1.FrozenColumns = 3
    
  VB.Screen.MousePointer = 0
Exit Sub

Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub
