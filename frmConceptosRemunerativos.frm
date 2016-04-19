VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmConceptosRemunerativos 
   Caption         =   "Conceptos Remunerativos"
   ClientHeight    =   5955
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10350
   LinkTopic       =   "Form1"
   ScaleHeight     =   5955
   ScaleWidth      =   10350
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   4935
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   10095
      Begin GridEX20.GridEX GridEX1 
         Height          =   4545
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   9840
         _ExtentX        =   17357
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
         ImagePicture1   =   "frmConceptosRemunerativos.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmConceptosRemunerativos.frx":0352
         Column(2)       =   "frmConceptosRemunerativos.frx":041A
         FormatStylesCount=   8
         FormatStyle(1)  =   "frmConceptosRemunerativos.frx":04BE
         FormatStyle(2)  =   "frmConceptosRemunerativos.frx":05F6
         FormatStyle(3)  =   "frmConceptosRemunerativos.frx":06A6
         FormatStyle(4)  =   "frmConceptosRemunerativos.frx":075A
         FormatStyle(5)  =   "frmConceptosRemunerativos.frx":0832
         FormatStyle(6)  =   "frmConceptosRemunerativos.frx":08EA
         FormatStyle(7)  =   "frmConceptosRemunerativos.frx":09CA
         FormatStyle(8)  =   "frmConceptosRemunerativos.frx":0E82
         ImageCount      =   1
         ImagePicture(1) =   "frmConceptosRemunerativos.frx":12CE
         PrinterProperties=   "frmConceptosRemunerativos.frx":1620
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3960
      TabIndex        =   0
      Top             =   5280
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmConceptosRemunerativos.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmConceptosRemunerativos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSql As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    
        Case "MODIFICAR"
        
            Load frmModificar_Plantilla_Conceptos_Manufactura
            Set frmModificar_Plantilla_Conceptos_Manufactura.oParent = Me
            
            frmModificar_Plantilla_Conceptos_Manufactura.sTIP_PLANILLA = Trim(GridEX1.Value(GridEX1.Columns("TIP_PLANILLA").Index))
            frmModificar_Plantilla_Conceptos_Manufactura.sTIP_CONCEPTO = Trim(GridEX1.Value(GridEX1.Columns("TIP_CONCEPTO").Index))
            frmModificar_Plantilla_Conceptos_Manufactura.sCOD_CONCEPTO = Trim(GridEX1.Value(GridEX1.Columns("COD_CONCEPTO").Index))
            
            If Trim(GridEX1.Value(GridEX1.Columns("Considerado_para_Costeo_Mo_Manufactura").Index)) = "S" Then
            
                frmModificar_Plantilla_Conceptos_Manufactura.Check1.Value = 1
            
            ElseIf Trim(GridEX1.Value(GridEX1.Columns("Considerado_para_Costeo_Mo_Manufactura").Index)) = "N" Then
            
                frmModificar_Plantilla_Conceptos_Manufactura.Check1.Value = 0
            
            End If
            
            If Trim(GridEX1.Value(GridEX1.Columns("Flg_Bonif_Gratificaciones_AFP").Index)) = "S" Then
            
                frmModificar_Plantilla_Conceptos_Manufactura.Check2.Value = 1
            
            ElseIf Trim(GridEX1.Value(GridEX1.Columns("Flg_Bonif_Gratificaciones_AFP").Index)) = "N" Then
            
                frmModificar_Plantilla_Conceptos_Manufactura.Check2.Value = 0
            
            End If
            
            frmModificar_Plantilla_Conceptos_Manufactura.Show vbModal
            
        Case "SALIR"
        
            Unload Me
    
    End Select
End Sub

Public Sub Buscar()
On Error GoTo hand

  VB.Screen.MousePointer = vbHourglass
  
  strSql = "costos_muestra_plantilla_conceptos_manufactura "
  Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
  
  GridEX1.Columns("Tip_Planilla").Caption = "Tip. Planilla"
  GridEX1.Columns("Tip_Planilla").Width = 950
  
  GridEX1.Columns("Tip_Concepto").Caption = "Tip. Concepto"
  GridEX1.Columns("Tip_Concepto").Width = 1000
  
  GridEX1.Columns("Cod_Concepto").Caption = "Concepto"
  GridEX1.Columns("Cod_Concepto").Width = 900
  
  GridEX1.Columns("Descripcion").Caption = "Descripcion"
  GridEX1.Columns("Descripcion").Width = 2500
  
  GridEX1.FrozenColumns = 4
  
  VB.Screen.MousePointer = 0
Exit Sub

Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, "BUSCAR"
End Sub
