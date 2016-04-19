VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmControlPrendasSegundas 
   Caption         =   "Control Prendas Segunda/Mutiladas vs Envio Proveedores Manufactura"
   ClientHeight    =   4215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12930
   LinkTopic       =   "Form1"
   ScaleHeight     =   4215
   ScaleWidth      =   12930
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   4095
      Left            =   11520
      TabIndex        =   5
      Top             =   0
      Width           =   1335
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   1710
         Left            =   50
         TabIndex        =   6
         Top             =   120
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   3016
         Custom          =   $"frmControlPrendasSegundas.frx":0000
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   5040
      TabIndex        =   1
      Top             =   1560
      Visible         =   0   'False
      Width           =   3135
      Begin VB.TextBox TxtNumPrenSeg 
         Height          =   315
         Left            =   1680
         TabIndex        =   2
         Top             =   360
         Width           =   975
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   420
         Left            =   480
         TabIndex        =   3
         Top             =   840
         Width           =   2220
         _ExtentX        =   3916
         _ExtentY        =   741
         Custom          =   $"frmControlPrendasSegundas.frx":00F6
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1080
         ControlHeigth   =   400
         ControlSeparator=   10
      End
      Begin VB.Label Label6 
         Caption         =   "Número de Prendas"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   420
         Width           =   1575
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4095
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   7223
      Version         =   "2.0"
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
      Column(1)       =   "frmControlPrendasSegundas.frx":018C
      Column(2)       =   "frmControlPrendasSegundas.frx":0254
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmControlPrendasSegundas.frx":02F8
      FormatStyle(2)  =   "frmControlPrendasSegundas.frx":0430
      FormatStyle(3)  =   "frmControlPrendasSegundas.frx":04E0
      FormatStyle(4)  =   "frmControlPrendasSegundas.frx":0594
      FormatStyle(5)  =   "frmControlPrendasSegundas.frx":066C
      FormatStyle(6)  =   "frmControlPrendasSegundas.frx":0724
      ImageCount      =   0
      PrinterProperties=   "frmControlPrendasSegundas.frx":0804
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   10200
      Top             =   3480
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmControlPrendasSegundas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Sub Cargar_Grid()
On Error GoTo Fall
Dim strSQL As String
Dim i As Integer

    i = GridEX1.Row
    strSQL = "cf_muestra_prendas_proveedores_exceso_tolerancia_segundas "
    Set Me.GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    GridEX1.Row = i
    
    Me.GridEX1.Columns("Proveedor").Width = 2200
    Me.GridEX1.Columns("op").Width = 800
    Me.GridEX1.Columns("arte").Width = 800
    Me.GridEX1.Columns("enviadas").Width = 800
    Me.GridEX1.Columns("revisadas").Width = 1000
    Me.GridEX1.Columns("fecha_ultima_entrega").Width = 1000
    Me.GridEX1.Columns("cod_fabrica").Visible = False
    Me.GridEX1.Columns("cod_present").Visible = False
    Me.GridEX1.Columns("cod_talla").Visible = False
    
    Exit Sub
Fall:
    MsgBox err.Description
End Sub

Private Sub Form_Load()
Cargar_Grid
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "DETALLE"
    
    If GridEX1.RowCount = 0 Then Exit Sub
    Load frmVerPrendaTolerancia
    frmVerPrendaTolerancia.sCodProveedor = Trim$(GridEX1.Value(GridEX1.Columns("cod_proveedor").Index))
    frmVerPrendaTolerancia.sCod_OrdPro = Trim$(GridEX1.Value(GridEX1.Columns("op").Index))
    frmVerPrendaTolerancia.sCod_FamItem = Trim$(GridEX1.Value(GridEX1.Columns("arte").Index))
    frmVerPrendaTolerancia.Cargar_Grid
    frmVerPrendaTolerancia.Show vbModal
    Set frmVerPrendaTolerancia = Nothing
    
    Case "PRENDASEGUNDAS"
        If GridEX1.RowCount > 0 Then
            Frame2.Enabled = False
            GridEX1.Enabled = False
            Frame1.Visible = True
            TxtNumPrenSeg.SetFocus
        Else
            MsgBox "Debe seleccionar un registro"
        End If
        
    Case "SALIR"
        Unload Me
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            If Trim(TxtNumPrenSeg.Text) = "" Then
                MsgBox "Ingrese número de prendas"
                TxtNumPrenSeg.SetFocus
                Exit Sub
            End If
            ACTUALIZAR_PRENDAS
            TxtNumPrenSeg.Text = ""
            Frame1.Visible = False
            Frame2.Enabled = True
            GridEX1.Enabled = True
        Case "CANCELAR"
            Frame1.Visible = False
            TxtNumPrenSeg.Text = ""
            Frame2.Enabled = True
            GridEX1.Enabled = True
            
    End Select
End Sub

Sub ACTUALIZAR_PRENDAS()
    On Error GoTo errx
        Dim Vcod_fabrica As String
        Dim Vcod_ordpro As String
        Dim Vcod_present As String
        Dim Vcod_talla As String
        Dim Vcod_proveedor As String
        Dim Vcod_famitem As String
        Dim Vprendas_segunda As String
        
        Vcod_fabrica = Trim(GridEX1.Value(GridEX1.Columns("cod_fabrica").Index))
        Vcod_ordpro = Trim(GridEX1.Value(GridEX1.Columns("op").Index))
        Vcod_present = Trim(GridEX1.Value(GridEX1.Columns("cod_present").Index))
        Vcod_talla = Trim(GridEX1.Value(GridEX1.Columns("cod_talla").Index))
        Vcod_proveedor = Trim(GridEX1.Value(GridEX1.Columns("cod_proveedor").Index))
        Vcod_famitem = Trim(GridEX1.Value(GridEX1.Columns("arte").Index))
        Vprendas_segunda = Trim(TxtNumPrenSeg.Text)
    
'        MsgBox Vcod_fabrica & "-" & Vcod_ordpro & "-" & Vcod_present & "-" & Vcod_talla & "-" & Vcod_proveedor & "-" & Vcod_famitem & "-" & vprendas_segundas
'        Exit Sub
    
        ExecuteCommandSQL cCONNECT, "CF_MAN_Acumulado_Proveedores_Prendas_Segundas_Revisadas '" & _
                                    Vcod_fabrica & "','" & _
                                    Vcod_ordpro & "','" & _
                                    Vcod_present & "','" & _
                                    Vcod_talla & "','" & _
                                    Vcod_proveedor & "','" & _
                                    Vcod_famitem & "','" & _
                                    Vprendas_segunda & "'"
    Cargar_Grid
    Aviso "Actualizado correctamente", 2
    
    Exit Sub
errx:
    ErrorHandler err, "Actualizar"
End Sub

Private Sub TxtNumPrenSeg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       FunctButt2.SetFocus
    Else
       Call SoloNumeros(TxtNumPrenSeg, KeyAscii)
    End If
End Sub
