VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmKardexValOtHil 
   Caption         =   "Kardex Valorizado OT-Hilanderia"
   ClientHeight    =   7440
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15570
   LinkTopic       =   "Form1"
   ScaleHeight     =   7440
   ScaleWidth      =   15570
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   15375
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   315
         Left            =   7440
         TabIndex        =   0
         Top             =   360
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   59441155
         CurrentDate     =   37543
      End
      Begin VB.OptionButton optAnoMes 
         Caption         =   "Por Año - Mes"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   5640
         TabIndex        =   16
         Top             =   400
         Value           =   -1  'True
         Width           =   1725
      End
      Begin VB.TextBox Txt_Ot 
         Height          =   315
         Left            =   7440
         MaxLength       =   5
         TabIndex        =   1
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox TxtDes_Hilado 
         Height          =   315
         Left            =   9120
         TabIndex        =   3
         Top             =   1080
         Visible         =   0   'False
         Width           =   4455
      End
      Begin VB.TextBox TxtCod_Hilado 
         Height          =   315
         Left            =   7440
         TabIndex        =   2
         Top             =   1080
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.OptionButton optHilado 
         Caption         =   "Por Hilado"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   5640
         TabIndex        =   15
         Top             =   1120
         Width           =   1725
      End
      Begin VB.OptionButton optOT 
         Caption         =   "Por OT"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   5640
         TabIndex        =   13
         Top             =   760
         Width           =   1725
      End
      Begin VB.Frame Frame2 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   480
         TabIndex        =   8
         Top             =   840
         Width           =   4815
         Begin MSComCtl2.DTPicker DTInicio 
            Height          =   330
            Left            =   720
            TabIndex        =   9
            Top             =   300
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   582
            _Version        =   393216
            Format          =   59441155
            CurrentDate     =   37987
         End
         Begin MSComCtl2.DTPicker DTFin 
            Height          =   330
            Left            =   3000
            TabIndex        =   10
            Top             =   300
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   582
            _Version        =   393216
            Format          =   59441155
            CurrentDate     =   37987
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Fin:"
            Height          =   195
            Index           =   0
            Left            =   2520
            TabIndex        =   12
            Top             =   380
            Width           =   255
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Inicio"
            Height          =   195
            Left            =   120
            TabIndex        =   11
            Top             =   380
            Width           =   375
         End
      End
      Begin VB.ComboBox cboAlmacen 
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   360
         Width           =   4095
      End
      Begin FunctionsButtons.FunctButt fnbBuscar 
         Height          =   495
         Left            =   14040
         TabIndex        =   4
         Top             =   360
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen:"
         Height          =   195
         Index           =   2
         Left            =   360
         TabIndex        =   7
         Top             =   405
         Width           =   660
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5220
      Left            =   120
      TabIndex        =   14
      Top             =   2160
      Width           =   15420
      _ExtentX        =   27199
      _ExtentY        =   9208
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ContScroll      =   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmKardexValOtHil.frx":0000
      FormatStyle(2)  =   "frmKardexValOtHil.frx":0138
      FormatStyle(3)  =   "frmKardexValOtHil.frx":01E8
      FormatStyle(4)  =   "frmKardexValOtHil.frx":029C
      FormatStyle(5)  =   "frmKardexValOtHil.frx":0374
      FormatStyle(6)  =   "frmKardexValOtHil.frx":042C
      FormatStyle(7)  =   "frmKardexValOtHil.frx":050C
      ImageCount      =   0
      PrinterProperties=   "frmKardexValOtHil.frx":052C
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   -240
      Top             =   7680
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmKardexValOtHil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
Public Codigo As String
Public Descripcion As String
Public sOpcion  As String



Private Sub FillAlmacen()
Dim rstAux As ADODB.Recordset
    
    strSQL = "exec HIL_MUESTRA_ALMACENES '" & vusu & "'"
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    cboAlmacen.Clear
    With rstAux
        If .RecordCount > 0 Then .MoveFirst
        Do Until .EOF
            cboAlmacen.AddItem !Cod_Almacen & " " & !Nom_Almacen
            .MoveNext
        Loop
        .Close
    End With
    If cboAlmacen.ListCount > 0 Then cboAlmacen.ListIndex = 0
    Set rstAux = Nothing
End Sub

Private Sub fnbBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
CARGA_GRID
End Sub

Private Sub Form_Load()

Dim sSeguridad As String
sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
fnbBuscar.FunctionsUser = sSeguridad


FillAlmacen
DTInicio = DateAdd("m", -1, Date)
DTFin = Date
CARGA_GRID
End Sub

Private Sub Option1_Click()
TxtCod_Hilado.SetFocus
End Sub



Private Sub optAnoMes_Click()
DTPicker1.Visible = True
DTPicker1.SetFocus
DTPicker1.Value = Date
TxtCod_Hilado.Visible = False
TxtDes_Hilado.Visible = False
Txt_Ot.Visible = False
End Sub

Private Sub optHilado_Click()
TxtCod_Hilado.Visible = True
TxtDes_Hilado.Visible = True
TxtCod_Hilado.SetFocus
TxtCod_Hilado.Text = ""
TxtDes_Hilado.Text = ""
Txt_Ot.Visible = False
DTPicker1.Visible = False
End Sub

Private Sub optOT_Click()
Txt_Ot.Visible = True
Txt_Ot.SetFocus
Txt_Ot.Text = ""
TxtCod_Hilado.Visible = False
TxtDes_Hilado.Visible = False
DTPicker1.Visible = False
End Sub

Private Sub Txt_Ot_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        Txt_Ot.Text = Right("00000" & Trim(Txt_Ot.Text), 5)
       fnbBuscar.SetFocus
 End If

End Sub



Private Sub BUSCAHILADO(Opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset
    strSQL = "SELECT COD_HILADO as Codigo, DESCRIPCION From HI_HILADOS  WHERE "
    
    Select Case Opcion
    Case 1: strSQL = strSQL & "COD_HILADO like '%" & Trim(TxtCod_Hilado) & "%' ORDER BY COD_HILADO "
    Case 2: strSQL = strSQL & "Descripcion like '%" & Trim(Me.TxtDes_Hilado) & "%' ORDER BY DESCRIPCION "
    End Select
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        .DGridLista.Columns("Codigo").Width = 1200
        .DGridLista.Columns("Descripcion").Width = 5000
        
        Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount = 1 Then
            Codigo = rstAux!Codigo
            Descripcion = rstAux!Descripcion
        ElseIf rstAux.RecordCount > 1 Then
            .Show vbModal
        End If
        
        If Codigo <> "" Then
            TxtCod_Hilado = Trim(rstAux!Codigo)
            TxtDes_Hilado = Trim(rstAux!Descripcion)
            fnbBuscar.SetFocus
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Proceso Hilado"
End Sub



Private Sub TxtCod_Hilado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
BUSCAHILADO (1)
End If
End Sub



Private Sub TxtDes_Hilado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
BUSCAHILADO (2)
End If
End Sub


Sub CARGA_GRID()
On Error GoTo errCarga

If optOT.Value = True Then
sOpcion = "1"
ElseIf optHilado.Value = True Then
sOpcion = "2"
Else
sOpcion = "3"
End If

strSQL = "exec COSTOS_MUESTRA_DETALLE_KARDEX_VALORIZADO_HILADO_APT '" & Left(cboAlmacen, 2) & "','" & sOpcion & "','" & Txt_Ot.Text & "','" & Trim(TxtCod_Hilado.Text) & "','" & DTInicio & "','" & DTFin & "','" & DTPicker1.Value & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
configuraGrig
GridEX1.FrozenColumns = 2

Exit Sub
errCarga:
    ErrorHandler err, "Carga_Grid"
End Sub


Sub configuraGrig()
GridEX1.Columns("cod_hilado").Width = 1000
GridEX1.Columns("descripcion").Width = 4500
GridEX1.Columns("fec_movstk").Width = 1000
GridEX1.Columns("tipo_movimiento").Width = 3500
GridEX1.Columns("kgs").Width = 1200
GridEX1.Columns("costo_unitario_produccion").Width = 1200
GridEX1.Columns("costo_unitario_servicio").Width = 1200
GridEX1.Columns("numero_guia").Width = 1200
GridEX1.Columns("cliente").Width = 2500
GridEX1.Columns("factura_venta").Width = 1200
GridEX1.Columns("ot").Width = 1200
GridEX1.Columns("sec_ot").Width = 1000

End Sub
