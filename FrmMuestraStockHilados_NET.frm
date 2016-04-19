VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form FrmMuestraStockHilados_NET 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Stocks Hilanderia"
   ClientHeight    =   9960
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   15630
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9960
   ScaleWidth      =   15630
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frmobservado 
      Height          =   1335
      Left            =   5828
      TabIndex        =   38
      Top             =   4920
      Visible         =   0   'False
      Width           =   3975
      Begin VB.CheckBox chkobservado 
         Caption         =   "Observado por Calidad"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   675
         TabIndex        =   41
         Top             =   240
         Width           =   2655
      End
      Begin VB.CommandButton Command6 
         Caption         =   "CANCELAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1950
         TabIndex        =   40
         Top             =   840
         Width           =   1305
      End
      Begin VB.CommandButton Command5 
         Caption         =   "&ACEPTAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   600
         TabIndex        =   39
         Top             =   840
         Width           =   1305
      End
   End
   Begin VB.Frame Frame4 
      BorderStyle     =   0  'None
      Height          =   1515
      Left            =   5948
      TabIndex        =   33
      Top             =   4920
      Visible         =   0   'False
      Width           =   3735
      Begin VB.CommandButton Command4 
         Caption         =   "&ACEPTAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   510
         TabIndex        =   37
         Top             =   900
         Width           =   1305
      End
      Begin VB.CommandButton Command3 
         Caption         =   "CANCELAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1860
         TabIndex        =   36
         Top             =   900
         Width           =   1305
      End
      Begin VB.OptionButton opt1 
         Caption         =   "Total Stock"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   270
         TabIndex        =   35
         Top             =   300
         Value           =   -1  'True
         Width           =   1575
      End
      Begin VB.OptionButton opt2 
         Caption         =   "Sólo Crudo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   1920
         TabIndex        =   34
         Top             =   300
         Width           =   1695
      End
      Begin VB.Shape Shape5 
         BorderWidth     =   2
         Height          =   1485
         Left            =   15
         Top             =   15
         Width           =   3705
      End
   End
   Begin VB.Frame Frame3 
      BorderStyle     =   0  'None
      Height          =   1515
      Left            =   6120
      TabIndex        =   28
      Top             =   5760
      Visible         =   0   'False
      Width           =   3735
      Begin VB.CommandButton Command2 
         Caption         =   "&ACEPTAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   510
         TabIndex        =   32
         Top             =   900
         Width           =   1305
      End
      Begin VB.CommandButton Command1 
         Caption         =   "CANCELAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1860
         TabIndex        =   31
         Top             =   900
         Width           =   1305
      End
      Begin VB.OptionButton opttotal 
         Caption         =   "Total Stock"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   270
         TabIndex        =   30
         Top             =   300
         Value           =   -1  'True
         Width           =   1575
      End
      Begin VB.OptionButton optcrudo 
         Caption         =   "Sólo Crudo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   1920
         TabIndex        =   29
         Top             =   300
         Width           =   1455
      End
      Begin VB.Shape Shape4 
         BorderWidth     =   2
         Height          =   1485
         Left            =   15
         Top             =   15
         Width           =   3705
      End
   End
   Begin VB.ComboBox dcAlmacen 
      Height          =   315
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   27
      Top             =   120
      Width           =   7815
   End
   Begin VB.Frame famOpciones 
      BorderStyle     =   0  'None
      Height          =   1515
      Left            =   5948
      TabIndex        =   22
      Top             =   4725
      Visible         =   0   'False
      Width           =   3735
      Begin VB.OptionButton optNoReservado 
         Caption         =   "No Reservado"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   1920
         TabIndex        =   26
         Top             =   300
         Width           =   1695
      End
      Begin VB.OptionButton optReservado 
         Caption         =   "Reservado"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   270
         TabIndex        =   25
         Top             =   300
         Value           =   -1  'True
         Width           =   1695
      End
      Begin VB.CommandButton cmdCancelar 
         Caption         =   "CANCELAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1860
         TabIndex        =   24
         Top             =   900
         Width           =   1305
      End
      Begin VB.CommandButton cmdAceptar 
         Caption         =   "&ACEPTAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   510
         TabIndex        =   23
         Top             =   900
         Width           =   1305
      End
      Begin VB.Shape Shape3 
         BorderWidth     =   2
         Height          =   1485
         Left            =   15
         Top             =   15
         Width           =   3705
      End
   End
   Begin VB.CommandButton cmdBuscar 
      Caption         =   "&Buscar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   14468
      TabIndex        =   0
      Top             =   90
      Width           =   1065
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2445
      Left            =   98
      TabIndex        =   4
      Top             =   450
      Width           =   15435
      Begin VB.Frame Frame2 
         BorderStyle     =   0  'None
         Height          =   2025
         Left            =   12360
         TabIndex        =   19
         Top             =   240
         Width           =   2955
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Reservado para Ventas"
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
            Left            =   600
            TabIndex        =   44
            Top             =   1605
            Width           =   2010
         End
         Begin VB.Shape Shape9 
            BackColor       =   &H00FFFF80&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H80000012&
            Height          =   315
            Left            =   120
            Top             =   1560
            Width           =   315
         End
         Begin VB.Shape Shape8 
            BackColor       =   &H008080FF&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H80000012&
            Height          =   315
            Left            =   120
            Top             =   1140
            Width           =   315
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Reservado para Muestras"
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
            Left            =   600
            TabIndex        =   43
            Top             =   1185
            Width           =   2190
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Observado por Calidad"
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
            Left            =   600
            TabIndex        =   42
            Top             =   840
            Width           =   1950
         End
         Begin VB.Shape Shape7 
            BackColor       =   &H000080FF&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H80000012&
            Height          =   315
            Left            =   120
            Top             =   780
            Width           =   315
         End
         Begin VB.Shape Shape2 
            BackColor       =   &H00B8FBFE&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H80000012&
            Height          =   315
            Left            =   120
            Top             =   60
            Width           =   315
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00BBFFBB&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H80000012&
            Height          =   315
            Left            =   120
            Top             =   420
            Width           =   315
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Disponible"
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
            Left            =   600
            TabIndex        =   21
            Top             =   120
            Width           =   900
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Reservado"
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
            Left            =   600
            TabIndex        =   20
            Top             =   480
            Width           =   930
         End
      End
      Begin VB.OptionButton ctrlOPCIONES 
         Caption         =   "Por Lote"
         Height          =   195
         Index           =   4
         Left            =   300
         TabIndex        =   17
         Top             =   1650
         Width           =   1305
      End
      Begin VB.OptionButton ctrlOPCIONES 
         Caption         =   "Por Calidad"
         Height          =   195
         Index           =   3
         Left            =   300
         TabIndex        =   16
         Top             =   1320
         Width           =   1305
      End
      Begin VB.OptionButton ctrlOPCIONES 
         Caption         =   "Por Hilado"
         Height          =   195
         Index           =   2
         Left            =   300
         TabIndex        =   15
         Top             =   990
         Width           =   1305
      End
      Begin VB.OptionButton ctrlOPCIONES 
         Caption         =   "Por OT"
         Height          =   195
         Index           =   1
         Left            =   300
         TabIndex        =   14
         Top             =   660
         Width           =   1305
      End
      Begin VB.OptionButton ctrlOPCIONES 
         Caption         =   "General"
         Height          =   195
         Index           =   0
         Left            =   300
         TabIndex        =   13
         Top             =   330
         Value           =   -1  'True
         Width           =   1305
      End
      Begin VB.TextBox txtCALIDAD_DES 
         Height          =   285
         Left            =   3540
         TabIndex        =   12
         Top             =   1245
         Width           =   6795
      End
      Begin VB.TextBox txtHILADO_DES 
         Height          =   285
         Left            =   3540
         TabIndex        =   11
         Top             =   945
         Width           =   6795
      End
      Begin VB.TextBox txtOPCION_COD 
         Height          =   285
         Index           =   0
         Left            =   2280
         TabIndex        =   10
         Top             =   615
         Width           =   1245
      End
      Begin VB.TextBox txtOPCION_COD 
         Height          =   285
         Index           =   3
         Left            =   2280
         TabIndex        =   9
         Top             =   1605
         Width           =   1245
      End
      Begin VB.TextBox txtOPCION_COD 
         Height          =   285
         Index           =   2
         Left            =   2280
         TabIndex        =   8
         Top             =   1275
         Width           =   1245
      End
      Begin VB.TextBox txtOPCION_COD 
         Height          =   285
         Index           =   1
         Left            =   2280
         TabIndex        =   7
         Top             =   930
         Width           =   1245
      End
   End
   Begin VB.Frame frLeyenda 
      Height          =   945
      Left            =   11880
      TabIndex        =   1
      Top             =   10560
      Width           =   1755
      Begin VB.Shape shpDisponible 
         BackColor       =   &H00B8FBFE&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H80000012&
         Height          =   315
         Left            =   120
         Top             =   180
         Width           =   315
      End
      Begin VB.Shape shpReservado 
         BackColor       =   &H00BBFFBB&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H80000012&
         Height          =   315
         Left            =   120
         Top             =   540
         Width           =   315
      End
      Begin VB.Label Label4 
         Caption         =   "Disponible"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   3
         Top             =   240
         Width           =   1005
      End
      Begin VB.Label Label5 
         Caption         =   "Reservado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   600
         TabIndex        =   2
         Top             =   600
         Width           =   1065
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   630
      Left            =   255
      TabIndex        =   6
      Top             =   9210
      Width           =   15135
      _ExtentX        =   26696
      _ExtentY        =   1111
      Custom          =   $"FrmMuestraStockHilados_NET.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1500
      ControlHeigth   =   600
      ControlSeparator=   10
   End
   Begin GridEX20.GridEX grxDatos 
      Height          =   6150
      Left            =   105
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   3030
      Width           =   15435
      _ExtentX        =   27226
      _ExtentY        =   10848
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmMuestraStockHilados_NET.frx":0383
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmMuestraStockHilados_NET.frx":06D5
      Column(2)       =   "FrmMuestraStockHilados_NET.frx":079D
      FormatStylesCount=   13
      FormatStyle(1)  =   "FrmMuestraStockHilados_NET.frx":0841
      FormatStyle(2)  =   "FrmMuestraStockHilados_NET.frx":0979
      FormatStyle(3)  =   "FrmMuestraStockHilados_NET.frx":0A29
      FormatStyle(4)  =   "FrmMuestraStockHilados_NET.frx":0ADD
      FormatStyle(5)  =   "FrmMuestraStockHilados_NET.frx":0BB5
      FormatStyle(6)  =   "FrmMuestraStockHilados_NET.frx":0C6D
      FormatStyle(7)  =   "FrmMuestraStockHilados_NET.frx":0D4D
      FormatStyle(8)  =   "FrmMuestraStockHilados_NET.frx":1205
      FormatStyle(9)  =   "FrmMuestraStockHilados_NET.frx":1651
      FormatStyle(10) =   "FrmMuestraStockHilados_NET.frx":16E5
      FormatStyle(11) =   "FrmMuestraStockHilados_NET.frx":1779
      FormatStyle(12) =   "FrmMuestraStockHilados_NET.frx":180D
      FormatStyle(13) =   "FrmMuestraStockHilados_NET.frx":189D
      ImageCount      =   1
      ImagePicture(1) =   "FrmMuestraStockHilados_NET.frx":1929
      PrinterProperties=   "FrmMuestraStockHilados_NET.frx":1C7B
   End
   Begin VB.Shape Shape6 
      BorderWidth     =   2
      Height          =   1485
      Left            =   1920
      Top             =   6720
      Width           =   3705
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   10590
      Top             =   90
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Seleccione un almacén"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   98
      TabIndex        =   18
      Top             =   165
      Width           =   2235
   End
End
Attribute VB_Name = "FrmMuestraStockHilados_NET"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public CODIGO As String
Public DESCRIPCION As String
Dim sTitulo As String

Private strSQL As String
Private iOpcion As Integer

Private Sub cmdAceptar_Click()
    Call RESERVAR
End Sub

Private Sub Command1_Click()
    Frame3.Visible = False
End Sub

Private Sub Command2_Click()
    Call ImprimirReporte
End Sub

Private Sub Command3_Click()
    Frame4.Visible = False
End Sub

Private Sub Command4_Click()
    Call ImprimirReporteResumido
End Sub

Private Sub Command5_Click()
    Call guarda_observacion
End Sub

Sub guarda_observacion()
    On Error GoTo MSG_ERROR
    
    Dim strTipoStock As String
    Dim sOT As String
    Dim iSecuencia As Integer
    Dim sCalidad As String
    Dim sTipoDeEmpaque As String
    Dim sobservacion As String

        If chkobservado.Value = 0 Then
            sobservacion = "N"
        Else
            sobservacion = "S"
        End If
    
    strTipoStock = IIf(optReservado.Value = True, optReservado.Tag, optNoReservado.Tag)
    sOT = Trim(grxDatos.Value(grxDatos.Columns("COD_ORDTRA").Index))
    iSecuencia = Val(grxDatos.Value(grxDatos.Columns("NUM_SECUENCIA").Index))
    sCalidad = Trim(grxDatos.Value(grxDatos.Columns("COD_CALIDAD").Index))
    sTipoDeEmpaque = Trim(grxDatos.Value(grxDatos.Columns("TIP_EMPAQUE").Index))

    strSQL = "hi_actualiza_senal_observaciones_calidad '" & Mid(dcAlmacen.Text, 1, 2) & "', " & _
                "'" & sOT & "', '" & CStr(iSecuencia) & "', " & _
                "'" & sCalidad & "', '" & sTipoDeEmpaque & "','" & sobservacion & "'"
    
    Dim iPos As Long
    
    iPos = grxDatos.Row
    Call ExecuteSQL(cCONNECT, strSQL)
    MsgBox "Datos guardados de manera satisfactoria...", vbInformation
    frmobservado.Visible = False
    Buscar_Datos
    grxDatos.Row = iPos
    grxDatos.SetFocus
    
    Exit Sub
        
MSG_ERROR:
        MsgBox "No se guardaron los datos...", vbCritical
    
End Sub

Private Sub Command6_Click()
    frmobservado.Visible = False
End Sub

Private Sub Form_Load()
    CargarALmacenes
    iOpcion = 1
    Me.FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
End Sub

Private Sub ctrlOPCIONES_Click(Index As Integer)
    iOpcion = Index + 1
    '--+--------------------------------------------------------------+--
    '==> Desactivo controles
    '--+--------------------------------------------------------------+--
    Dim C As Byte
    For C = 0 To txtOPCION_COD.Count - 1
        txtOPCION_COD(C).Enabled = False
    Next C
    txtHILADO_DES.Enabled = False
    txtCALIDAD_DES.Enabled = False
    '--+--------------------------------------------------------------+--
    '==> Activo controles
    '--+--------------------------------------------------------------+--
    If Index > 0 Then
        txtOPCION_COD(Index - 1).Enabled = True
        txtOPCION_COD(Index - 1).SetFocus
    End If
    Select Case Index
        Case 2: txtHILADO_DES.Enabled = True
        Case 3: txtCALIDAD_DES.Enabled = True
    End Select
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim sValor As String
    On Error GoTo hand
     
    Select Case Trim(UCase(ActionName))
        Case "IMPRIMIR"
            If grxDatos.RowCount = 0 Then Exit Sub
            Frame3.Visible = True
'            Call ImprimirReporte
                  
        Case "VERMOVI"
            If grxDatos.RowCount = 0 Then Exit Sub
            With FrmMuestraStockHilados_NET_Movimientos
                .OT = grxDatos.Value(grxDatos.Columns("Cod_Ordtra").Index)
                .Secuencia = grxDatos.Value(grxDatos.Columns("Num_Secuencia").Index)
                .LblAlmacen.Caption = Trim$(Mid(dcAlmacen.Text, 3)) & " (" & Mid(dcAlmacen.Text, 1, 2) & ")"
                .lblOT.Caption = "[ " & .OT & " / " & Trim(CStr(.Secuencia)) & " ]"
                .Show 1
            End With
            
           Case "VERBOLSAS"
           
            If grxDatos.RowCount = 0 Then Exit Sub
            With frmDetalleBolsasStk_Net
                .OT = grxDatos.Value(grxDatos.Columns("Cod_Ordtra").Index)
                .Cod_Almacen = Trim$(Mid(dcAlmacen.Text, 1, 2))
                .Secuencia = grxDatos.Value(grxDatos.Columns("Num_Secuencia").Index)
                .cod_calidad = grxDatos.Value(grxDatos.Columns("cod_calidad").Index)
                .tip_embarque = grxDatos.Value(grxDatos.Columns("tip_empaque").Index)
                 .cod_hilado = grxDatos.Value(grxDatos.Columns("cod_hilado").Index)
                 .LblAlmacen.Caption = Trim$(Mid(dcAlmacen.Text, 3))
                .lblOT.Caption = .OT
                .Show 1
            End With
            
                  
        Case "RESERVAR"
            sValor = Trim(grxDatos.Value(grxDatos.Columns("TIPO_STOCK").Index))
            If sValor = "0" Or sValor = "1" Then
                optReservado.Tag = "1"
                optNoReservado.Tag = "0"
                famOpciones.Visible = True
                optReservado.SetFocus
            End If
            
        Case "DISPONIBLE"
            sValor = Trim(grxDatos.Value(grxDatos.Columns("TIPO_STOCK").Index))
            If sValor = "0" Or sValor = "2" Then
                optReservado.Tag = "2"
                optNoReservado.Tag = "0"
                famOpciones.Visible = True
                optReservado.SetFocus
            End If
          
        Case "IMPRESUMIDO"
            If grxDatos.RowCount = 0 Then Exit Sub
            Frame4.Visible = True
            
        Case "OBSERVACION"
            If grxDatos.RowCount = 0 Then Exit Sub
            frmobservado.Visible = True
            If Trim(grxDatos.Value(grxDatos.Columns("Flg_Observaciones_Calidad").Index)) = "N" Then
                chkobservado.Value = 0
            Else
                chkobservado.Value = 1
            End If
            
        Case "RESERMUESTRA"
            sValor = Trim(grxDatos.Value(grxDatos.Columns("TIPO_STOCK").Index))
            If sValor = "0" Or sValor = "4" Then
                optReservado.Tag = "4"
                optNoReservado.Tag = "0"
                famOpciones.Visible = True
                optReservado.SetFocus
            End If
            
        Case "VENTA"
            sValor = Trim(grxDatos.Value(grxDatos.Columns("TIPO_STOCK").Index))
            If sValor = "0" Or sValor = "5" Then
                optReservado.Tag = "5"
                optNoReservado.Tag = "0"
                famOpciones.Visible = True
                optReservado.SetFocus
            End If
          
        Case "SALIR"
            Unload Me
    End Select
    Exit Sub
Resume
hand:
    VB.Screen.MousePointer = 0
    ErrorHandler err, ActionName
End Sub


Private Sub grxDatos_RowFormat(RowBuffer As GridEX20.JSRowData)
    If RowBuffer.Value(grxDatos.Columns("TIPO_STOCK").Index) = "1" Then
        RowBuffer.RowStyle = "RESERVADO"
    ElseIf RowBuffer.Value(grxDatos.Columns("TIPO_STOCK").Index) = "2" Then
        RowBuffer.RowStyle = "DISPONIBLE"
    ElseIf RowBuffer.Value(grxDatos.Columns("TIPO_STOCK").Index) = "4" Then
        RowBuffer.RowStyle = "MUESTRA"
    ElseIf RowBuffer.Value(grxDatos.Columns("TIPO_STOCK").Index) = "5" Then
        RowBuffer.RowStyle = "VENTA"
    End If
    If Mid(dcAlmacen.Text, 1, 2) = "20" Then
        If RowBuffer.Value(grxDatos.Columns("Flg_Observaciones_Calidad").Index) = "S" Then
            RowBuffer.RowStyle = "OBSERVADO"
        End If
    End If
End Sub

Private Sub txtOPCION_COD_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
        Select Case Index
            Case 1: Call BUSCAHILADO(1)
            Case 2: Call BuscaCALIDAD(1)
            Case Else: cmdBuscar.SetFocus
        End Select
    End If
End Sub

Private Sub txtHILADO_DES_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call BUSCAHILADO(1)
End Sub

Private Sub txtCALIDAD_DES_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call BuscaCALIDAD(2)
End Sub

Private Sub CmdBuscar_Click()
    Call Buscar_Datos
End Sub

Private Sub cmdCancelar_Click()
    famOpciones.Visible = False
End Sub


'***************************************************************************************************************************************
'==> PROCEDIMIENTOS DE USUARIO
'***************************************************************************************************************************************

Private Sub CargarALmacenes()
'    strSQL = "HIL_MUESTRA_ALMACENES '" & vusu & "'"
'    Dim oRs As New Recordset
'    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
'    With dcAlmacen
'        Set .RowSource = oRs
'        .BoundColumn = "COD_ALMACEN"
'        .ListField = "NOM_ALMACEN"
'        oRs.MoveFirst
'        .BoundText = oRs.Fields(0).Value
'    End With


On Error GoTo Fin

    Dim strSQL As String
    strSQL = "HIL_MUESTRA_ALMACENES '$'"
    strSQL = VBsprintf(strSQL, vusu)
    Call LlenaCombo(dcAlmacen, strSQL, cCONNECT)
    If dcAlmacen.ListCount > 0 Then dcAlmacen.ListIndex = 0
Exit Sub
Fin:
    MsgBox err.Description, vbCritical + vbOKOnly
End Sub

Private Sub ArmarCADENA()
    strSQL = "HIL_MUESTRA_STOCKS '" & Mid(dcAlmacen.Text, 1, 2) & _
                             "', '" & CStr(iOpcion) & _
                             "', '" & Trim(txtOPCION_COD(0)) & _
                             "', '" & Trim(txtOPCION_COD(1)) & _
                         "', '', '" & Trim(txtOPCION_COD(2)) & _
                             "', '" & Trim(txtOPCION_COD(3)) & _
                             "','0','N','N'"
End Sub

Private Sub Buscar_Datos()
On Error GoTo MSG_ERROR

    Call ArmarCADENA
    Dim oRs As New Recordset
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    Set grxDatos.ADORecordset = oRs
    If grxDatos.RowCount = 0 Then
        MsgBox "No se encontraron datos", vbInformation
    Else
        grxDatos.Row = 0
        grxDatos.SetFocus
        configura_grid
    End If
    Set oRs = Nothing
    Exit Sub
MSG_ERROR:
    MsgBox err.Description, vbCritical
End Sub

Private Sub configura_grid()

grxDatos.Columns("Cod_Ordtra").Width = 700
grxDatos.Columns("Num_Secuencia").Width = 300
grxDatos.Columns("Cod_Hilado").Width = 1215
grxDatos.Columns("Torsion").Width = 400
grxDatos.Columns("Parafinado").Width = 400
grxDatos.Columns("Alfa").Width = 400
grxDatos.Columns("Cod_Calidad").Width = 400
grxDatos.Columns("Tip_Empaque").Width = 400
grxDatos.Columns("des_TipEmpaque").Width = 700
grxDatos.Columns("Cod_Hilado_Ant").Width = 1000
grxDatos.Columns("Des_Hilado").Width = 1000
grxDatos.Columns("Cod_Proveedor").Width = 1200
grxDatos.Columns("Des_Proveedor").Width = 1000
grxDatos.Columns("Cod_Lote").Width = 1000
grxDatos.Columns("Cod_Comb").Width = 400
grxDatos.Columns("Cod_Color").Width = 400
grxDatos.Columns("Stock").Width = 800
grxDatos.Columns("SALDO_CONFECCIONES").Width = 600
grxDatos.Columns("SALDO_INKA").Width = 600
grxDatos.Columns("Bolsas").Width = 600
grxDatos.Columns("Conos").Width = 600
grxDatos.Columns("Fec_1ra_Entrada").Width = 1000
grxDatos.Columns("Fec_Ult_Entrada").Width = 1000
grxDatos.Columns("Fec_1ra_Salida").Width = 1000
grxDatos.Columns("Fec_Ult_Salida").Width = 1000
grxDatos.Columns("Tipo_Stock").Width = 0

grxDatos.Columns("Cod_Ordtra").Caption = "OrdTra"
grxDatos.Columns("Num_Secuencia").Caption = "Sec"
grxDatos.Columns("Cod_Hilado").Caption = "Cod.Hilado"
grxDatos.Columns("Torsion").Caption = "Torsion"
grxDatos.Columns("Parafinado").Caption = "Parafinado"
grxDatos.Columns("Alfa").Caption = "Alfa"
grxDatos.Columns("Cod_Calidad").Caption = "Calidad"
grxDatos.Columns("Tip_Empaque").Caption = "CodTipEmp"
grxDatos.Columns("des_TipEmpaque").Caption = "TipEmp"
grxDatos.Columns("Cod_Hilado_Ant").Caption = "HiladoAnt"
grxDatos.Columns("Des_Hilado").Caption = "Hilado"
grxDatos.Columns("Cod_Proveedor").Caption = "Cod.Prov"
grxDatos.Columns("Des_Proveedor").Caption = "Prov."
grxDatos.Columns("Cod_Lote").Caption = "Lote"
grxDatos.Columns("Cod_Comb").Caption = "Comb."
grxDatos.Columns("Cod_Color").Caption = "Color"
grxDatos.Columns("Stock").Caption = "Stock"
grxDatos.Columns("SALDO_CONFECCIONES").Caption = "SaldosConfec."
grxDatos.Columns("SALDO_INKA").Caption = "SaldosInka"
grxDatos.Columns("Bolsas").Caption = "Bolsas"
grxDatos.Columns("Conos").Caption = "Conos"
grxDatos.Columns("Fec_1ra_Entrada").Caption = "F.1Entrada"
grxDatos.Columns("Fec_Ult_Entrada").Caption = "F.Ult.Entrada"
grxDatos.Columns("Fec_1ra_Salida").Caption = "F.1Salida"
grxDatos.Columns("Fec_Ult_Salida").Caption = "F.Ult.Salida"
grxDatos.Columns("Tipo_Stock").Caption = "TipoStock"


End Sub

Private Sub ImprimirReporteResumido()
    On Error GoTo ErrorImpresion
    Dim sOpcion As String
    Dim oo As Object
    Dim oCn As New Connection
    Dim sRutaLogo As String
    
    If opt1.Value = True Then
        sOpcion = "N"
    
    Else
        sOpcion = "S"
    
    End If
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    oCn.Open cCONNECT
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\StockDiarioHilados_PorAlmacenRES1.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    'Call ArmarCADENA
    strSQL = "HIL_MUESTRA_STOCKS '" & Mid(dcAlmacen.Text, 1, 2) & _
                             "', '" & CStr(iOpcion) & _
                             "', '" & Trim(txtOPCION_COD(0)) & _
                             "', '" & Trim(txtOPCION_COD(1)) & _
                         "', '', '" & Trim(txtOPCION_COD(2)) & _
                             "', '" & Trim(txtOPCION_COD(3)) & _
                             "','0','S','" & sOpcion & "'"
    oo.Run "REPORTE", sRutaLogo, dcAlmacen.Text, strSQL, oCn, cCONNECT
    Set oo = Nothing
    Exit Sub
    
ErrorImpresion:
    MsgBox "Hubo error en la impresion del Reporte de Stock de Hilados " & err.Description, vbCritical, "Impresion"
End Sub


Private Sub ImprimirReporte()
    On Error GoTo ErrorImpresion
    
    Dim oo As Object
    Dim oCn As New Connection
    Dim sRutaLogo As String
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    If opttotal.Value = True Then
        sTitulo = "Total Stock"
        strSQL = "HIL_MUESTRA_STOCKS '" & Mid(dcAlmacen.Text, 1, 2) & "', '" & CStr(iOpcion) & "', " & _
                    "'" & Trim(txtOPCION_COD(0)) & "', '" & Trim(txtOPCION_COD(1)) & "', '', '" & Trim(txtOPCION_COD(2)) & "', " & _
                    "'" & Trim(txtOPCION_COD(3)) & "','0','N','N'"
    Else
        sTitulo = "Sólo Crudo"
        strSQL = "HIL_MUESTRA_STOCKS '" & Mid(dcAlmacen.Text, 1, 2) & "', '" & CStr(iOpcion) & "', " & _
                    "'" & Trim(txtOPCION_COD(0)) & "', '" & Trim(txtOPCION_COD(1)) & "', '', '" & Trim(txtOPCION_COD(2)) & "', " & _
                    "'" & Trim(txtOPCION_COD(3)) & "','0','N','S'"
    End If
    oCn.Open cCONNECT
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\StockDiarioHilados_PorAlmacen1.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "REPORTE", sRutaLogo, dcAlmacen.Text, strSQL, oCn, sTitulo, cCONNECT
    Set oo = Nothing
    Exit Sub
    
ErrorImpresion:
    MsgBox "Hubo error en la impresion del Reporte de Stock de Hilados " & err.Description, vbCritical, "Impresion"
End Sub

Private Sub BUSCAHILADO(Opcion As Integer)
Dim sField As String
Dim iRows As Long
Dim rstAux As ADODB.Recordset
 
    strSQL = "SELECT COD_HILADO AS CODIGO, DESCRIPCION AS NOMBRE FROM HI_HILADOS WHERE "
    txtOPCION_COD(1) = Trim(txtOPCION_COD(1))
    txtHILADO_DES = Trim(txtHILADO_DES)
    sField = txtOPCION_COD(1)
    Select Case Opcion
        Case 1: strSQL = strSQL & "COD_HILADO like '%" & txtOPCION_COD(1) & "%'"
        Case 2: strSQL = strSQL & "DESCRIPCION like '%" & txtHILADO_DES & "%'"
    End Select
    
    txtOPCION_COD(1) = Empty
    txtHILADO_DES = Empty
    With frmBusqGeneral4
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar - Hilado"
        .Cargar_Datos
        .DGridLista.Columns("Nombre").Width = 3500
        
        CODIGO = Empty
        DESCRIPCION = Empty
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            CODIGO = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            DESCRIPCION = .DGridLista.Value(.DGridLista.Columns("NOMBRE").Index)
        End If
        
        If CODIGO <> "" Then
            txtOPCION_COD(1) = RTrim(CODIGO)
            txtHILADO_DES = RTrim(DESCRIPCION)
            cmdBuscar.SetFocus
        End If
    End With
    Unload frmBusqGeneral4
    Set frmBusqGeneral4 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub BuscaCALIDAD(Opcion As Integer)
Dim sField As String
Dim iRows As Long
Dim rstAux As ADODB.Recordset
 
    strSQL = "SELECT COD_CALIDAD AS CODIGO, DES_CALIDAD_HILADO AS NOMBRE FROM HI_CALIDAD_HILADO  WHERE "
    txtOPCION_COD(2) = Trim(txtOPCION_COD(2))
    txtCALIDAD_DES = Trim(txtCALIDAD_DES)
    sField = txtOPCION_COD(2)
    Select Case Opcion
        Case 1: strSQL = strSQL & "COD_CALIDAD like '%" & txtOPCION_COD(2) & "%'"
        Case 2: strSQL = strSQL & "DES_CALIDAD_HILADO like '%" & txtCALIDAD_DES & "%'"
    End Select
    
    txtOPCION_COD(2) = Empty
    txtCALIDAD_DES = Empty
    With frmBusqGeneral4
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar - Hilado"
        .Cargar_Datos
        .DGridLista.Columns("Nombre").Width = 3500
        
        CODIGO = Empty
        DESCRIPCION = Empty
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            CODIGO = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            DESCRIPCION = .DGridLista.Value(.DGridLista.Columns("NOMBRE").Index)
        End If
        
        If CODIGO <> "" Then
            txtOPCION_COD(2) = RTrim(CODIGO)
            txtCALIDAD_DES = RTrim(DESCRIPCION)
            cmdBuscar.SetFocus
        End If
    End With
    Unload frmBusqGeneral4
    Set frmBusqGeneral4 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub RESERVAR()
    On Error GoTo MSG_ERROR
    
    Dim strTipoStock As String
    Dim sOT As String
    Dim iSecuencia As Integer
    Dim sCalidad As String
    Dim sTipoDeEmpaque As String
    
    strTipoStock = IIf(optReservado.Value = True, optReservado.Tag, optNoReservado.Tag)
    sOT = Trim(grxDatos.Value(grxDatos.Columns("COD_ORDTRA").Index))
    iSecuencia = Val(grxDatos.Value(grxDatos.Columns("NUM_SECUENCIA").Index))
    sCalidad = Trim(grxDatos.Value(grxDatos.Columns("COD_CALIDAD").Index))
    sTipoDeEmpaque = Trim(grxDatos.Value(grxDatos.Columns("TIP_EMPAQUE").Index))

    strSQL = "HIL_CAMBIA_TIPO_STOCK '" & Mid(dcAlmacen.Text, 1, 2) & "', " & _
                "'" & sOT & "', '" & CStr(iSecuencia) & "', " & _
                "'" & sCalidad & "', '" & sTipoDeEmpaque & "','" & strTipoStock & "'"
    
    Dim iPos As Long
    
    iPos = grxDatos.Row
    Call ExecuteSQL(cCONNECT, strSQL)
    MsgBox "Datos guardados de manera satisfactoria...", vbInformation
    famOpciones.Visible = False
    Buscar_Datos
    grxDatos.Row = iPos
    grxDatos.SetFocus
    
    Exit Sub
        
MSG_ERROR:
        MsgBox "No se guardaron los datos...", vbCritical
    
End Sub
